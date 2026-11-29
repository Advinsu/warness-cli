// SQLite 状态库初始化、WAL 模式配置、增量 Schema 迁移以及事务提交后事件派发。
import { randomUUID } from 'node:crypto';
import { join } from 'node:path';
import { DatabaseSync } from 'node:sqlite';

export interface StoredEvent {
  cursor: number;
  runId: string;
  kind: string;
  data: unknown;
}

export type EventListener = (record: StoredEvent) => void;

export const CURRENT_SCHEMA_VERSION = 7;

export function openStore(home: string) {
  const db = new DatabaseSync(join(home, 'warness.sqlite'));
  // 开启 WAL 提升并发读写吞吐；active_session 部分唯一索引在数据库层硬保证同一会话同时只有一个 running 任务
  db.exec(`
    PRAGMA journal_mode=WAL;
    PRAGMA foreign_keys=ON;
    CREATE TABLE IF NOT EXISTS workspaces(id TEXT PRIMARY KEY, path TEXT UNIQUE NOT NULL);
    CREATE TABLE IF NOT EXISTS sessions(id TEXT PRIMARY KEY, workspaceId TEXT NOT NULL REFERENCES workspaces, title TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS profiles(id TEXT PRIMARY KEY, config TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS runs(id TEXT PRIMARY KEY, sessionId TEXT NOT NULL REFERENCES sessions,
      requestId TEXT NOT NULL, profileId TEXT NOT NULL, status TEXT NOT NULL, UNIQUE(sessionId,requestId));
    CREATE UNIQUE INDEX IF NOT EXISTS active_session ON runs(sessionId) WHERE status='running';
    CREATE TABLE IF NOT EXISTS messages(id TEXT PRIMARY KEY, runId TEXT NOT NULL REFERENCES runs, role TEXT NOT NULL, content TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS events(cursor INTEGER PRIMARY KEY, runId TEXT NOT NULL REFERENCES runs, kind TEXT NOT NULL, data TEXT NOT NULL);
    CREATE INDEX IF NOT EXISTS event_run ON events(runId,cursor);
  `);

  const listeners = new Set<EventListener>();
  let pending: StoredEvent[] | null = null;

  function emit(records: StoredEvent[]) {
    for (const record of records) {
      for (const listener of Array.from(listeners)) {
        try { listener(record); } catch {}
      }
    }
  }

  function onEvent(listener: EventListener) {
    listeners.add(listener);
    return () => { listeners.delete(listener); };
  }

  // 使用 BEGIN IMMEDIATE 提前获取写锁避免并发升级死锁；
  // 事务内产生的事件先缓存在 batch 中，仅在 COMMIT 成功后才向订阅者派发，防止暴露已回滚的脏事件。
  function atomic<T>(action: () => T): T {
    db.exec('BEGIN IMMEDIATE');
    const batch: StoredEvent[] = [];
    pending = batch;
    try {
      const value = action();
      db.exec('COMMIT');
      pending = null;
      emit(batch);
      return value;
    } catch (error) {
      pending = null;
      db.exec('ROLLBACK');
      throw error;
    }
  }

  function event(runId: string, kind: string, data: unknown = {}) {
    const cursor = Number(
      db.prepare('INSERT INTO events(runId,kind,data) VALUES(?,?,?)').run(runId, kind, JSON.stringify(data)).lastInsertRowid
    );
    const record: StoredEvent = { cursor, runId, kind, data };
    if (pending) pending.push(record);
    else emit([record]);
    return cursor;
  }

  function tableHasColumn(table: string, column: string): boolean {
    const rows = db.prepare(`PRAGMA table_info(${table})`).all() as Array<{ name: string }>;
    return rows.some(row => row.name === column);
  }

  function getUserVersion(): number {
    const row = db.prepare('PRAGMA user_version').get() as { user_version: number };
    return Number(row.user_version ?? 0);
  }

  function migrate() {
    let version = getUserVersion();

    if (version < 2) {
      atomic(() => {
        if (!tableHasColumn('sessions', 'activeBranchId')) db.exec('ALTER TABLE sessions ADD COLUMN activeBranchId TEXT');
        if (!tableHasColumn('runs', 'baseBranchId')) db.exec('ALTER TABLE runs ADD COLUMN baseBranchId TEXT');
        if (!tableHasColumn('runs', 'baseHeadMessageId')) db.exec('ALTER TABLE runs ADD COLUMN baseHeadMessageId TEXT');
        db.exec(`
          CREATE TABLE IF NOT EXISTS branches(
            id TEXT PRIMARY KEY, sessionId TEXT NOT NULL REFERENCES sessions,
            parentBranchId TEXT REFERENCES branches, parentMessageId TEXT REFERENCES messages,
            headMessageId TEXT REFERENCES messages, title TEXT NOT NULL,
            archived INTEGER NOT NULL DEFAULT 0, createdAt INTEGER NOT NULL
          );
          CREATE INDEX IF NOT EXISTS branch_session ON branches(sessionId);
          CREATE TABLE IF NOT EXISTS branch_messages(
            branchId TEXT NOT NULL REFERENCES branches, seq INTEGER NOT NULL,
            messageId TEXT NOT NULL REFERENCES messages,
            PRIMARY KEY(branchId, seq), UNIQUE(branchId, messageId)
          );
          CREATE INDEX IF NOT EXISTS branch_msg_lookup ON branch_messages(branchId, messageId);
          CREATE TABLE IF NOT EXISTS checkpoints(
            id TEXT PRIMARY KEY, sessionId TEXT NOT NULL REFERENCES sessions,
            branchId TEXT NOT NULL REFERENCES branches, headMessageId TEXT REFERENCES messages,
            label TEXT NOT NULL, createdAt INTEGER NOT NULL
          );
          CREATE INDEX IF NOT EXISTS checkpoint_session ON checkpoints(sessionId, createdAt);
          CREATE TABLE IF NOT EXISTS compactions(
            id TEXT PRIMARY KEY, sessionId TEXT NOT NULL REFERENCES sessions,
            branchId TEXT NOT NULL REFERENCES branches, headMessageId TEXT REFERENCES messages,
            coveredFromMessageId TEXT REFERENCES messages, coveredToMessageId TEXT REFERENCES messages,
            coveredCount INTEGER NOT NULL, profileId TEXT NOT NULL, summary TEXT NOT NULL,
            sources TEXT NOT NULL, confirmedRules TEXT NOT NULL, createdAt INTEGER NOT NULL
          );
          CREATE INDEX IF NOT EXISTS compaction_branch ON compactions(branchId, createdAt);
          CREATE TABLE IF NOT EXISTS rollback_plans(
            id TEXT PRIMARY KEY, sessionId TEXT NOT NULL REFERENCES sessions,
            branchId TEXT NOT NULL REFERENCES branches, targetCheckpointId TEXT NOT NULL REFERENCES checkpoints,
            expectedHeadMessageId TEXT, targetHeadMessageId TEXT, scope TEXT NOT NULL,
            planJson TEXT NOT NULL, status TEXT NOT NULL, resultJson TEXT,
            createdAt INTEGER NOT NULL, appliedAt INTEGER
          );
        `);

        const now = Date.now();
        const sessions = db.prepare('SELECT id, activeBranchId FROM sessions ORDER BY rowid').all() as Array<{ id: string; activeBranchId: string | null }>;
        for (const s of sessions) {
          if (s.activeBranchId) continue;
          const branchId = randomUUID();
          const msgs = db.prepare("SELECT m.id FROM messages m JOIN runs r ON r.id=m.runId WHERE r.sessionId=? AND r.status='completed' ORDER BY m.rowid").all(s.id) as Array<{ id: string }>;
          const headMessageId = msgs.length ? msgs[msgs.length - 1].id : null;
          db.prepare('INSERT INTO branches(id,sessionId,parentBranchId,parentMessageId,headMessageId,title,archived,createdAt) VALUES(?,?,NULL,NULL,?,?,0,?)')
            .run(branchId, s.id, headMessageId, 'main', now);
          const insertMsg = db.prepare('INSERT INTO branch_messages(branchId,seq,messageId) VALUES(?,?,?)');
          msgs.forEach((m, index) => insertMsg.run(branchId, index + 1, m.id));
          db.prepare('UPDATE sessions SET activeBranchId=? WHERE id=?').run(branchId, s.id);
        }
        db.exec('PRAGMA user_version = 2');
      });
      version = 2;
    }

    if (version < 3) {
      atomic(() => {
        db.exec(`
          CREATE TABLE IF NOT EXISTS artifacts(
            id TEXT PRIMARY KEY, workspaceId TEXT NOT NULL REFERENCES workspaces,
            relPath TEXT NOT NULL, currentVersion INTEGER NOT NULL, latestHash TEXT,
            deleted INTEGER NOT NULL DEFAULT 0, updatedAt INTEGER NOT NULL, UNIQUE(workspaceId, relPath)
          );
          CREATE INDEX IF NOT EXISTS artifact_workspace ON artifacts(workspaceId, relPath);
          CREATE TABLE IF NOT EXISTS artifact_versions(
            id TEXT PRIMARY KEY, artifactId TEXT NOT NULL REFERENCES artifacts,
            version INTEGER NOT NULL, sha256 TEXT, size INTEGER NOT NULL, mimeType TEXT NOT NULL,
            runId TEXT REFERENCES runs, checkpointId TEXT REFERENCES checkpoints,
            metadata TEXT NOT NULL, createdAt INTEGER NOT NULL, UNIQUE(artifactId, version)
          );
          CREATE INDEX IF NOT EXISTS artifact_version_lookup ON artifact_versions(artifactId, version);
          CREATE INDEX IF NOT EXISTS artifact_version_checkpoint ON artifact_versions(checkpointId);
          CREATE TABLE IF NOT EXISTS batch_ops(
            id TEXT PRIMARY KEY, workspaceId TEXT NOT NULL REFERENCES workspaces,
            kind TEXT NOT NULL, planJson TEXT NOT NULL, status TEXT NOT NULL,
            createdAt INTEGER NOT NULL, updatedAt INTEGER NOT NULL
          );
          CREATE TABLE IF NOT EXISTS batch_op_items(
            id TEXT PRIMARY KEY, opId TEXT NOT NULL REFERENCES batch_ops,
            seq INTEGER NOT NULL, action TEXT NOT NULL, relPath TEXT NOT NULL,
            targetRelPath TEXT, expectedHash TEXT, targetHash TEXT,
            status TEXT NOT NULL, error TEXT, UNIQUE(opId, seq)
          );
          CREATE INDEX IF NOT EXISTS batch_op_item_lookup ON batch_op_items(opId, seq);
          PRAGMA user_version = 3;
        `);
      });
      version = 3;
    }

    if (version < 4) {
      atomic(() => {
        db.exec(`
          CREATE TABLE IF NOT EXISTS computation_results(
            id TEXT PRIMARY KEY, workspaceId TEXT NOT NULL REFERENCES workspaces,
            runId TEXT REFERENCES runs, toolName TEXT NOT NULL, sourceFile TEXT NOT NULL,
            sheet TEXT, sourceRange TEXT, filtersJson TEXT NOT NULL, unit TEXT,
            summaryJson TEXT NOT NULL, rowsJson TEXT NOT NULL, createdAt INTEGER NOT NULL
          );
          CREATE INDEX IF NOT EXISTS comp_result_workspace ON computation_results(workspaceId, createdAt);
          CREATE TABLE IF NOT EXISTS verification_records(
            id TEXT PRIMARY KEY, workspaceId TEXT NOT NULL REFERENCES workspaces,
            runId TEXT REFERENCES runs, artifactId TEXT REFERENCES artifacts,
            kind TEXT NOT NULL, passed INTEGER NOT NULL, issuesJson TEXT NOT NULL,
            detailsJson TEXT NOT NULL, createdAt INTEGER NOT NULL
          );
          CREATE INDEX IF NOT EXISTS verify_workspace ON verification_records(workspaceId, createdAt);
          PRAGMA user_version = 4;
        `);
      });
      version = 4;
    }

    if (version < 5) {
      atomic(() => db.exec(`
        CREATE TABLE IF NOT EXISTS artifact_publications(
          workspaceId TEXT NOT NULL REFERENCES workspaces, relPath TEXT NOT NULL,
          previousHash TEXT, targetHash TEXT, PRIMARY KEY(workspaceId,relPath)
        );
        CREATE TABLE IF NOT EXISTS artifact_write_receipts(
          workspaceId TEXT NOT NULL, requestId TEXT NOT NULL, fingerprint TEXT NOT NULL,
          result TEXT NOT NULL, PRIMARY KEY(workspaceId,requestId)
        );
        PRAGMA user_version = 5;
      `));
      version = 5;
    }

    if (version < 6) {
      atomic(() => db.exec(`
        CREATE TABLE IF NOT EXISTS run_items(id INTEGER PRIMARY KEY, runId TEXT NOT NULL REFERENCES runs, role TEXT NOT NULL, payload TEXT NOT NULL);
        CREATE INDEX IF NOT EXISTS run_items_run ON run_items(runId,id);
        PRAGMA user_version = 6;
      `));
      version = 6;
    }

    if (version < 7) {
      atomic(() => {
        if (!tableHasColumn('runs', 'configJson')) {
          db.exec('ALTER TABLE runs ADD COLUMN configJson TEXT');
        }
        db.exec(`
          CREATE TABLE IF NOT EXISTS task_plans(
            sessionId TEXT PRIMARY KEY REFERENCES sessions,
            itemsJson TEXT NOT NULL,
            updatedAt INTEGER NOT NULL
          );
          PRAGMA user_version = 7;
        `);
      });
      version = 7;
    }
  }

  migrate();

  // 启动恢复：上次进程异常退出时遗留的 running 任务统一标记为 interrupted，方便用户执行 run.resume
  atomic(() => {
    for (const row of db.prepare("SELECT id FROM runs WHERE status='running'").all()) {
      event(String(row.id), 'run.interrupted');
    }
    db.exec("UPDATE runs SET status='interrupted' WHERE status='running'");
  });

  return { db, atomic, event, onEvent, schemaVersion: getUserVersion };
}

export type StoreHandle = ReturnType<typeof openStore>;
