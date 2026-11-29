# 经营会汇报与企业三件套交付规范

适用于 Excel 数据分析与建模（`.xlsx`）、Word 正式报告撰写（`.docx`）、Markdown 简报及企业 PPT 演示文稿（`.pptx`）的一体化交付任务。

## 执行原则

1. **先查结构，再按需取数**：先调用 `office.workbook.inspect`、`office.word.extract`、`office.ppt.inspect_template` 了解表头、单位、口径段落和模板风格（`styleProfile`），禁止把整张大表直接塞进上下文。
2. **模型选口径，程序算数字**：所有汇总、分组、同比/环比和贡献度统一通过 `office.workbook.aggregate` 计算，保存并引用返回的 `resultId`。
3. **三件套同源血缘**：无论是生成带原生公式的 `office.workbook.compose`（`.xlsx`）、正式排版的 `office.word.compose`（`.docx`）、`office.brief.generate`（`.md`）还是 `office.ppt.compose`（`.pptx`），均须共享同一批 `resultIds`，确保数字与口径完全一致且可回溯。
4. **区分事实与待确认事项**：材料只能证明客观数据变化时，将未证实的业务归因列为待确认事项；仅当口径歧义会实质改变核心结论时，才调用 `run.ask_user` 澄清。
5. **保留原稿与交付前验收**：所有写入走产物版本入口，绝不覆盖用户原稿；Excel 成品交付前调用 `office.verify(kind="workbook")` 校验公式缓存与重算零报错，PPT 成品交付前调用 `office.verify(kind="ppt")`（及支持视觉时的 `office.ppt.audit`）完成回归检查与局部修复。
