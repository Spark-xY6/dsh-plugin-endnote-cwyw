# v0.8.0 原生导入、CWYW 与全文卡片验收

日期：2026-12-11。被测源码版本为 **0.8.0**；本页不继承 0.7.0、0.4.0 或更早版本的 PASS。源码清单、相对路径与原始文件 SHA-256 见[机器总回执](native-v080-evidence.json)。0.7.0 的[原生接口报告](native-interface-validation.md)继续作为历史记录保留。

## 环境、输入与隔离

- Windows 10.0.26300 x64、Microsoft Word 16、EndNote 21；使用官方 `ENFormatBibliography` / `ENFormatBibliographyDlg`，没有自行制造 `EN.CITE`、`EN.REFLIST` 或 `.enl` 内容。
- 输入是 EndNote 自带 Sample Library 的公开恢复副本、自编短稿和两篇公开论文；项目主库也不是用户私人库。
- 测试保留了用户原库、库副本和研究稿件；已有用户 Word 进程未被关闭或终止。测试没有通过杀进程清理 Word/EndNote。
- 最终候选库为 `delivery/import-v080-r3/library/Library-CWYW-0ac52817ea.enl`。候选导入成功不等于发布主库、原生重开或 Word 刷新。

## 本轮优化

1. **既有书目导入器进入统一持久 MCP 队列。** `endnote_submit_import` 与格式化、状态查询、取消排队任务、人工解除持有共用 SQLite 队列、桌面操作锁和中断恢复规则。`serve` 的后台 worker 执行任务；没有新增 `endnote_run_next`，也没有重写导入器。
2. **冻结计划覆盖完整输入。** 除配置、manifest、导出文件、`.enl` 与数据库外，还冻结 `.Data` 文件树和确定性 `delta_import.enw`。manifest 的内容与哈希来自同一次字节读取。
3. **候选接受改为多层交叉绑定。** 核对计划、绝对记录数、输入到新增 ID 的一一映射、库 ID、before 快照、回读快照与实时数据库哈希、关闭回执和候选回执磁盘哈希。
4. **共享路径保护所有旧记录。** `sync_candidate` 对 active 与 Trash 的 `refs` 全行做前后比较；旧分组、附件链接与 PDF 仍分别检查。该保护同时覆盖批量导入外壳和 `apply_citations`，不只在某一个 CLI 入口生效。
5. **原生输入防改写。** ENW 在内存中定稿、落盘 `fsync`、重读核对；Windows 导入期间以只允许读共享的句柄持有它，并在原生调用后及回执生成前再次验哈希。
6. **索引写锁消除替代竞态。** OS 字节锁持有在 `writer.mutex` 上；`writer.lock` 只保存诊断 owner，不再靠删除/替换锁文件释放。另用真实第二 Python 进程验证互斥与释放。
7. **普通 Word 域单独报告。** OOXML 审计现在列出正文、页眉页脚和注释部件中的普通域代码与结果，避免把 EndNote 引文检查误当成普通 `PAGE` 域兼容性证明。

![v0.8.0 最终稿经 Word 只读重开后导出的真实一页预览](images/native-v080-author-date.png)

## 实测结果

| 检查 | 当前版本结果与范围 |
| --- | --- |
| 离线全量回归 | **206/206 Python、2/2 DSH** 通过。包含共享 Trash 修改/删除/恢复冒充新记录、ENW 篡改、before/delta 绑定、`.Data/PDF` 增改删、真实第二进程锁竞争等负例。 |
| 持久 MCP 原生导入 | 无服务器时提交为 `queued`，新进程 `initialize` 后仍为 `queued`，随后 `running → succeeded`；重复提交返回同一成功任务。六个 MCP 工具可用，服务版本 0.8.0。 |
| 导入候选内容 | 活跃记录 **190→192**，仅新增 **2470/2471**；输入 `ref-00001→2470`、`ref-00002→2471`。回读快照哈希等于实时候选数据库哈希，状态保持 `CANDIDATE_IMPORTED_REVIEW_REQUIRED`，`master_published=false`。 |
| 排队后篡改负例 | manifest 追加字节任务、`.Data/PDF` 新增探针任务 均在启动 Office 前 `failed_preflight`；输出目录不存在，主库哈希不变，探针已删除。 |
| 标签按钮备用路径 | 在真实格式化中屏蔽直接 `IDOK` 查找后，按中文标签 **“确定”** 发现有界按钮，仅异步投递一次 `BM_CLICK`，格式化退出码 0。原始插桩回执为 `fallback-instrumentation.json`。 |
| 删除 → 官方刷新 | 从两条 Author-Date 引文中删除 Sandve 域；刷新前静态文件仍是 1 引文/2 书目，未冒充已刷新。经官方宏刷新后为 **1 引文/1 书目/仅 2471**，无临时引文。 |
| 重插 → 最终格式化 | 在 `execution environment .` 锚点插回 `{Sandve, 2013 #2470}`，使用 r3 候选库经官方宏格式化；最终为 **2 引文/1 个 REFList/2 条书目/ID 2470、2471**，无临时引文。 |
| 普通 `PAGE` 域 | 最终稿页脚仍为 `PAGE  \* MERGEFORMAT`，结果 `1`；只读重开和 PDF 文本均为 `Page 1`。这证明该样例中的普通页码域保留，不扩称所有 Word 域类型。 |
| 关闭与只读重开 | Word 以 `ReadOnly=true` 重开最终稿，文件前后 SHA-256 均为 `b3c0abe624428d5e6ab592363165d87b80c99ff0fdc1b7195d954cfcc5168945`；2/2 引文按 DOI 匹配冻结候选库。 |
| 视觉检查 | 实际查看 Word 导出的一页 PNG：标题、两处作者—年份引文、两条完整书目和页脚 `Page 1` 可见，未见截断或重叠。仅适用于这个小型样例。 |
| 全文卡片 | Sandve 4/4 页、Wilson 7/7 页均有全文来源；所有页目检与图表/代码区证明保留。卡片保存为 `CURRENT/fulltext`，十条论断的页内连续引文由程序复核。解析器指纹变化后旧卡正确变 `STALE`，重新抽取并验收，而非手工改状态。 |
| 持久检索复用 | 在新的 Python 进程中检索既有全文与作者主题，两个目标均命中当前全文卡，`search_rows_updated=0`；沿用 SQLite FTS5/BM25，没有引入向量检索或嵌入服务。 |

## 保留的失败与恢复记录

第一次只读重开因前置断言组合不当，留下一个由测试启动的空白 Word 窗口和 `needs_attention`。没有把它写成成功：原失败保存为 `native-final-reopen-blocked-by-prior-review.json`，核实该进程确为本任务创建后仅向对应空白窗口发送一次正常关闭。随后使用全新状态目录重跑。

第二次 COM 打开回读 `ReadOnly=False`，定位为命名参数绑定问题；改为位置参数 `Documents.Open(path, False, True, False)` 后才确认只读。全文卡片最初有 9 条引文受三栏 PDF 文本交错影响而不能在声明页精确匹配，未降低校验规则；改用同页可逐字核验的连续片段后重新通过。索引锁实现更新使旧卡片过期，也按真实过期流程刷新来源并重新保存。

## 边界

- 原生结论只覆盖上述 Word/EndNote 版本、公开副本和短稿，不代表所有 Office 版本、复杂引文区域或真实协作者效率。
- 队列 `succeeded` 只表示对应任务及其回执核验通过；候选库发布、原生重开、Word 刷新和视觉检查始终是独立事实。
- raw 保护是 SQLite `refs` 解码后的全行值，加上既有分组、附件链接和 PDF 检查；不声称所有数据库表逐字节不变。
- 哈希与读租约证明校验时刻的状态，不抵抗校验后恶意改写并恢复原字节的 ABA 操作。
- 没有开展真人易用性、检索质量或普遍学术主张支持度实验。
