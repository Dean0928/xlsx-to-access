# 市场调研 · 2026-11-26

建议首发定位为 **本地批量把 Excel 转成 Access，并保留列名、主键和日期格式**。初始用户是每周反复把表格交给现有 Access 流程的运营人员和内部 IT。先验证这一类人的复用需求，再把产品扩展为可保存规则的表格转换工具。

## 已有哪些替代方案

| 替代方案 | 擅长什么 | 我们可以验证的机会 |
| --- | --- | --- |
| [Access 导入向导](https://support.microsoft.com/en-us/access/import-or-link-to-data-in-an-excel-workbook) | 官方导入，支持保存导入步骤和按计划运行。微软也记录混合列类型可能导致跳过或错误转换 | 批量独立输出、无需反复进向导、按原表头校验、Mac 侧也能生成数据文件 |
| [CloudConvert](https://cloudconvert.com/) | 浏览器转换 200 多种格式 | 对明确要求本地处理的文件，把不上云、无需账号和批量流程作为选型理由 |
| [OpenRefine](https://openrefine.org/docs/manual/running) 和 [Easy Data Transform](https://www.easydatatransform.com/help/latest/windows/html/batch_processing.html) | 数据清洗、复用步骤或批处理。Easy Data Transform 已销售[一次性许可证](https://www.easydatatransform.com/buy.html) | 用两次文件夹选择完成固定导出流程。预设与批处理已经有竞争，易用与具体格式匹配更值得验证 |
| [CSVFilters](https://github.com/beyondxuchao/csvfilters) 和 [DuckDB](https://duckdb.org/docs/stable/data/data_sources) | 本地表格探索、格式转换、SQL 和大文件处理 | 服务无需写 SQL 的人员，同时让技术人员可以审查或复用规则 |
| [AccessConverter](https://github.com/clytras/AccessConverter) 和 [CSV to Access Importer](https://github.com/DonTomika/csv-to-access-importer) | 前者将旧库转出，后者命令行把 CSV 导入 Access，均有跨平台方案 | 从 Excel 文件夹一键生成 Access 的交互和可预测字段规则有区分度。跨平台本身已有先例 |
| [Power Automate Desktop](https://learn.microsoft.com/en-us/power-automate/desktop-flows/run-desktop-flow) | 连接多系统、编排桌面流程，有不同运行模式及许可要求 | 单机重复处理可以先提供简易计时和明确的失败状态，真正无人值守另做可靠性验证 |

## 痛点与优先级

1. **列结构变化让下游拒收。** 当前需求已出现原列名、固定表名、主键和日期格式四种约束。这证明一个真实工作流存在，仍需验证其他团队有无类似任务。首发后优先做可保存模板、校验预览和规范差异报告。
2. **重复工作耗时，失败不好排查。** 优先显示文件、工作表、行列及修复提示，再考虑多任务和重试。观测人工处理时间、失败数及恢复时间。
3. **转换结果看似成功却有数据差异。** 优先覆盖前导零、混合类型、日期歧义、公式及坏行。添加行数对账、类型显式选择和失败清单。当前默认按文本保存，分析型客户可能需要真正的数字与日期列。
4. **安装和分发拦住试用。** 可直接下载的 EXE 和 Mac app 比多一种格式优先。记录从下载到首次成功的时间、是否需要 IT 协助、系统或依赖阻塞。
5. **输入来源多，输出只需少数几种。** 下一个格式候选是 CSV → Access。它复用现有客户和主键规则。再验证 Excel/CSV → SQLite 是否吸引不使用 Access 的人。Parquet 在明确有分析需求后再做。

## 两周验证办法

邀请 5–10 位确实做重复导入的试用者。请他们用合成结构复刻自己的流程，观察第一次能否独立成功、两周内是否自发重复使用、哪些失败需要人工介入。可将至少 3 人完成第二次转换、至少 1 人愿意付费配置或部署作为下一轮试验的门槛。这是试验目标，当前没有相应用户或成交数据。记录 GitHub 下载、问题票和复用反馈，单独跟踪 Star。用户发问题时请用合成示例，不上传工作文件。

## 发布和收费顺序

先发布 GitHub 源码与 Releases，README 放三步操作、实测兼容性和合成演示。中文用场景视频或技术帖子找第一批试用者。海外等有无需 Office 的常用转换入口和可直接试跑的示例后，再考虑 Show HN 和 Product Hunt。愿付费的用户优先试一次性模板配置、交付和支持，等多个客户重复提出同类需求再设计专业版。Gumroad 或 Paddle 放在实际要收款时选，先确认所在地和主体资格。Microsoft Store 放在签名、安装和更新流程稳定后。

以上是公开文档竞品扫描和产品假设。没有做搜索量估算、代表性访谈或付费调研。当前证据能说明问题存在，无法估计可服务市场规模。
