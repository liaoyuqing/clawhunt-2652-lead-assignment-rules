# 线索分配规则说明与配置模板（虚构数据）

会员空间平台招商线索的分配规则文档、10 个可手算示例与 7 列配置模板。全部人员、企业、时间均为虚构示例：业务员使用「业务员 A/B/C/D」代号，企业使用「某…公司」虚构名称，不含客户名称与真实个人信息。

## 交付内容

| 文件 | 说明 |
| --- | --- |
| `docs/lead-assignment-rules.md` | 规则说明正文，七章：四种方式（含伪代码）、来源映射、撞单、工作时间外、通知与时限、配置模板 |
| `docs/examples.md` | 10 个分配示例总表、必备情形覆盖表、6 条边界用例（由脚本生成） |
| `examples/lead-assignment-examples.csv` | 与示例表同源的 10 行 CSV，供程序核对 |
| `templates/assignment-rules.xlsx` | 配置模板（7 列、下拉、统计公式）与说明两个工作表 |
| `tests/test_docs.py` | 20 个校验用例，逐条断言 AC 与规则边界 |
| `tests/refcheck.py` | 参考判定器，按同一套规则复算 10 个示例（非生产实现） |
| `scripts/build_assets.py` | 从 `data/` 生成示例表、CSV、Excel，并同步文档中的映射表与列说明 |
| `scripts/emit_ac_states.py` | 现算 AC 状态，写出 `docs/checks/ac-states.log` |
| `data/lead-rules.json` | 规则、映射、模板行、下拉项的唯一数据源 |
| `data/examples.json` | 10 个示例的输入、现场状态与期望结果 |
| `docs/checks/ac-states.log` | AC × 状态项 × 期望值 × 实测值 × 证据文件 |

## 依赖与环境

- Python 3.11 及以上（实测 3.11.9）。
- 第三方依赖仅两个：`openpyxl==3.1.5`（生成并回读 Excel）、`pytest==8.4.2`（测试）。
- 不需要数据库、缓存、浏览器或任何外部账号；不调用第三方网络接口。

## 安装

在仓库根目录执行：

```powershell
python -m venv .venv
.venv/Scripts/python.exe -m pip install -r requirements.txt
```

已有 Python 环境时也可直接 `python -m pip install -r requirements.txt`。

## 生成交付物

`docs/examples.md`、CSV 与 xlsx 均由脚本生成，修改 `data/` 后必须重跑：

```powershell
python scripts/build_assets.py
```

预期输出：

```text
examples.md: 10 行示例
lead-assignment-examples.csv: 10 行数据
assignment-rules.xlsx: 7 条规则，缓存值 {'B13': 7, 'B14': 5, 'B15': 5}
docs/lead-assignment-rules.md: 映射表与列说明块已同步
```

xlsx 保存后用 `data_only=False` 与 `data_only=True` 双读回读：前者校验 7 列表头、公式与下拉，后者校验公式缓存值（规则总数 7、启用规则数 5、覆盖来源数 5）与配置模板逐格一致。

## 运行测试

先生成交付物，再执行：

```powershell
python -m pytest tests -q
```

预期输出（实测见 `evidence/pytest.log`）：

```text
20 passed
```

### 逐条测试与预期

| AC | 测试 | 断言内容 |
| --- | --- | --- |
| AC1 | `test_four_modes` | 四种方式的章节 `### 2.1`–`### 2.4` 齐全，名称与数据源一致 |
| AC1 | `test_four_pseudocode` | 四种方式各有一段 Python 伪代码，含 `def` 与 `return` |
| AC1 | `test_mapping_five_rows` | 映射表恰 5 行，5 种来源顺序与数据源一致，方式属于四种之一 |
| AC2 | `test_ten_examples` | 示例恰 10 行 E01–E10，且与数据源渲染结果逐字一致 |
| AC2 | `test_four_required_cases` | 撞单 E08、请假 E01、私海满 E02、负载相同 E05 各至少 1 例 |
| AC2 | `test_examples_engine_results` | 10 例逐例复算，方式、负责人、动作、次日 09:00 全部相符 |
| AC2 | `test_reason_has_numbers` | 每条判定依据含具体数字且不少于 20 字 |
| AC2 | `test_csv_matches_table` | CSV 表头、10 行、来源/方式/负责人/依据与 Markdown 表一致 |
| AC1 | `test_collision_rules` | 撞单第 30 天算、第 31 天不算；企业名规范化与判定键优先级 |
| AC1 | `test_workhours` | 09:00 与 17:59 在工作时间，18:00 与周末不在 |
| AC1 | `test_next_assign` | 22:30 → 次日 09:00；周五 19:00 与周六 → 下周一 09:00 |
| AC1 | `test_skip_reasons` | 请假且私海满的人被跳过，两条原因都记录，顺延到下一位 |
| AC2 | `test_all_unavailable` | 全员请假时不分配、进待分配队列 |
| AC2 | `test_tie_breaks` | 负载并列比最近分配时间，仍并列比工号 |
| AC1 | `test_deadline_and_notify` | 响应截止 = 分配时间 + 2 小时；文档含站内消息、企业微信、不自动改派 |
| AC3 | `test_template_seven_columns` | 工作表 2 个、表头恰 7 列且顺序一致、首行冻结、7 条规则无空格 |
| AC3 | `test_dropdowns` | 分配方式 4 项下拉、状态 2 项下拉 |
| AC3 | `test_template_formulas` | 统计为公式且缓存值 7 / 5 / 5 与逐格现算一致 |
| AC4 | `test_examples_anonymous` | 企业名均以「某」开头、负责人均为「业务员 A–D」、全文无「客户」 |
| AC4 | `test_no_pii` | 文档、示例、CSV、数据源无手机号、无 18 位统一社会信用代码、无禁用词 |

## 规则要点

- 四种方式：轮询、分组轮询、按负载、指定分配；每种都跳过请假与私海已满（封顶 20 条）的人。
- 五种来源默认映射：官网申请→分组轮询、活动收集→分组轮询、转介绍→指定分配、电话进线→指定分配（当班业务员）、地推→指定分配（录入人本人）。
- 撞单：同一企业在 30 个自然日内已有线索则不新分配，提示原负责人；判定键优先统一社会信用代码，缺失时用规范化企业名。
- 工作时间外：周一至周五 09:00–18:00 之外进入的线索进入待分配队列，次日 09:00 统一分配，周末顺延到周一 09:00。
- 通知：分配成功后同时发站内消息与企业微信提醒；首次响应时限 2 小时，超时只提醒主管，不自动改派。

## 证据

- `docs/checks/ac-states.log`：AC、状态项、期望值、实测值、证据文件五行固定字段。
- `evidence/build.log`：生成脚本的真实输出。
- `evidence/pytest.log`：20 个测试的真实输出与退出码。
- `evidence/anon-check.log`：无 token 匿名 GET 仓库首页与关键文件的 HTTP 状态码、字节数与仓库可见性。

## 说明

本仓库是文档与配置模板交付，不含分配算法的生产实现、CRM 接口联调或企业微信真实推送配置。`tests/refcheck.py` 只用于证明 10 个示例按文档规则可复算，不作为生产代码引用。本单只创建公开仓库并登记为交付 `assets[]` 的 `github_repo`，不涉及 Pull Request，故交付正文不提供 `github_pr_url`。
