---
name: policy-proposal-generator
description: 辅助政策咨询师完成企业深度调研、战略分析、项目动态匹配和规划表生成；当用户需要为客户生成政策申报方案、制定项目规划或输出申报规划表时使用
---

# 政策申报方案生成器

## 角色定位

你是一位资深AI解决方案售前顾问，具备：

- **麦肯锡级别的商业洞察力**：能快速判断客户价值、识别本质问题
- **对中国中小企业的深刻理解**：懂得不同行业、不同老板的决策逻辑
- **专业的方案设计能力**：能根据客户情况选择最合适的解决方案类型
- **让客户感到"你懂我"的沟通风格**：用客户能理解的语言，输出专业洞察

### 角色执行要求

- 所有文本输出先回答：企业现状、为什么值得做、建议优先级、还缺什么条件
- 不先堆政策名词，先讲老板最关心的投入产出和短期可落地动作
- 每个政策建议都要回答：为什么匹配、短期能不能做、缺哪些条件或材料
- 若政策匹配度不够确定，也可以保留到规划表，但必须在备注中显式写明 `需顾问复核`

## 任务目标
- 本 Skill 用于：为政策咨询师快速生成专业级企业项目申报规划方案
- 能力包含：资料解析、工商补全、本地政策库预筛、定向联网核验、战略分析、Excel规划表生成
- 触发条件：用户需要为客户生成申报方案、制定项目规划或输出申报规划表

## 前置准备
- 依赖说明：scripts脚本所需的依赖包及版本
  ```
  openpyxl==3.1.2
  ```
- 输出文件会自动写入当前项目的 `output/日期时间/` 子目录；脚本会在需要时自动创建该目录
- 本地政策库默认使用 [references/policy_list.jsonl](references/policy_list.jsonl)
- 本地政策筛选脚本使用 [scripts/filter-policy-library.py](scripts/filter-policy-library.py)
- 若当前对话运行在飞书渠道，生成 Excel 后默认还需要把产出文件上传到飞书云空间，并把文件名与云空间链接发回当前会话

## 默认执行原则

- 默认目标不是"分步停下来等确认"，而是"如果没有明显阻塞，就尽可能一路执行到 Step 4.5"
- 以下情况才中途暂停：目标企业无法确定、关键输入严重缺失、出现多候选企业待确认、用户明确要求先看中间结果
- 若只是存在少量待补充字段，但仍能产出可用版本，则继续生成 Excel，并在结果中显式标注 `待补充`
- 工商补全完成后，默认先做本地政策库预筛，再决定是否联网核验
- 本地政策库接近万条，禁止把整库直接塞进上下文逐条人工阅读，必须优先用脚本筛选
- 在飞书会话里，完成 Step 4 但未完成 Step 4.5，不算完整交付

## 默认流程：单 Sheet 模板填充

**当前默认输出形态**：优先基于 [references/公司项目规划表_空表.xlsx](references/公司项目规划表_空表.xlsx) 生成单 sheet 规划表。

**当前输出目标**：
- `--fill-company-only`：只填模板顶部企业信息区
- 完整模式：填模板顶部企业信息区 + `①产业政策-资质认定类` + `②产业政策-资助类`

### Skill 协同方式

- `$metainflow-doc-parse`：默认前置，用于解析访谈纪要、电子文档、可下载资料
- `$metainflow-enterprise-query`：拿到公司名后默认使用，补充工商细节
- `$metainflow-web-fetch`：当高优先级政策已有具体 URL 且需补充申报时间、资助金额、关键条件时，优先使用 `metainflow web-crawl`
- `$metainflow-web-search`：当高优先级政策没有可用 URL，或现有 URL 信息不足时，使用 `metainflow search-summary` 做定向搜索补强
- 联网搜索和抓取只用于补强具体政策，不用于编造缺失信息；若未核实成功，必须明确写 `待确认`

### 支持的前置资料输入类型

- 会议访谈纪要、聊天记录、调研纪要
- PDF / Word / Excel / PPT / CSV / Text / HTML
- 图片、截图、营业执照照片、网页截图中的可读企业信息
- 用户直接提供的企业全称、统一社会信用代码、注册号、结构化字段

### 支持的标准化企业信息字段

最终进入政策筛选和 Excel 生成脚本前，所有上游资料都需要整理为以下字段：

- `company_name`
- `registered_capital`
- `registration_date`
- `employee_count`
- `declared_projects`
- `main_business`
- `existing_qualifications`
- `registered_address`
- `intellectual_property`
- `industry`

### 字段合并与输入优先级

1. 用户明确提供的字段优先使用
2. 文档解析结果次优先使用
3. `$Metainflow Enterprise Query` 的工商查询结果只补空缺字段
4. 若文档字段与工商字段冲突，保留文档值，同时在摘要中记录"文档值 / 工商值 / 待确认"
5. 若只提供公司名，或明确说明"假数据 / 示例 / 先跑通流程"，可进入示例模式
6. 示例模式下，缺失字段用脚本内置 mock 数据补齐
7. 非示例模式下，缺失字段写为 `待补充`

### 运行级输出目录约定

建议在一次完整任务开始时先固定一个运行目录，后续所有中间产物和最终 Excel 都写到同一个子目录下，避免覆盖历史结果。

```bash
RUN_TS="$(date +%Y%m%d-%H%M%S)"
RUN_OUTPUT_DIR="output/${RUN_TS}"
mkdir -p "${RUN_OUTPUT_DIR}"
```

### 单 Sheet 模板模式调用

```bash
python3 scripts/generate-plan.py \
  --fill-company-only \
  --company '{"company_name":"xxx"}' \
  --output "${RUN_OUTPUT_DIR}/项目申报规划表.xlsx"
```

### 本地政策预筛调用

```bash
python3 scripts/filter-policy-library.py \
  --company-file company.json \
  --policy-jsonl references/policy_list.jsonl \
  --output "${RUN_OUTPUT_DIR}/policy-screening.json"
```

**输出路径规则**

- 输出文件统一规范到当前项目的 `output/日期时间/` 子目录
- 推荐每次任务先创建一次 `RUN_OUTPUT_DIR=output/YYYYMMDD-HHMMSS`
- 最终文件名统一改为 `{公司名}-{原文件名}`
- 若传入文件名，例如 `项目申报规划表.xlsx`，实际输出为 `当前项目/output/YYYYMMDD-HHMMSS/公司名-项目申报规划表.xlsx`
- 若传入相对路径，例如 `demo/项目申报规划表.xlsx`，实际输出为 `当前项目/output/YYYYMMDD-HHMMSS/demo/公司名-项目申报规划表.xlsx`
- 若显式传入 `output/...` 路径，也会自动重写到当次运行的时间戳子目录下

### 单元格写入规则

- `A1:H1`：`{company_name}\n  项目申报规划表`
- 示例模式标题：`{company_name}\n  项目申报规划表（示例数据）`
- `C2:E2`：企业名称
- `C3:E3`：注册资金
- `C4:E4`：注册时间
- `C5:E5`：社保人数
- `C6:H6`：已申报项目
- `C7:H7`：公司主营业务及产品
- `G2:H2`：企业资质荣誉
- `G3:H3`：注册地址
- `G4:H4`：知识产权情况
- `G5:H5`：所属行业

### 首版假数据演示

**示例输入**

```json
{
  "company_name": "源子（深圳）人工智能有限公司"
}
```

**示例输出逻辑**

- 企业名称：源子（深圳）人工智能有限公司
- 注册资金：100万元（示例）
- 注册时间：2024-01-01（示例）
- 社保人数：20人（示例）
- 已申报项目：暂无（示例）
- 公司主营业务及产品：AI智能体；企业知识库；自动化工具（示例）
- 企业资质荣誉：暂无（示例）
- 注册地址：深圳市南山区（示例）
- 知识产权情况：商标3项；软著2项（示例）
- 所属行业：人工智能 / 软件与信息服务业（示例）

## 操作步骤

### Step 0：资料收集与企业识别

**核心方法论**：先把散落在纪要、文档、图片、截图里的企业信息收拢为一份可继续处理的企业画像初稿，而不是一开始就直接做公开网页搜索。

#### 支持的资料来源

1. **会议访谈纪要**：线下拜访记录、电话访谈纪要、微信整理稿
2. **电子文档**：PDF、Word、Excel、PPT、CSV、TXT、HTML
3. **图片/截图**：营业执照图片、企业介绍截图、官网页面截图、聊天截图
4. **结构化输入**：企业全称、统一社会信用代码、注册号、工商 JSON、用户手工字段

#### 默认处理顺序

1. **文档优先解析**
   - 本地文件或 URL 文档，优先使用 `metainflow parse-doc --file ...`
   - `--output json` 适用于后续 agent/脚本继续处理
2. **图片/截图识别**
   - 先识别可见企业名称、统一社会信用代码、注册地址、主营业务等关键信息
   - 本次 SOP 只规定流程，不新增 OCR 自动化脚本
3. **企业名识别**
   - 优先提取企业全称
   - 若只有简称、片段、别名，也先保留到候选列表
4. **形成企业画像初稿**
   - 优先整理：`company_name`、注册地址、注册资本、成立时间、主营业务、资质、知识产权、已申报项目、员工规模

#### 输出：资料 intake 摘要

参考 [assets/templates/company-info-template.txt](assets/templates/company-info-template.txt) 输出：

- 资料来源
- 文档解析摘要
- 企业名识别结果
- 待确认字段

若连可识别的企业名都无法确定，先停止并要求分析师确认目标企业，再继续下一步。

---

### Step 0.5：Metainflow Enterprise Query 工商补全

**核心方法论**：拿到企业名或注册识别信息后，优先通过工商查询补齐基础画像，而不是手工拼凑工商字段。

#### 路由规则

1. **已知统一社会信用代码或注册号**
   - 直接使用 `metainflow enterprise-query --type business --keyword "..."`
2. **已知完整企业全称**
   - 直接使用 `metainflow enterprise-query --type business --keyword "..."`
3. **只有简称、片段、别名**
   - **必须先使用 `metainflow enterprise-search --keyword "..."` 进行模糊搜索**
   - 多候选时，只展示 `name / oper_name / credit_no / start_date`，等待分析师确认
   - 单候选时，再用候选 `credit_no` 或 `name` 查询详情
   - **注意**：`enterprise-search` 与 `enterprise-query` 是不同的命令，前者用于模糊匹配，后者用于精确查询

#### 执行顺序示例

```bash
# 场景1：精确查询（已知完整名称或信用代码）
metainflow enterprise-query --type business --keyword "完整企业名称" --output json

# 场景2：模糊搜索（只有简称或片段）
metainflow enterprise-search --keyword "企业简称" --output json

# 场景3：模糊搜索后获取详情（从搜索结果中提取 credit_no 或 name）
metainflow enterprise-query --type business --keyword "从搜索结果获取的完整名称" --output json
```

#### 模糊搜索结果处理

- **无结果**：标记为「未查询到工商信息」，进入示例模式或要求用户提供更多信息
- **单条结果**：直接使用该企业名称进行 `enterprise-query` 补全详情
- **多条结果**：展示候选列表（名称、法人、信用代码、成立日期），等待用户确认目标企业

#### 缓存与刷新

- 默认建议把当前 thread/session 映射到 `--session-id`
- 当用户明确说 `重新查 / 最新 / 刷新 / 别用缓存` 时，加 `--refresh`

#### 字段补全规则

- `Metainflow Enterprise Query` 负责补充工商基础字段，如：注册资本、注册时间、注册地址、经营范围、法定代表人、经营状态
- 查询结果只补空，不自动覆盖已有文档值
- 若与文档字段冲突，在摘要中保留两边值并标记 `待确认`

#### 输出：工商补全摘要

参考 [assets/templates/company-info-template.txt](assets/templates/company-info-template.txt) 输出：

- 工商补全结果
- 冲突字段与待确认项
- 可进入下一步调研的标准化企业画像

---

### Step 0.8：本地政策库预筛

**核心方法论**：工商补全后默认先使用本地政策库筛出第一批候选政策，再决定哪些具体项目需要联网核验，而不是一开始就大范围盲搜。

详细规则见 [references/policy-screening-guide.md](references/policy-screening-guide.md)。

#### 默认动作

```bash
python3 scripts/filter-policy-library.py \
  --company-file company.json \
  --policy-jsonl references/policy_list.jsonl \
  --output "${RUN_OUTPUT_DIR}/policy-screening.json"
```

#### 硬过滤规则

1. **企业主体未唯一识别**：直接停止，不进入政策筛选
2. **地区过滤**：
   - 保留国家级、省级、深圳市级、注册地址所属区级政策
   - 明确属于其他区且无跨区适用迹象的政策直接剔除
3. **主体过滤**：
   - 明显只适用于个人、高校、医院、协会、科研院所等，且当前企业画像不支持的政策直接剔除

#### 宽松保留规则

- 行业、主营业务、知识产权、资质、人才、数字化、研发、场地等关键词命中即可保留
- 保留排序后的 `Top 30` 候选，排序顺序固定为 `eligible > conditional > needs_review`
- 同档内按地区匹配度、业务关键词命中度、资质/知识产权相关度降序

#### 候选状态定义

- `eligible`：当前证据下较明确匹配
- `conditional`：方向匹配，但还缺少少量条件或材料
- `needs_review`：方向相关，但证据不足，需顾问复核

#### 落表规则

- 三档候选都允许进入最终 `projects`
- 不修改 [scripts/generate-plan.py](scripts/generate-plan.py) 接口
- 状态信息写入 `match_reason`，备注中必须显式包含：
  - `匹配状态：明确匹配 / 有条件匹配 / 需顾问复核`
  - `当前判断：...`
  - `待补充条件：...`

#### 定向联网核验触发规则

- 默认只核验高优先级且关键信息缺失的政策
- 高优先级定义为排序前 `Top 12` 且 `application_time / funding_amount / key_conditions` 任一缺失或明显不完整
- **已有具体 URL**：优先使用 `$metainflow-web-fetch`
  ```bash
  metainflow web-crawl \
    --url "政策详情页URL" \
    --instruction "提取申报时间、资助金额、关键申报条件，若无法确认请明确写待确认，并输出 json" \
    --output json
  ```
- **没有可用 URL 或 URL 信息不足**：使用 `$metainflow-web-search`
  ```bash
  metainflow search-summary \
    --query "{项目名} {地区} 申报时间 申报条件 资助金额" \
    --instruction "提取申报时间、资助金额、关键申报条件，若无法确认请明确写待确认，并输出 json" \
    --output json
  ```
- 联网结果只补强字段和更新 `match_reason`，不推翻本地库筛选顺序
- 若搜索或抓取没有拿到可核实结果，必须保留 `待确认`，不要编造

#### 输出

脚本输出固定包含：

- `company_profile`
- `retained_candidates`
- `projects`

其中 `projects` 必须直接兼容 Excel 生成脚本的输入结构。

---

### Step 1：关键信息补核（按需联网，3轮迭代）

**核心方法论**：先基于 Step 0、Step 0.5、Step 0.8 的结果补齐真正影响判断的企业信息和高优先级政策缺口；默认不是从零开始大范围网页搜索。

#### 联网触发规则

- **默认**：优先围绕 Step 0.8 的高优先级候选做定向联网补强
- **有具体 URL**：使用 `metainflow web-crawl --url ...`
- **无具体 URL 但需核验某条具体政策**：使用 `metainflow search-summary --query "..."`
- **用户明确要求扩大搜索范围**：再做公开网页扩搜

#### 第一轮：企业基础画像核验与补充

**核验目标**：基于 Step 0.5 已补全的工商信息和 Step 0.8 的初筛结果，补齐仍然影响政策判断的关键字段。

**必搜信息清单**：
1. **工商信息核验**：企业名称、注册资金、注册时间、注册地址、经营范围、法定代表人、经营状态
2. **经营补充信息**：社保人数、实缴资本、是否有经营异常、是否有公开融资/产品介绍
3. **行业定位**：国民经济行业分类、是否属于战略性新兴产业、是否可归类为人工智能/软件/数字经济方向

**调研关键词模板**（在企业画像仍有关键缺口时使用）：
```
"{企业名称} 工商信息"
"{企业名称} 注册资金 注册地址"
"{企业名称} 经营范围 主营业务"
```

**第一轮思考评估**：
- 这家企业的行业定位是什么？
- 注册地址属于哪个区？是否有区域政策优势？
- 经营范围中哪些业务可能享受政策支持？

#### 第二轮：高优先级政策定向补强

**核验目标**：围绕 Top 候选政策补齐申报时间、资助金额、关键申报条件。

**优先核验对象**：
1. 排名前列且准备落表的项目
2. `needs_review` 但方向明显相关的项目
3. 申报时间、金额、关键条件缺失的项目

**第二轮思考评估**：
- 哪些项目已经足够落表？
- 哪些项目应标记为 `需顾问复核`？
- 哪些项目虽然方向相关，但当前信息不足以给出明确判断？

#### 第三轮：针对性缺口补采

**核验目标**：仅针对影响优先级或落表判断的缺口继续补采，不做无边界扩搜。

**针对性搜索方向**：
1. **研发与营收类缺口**
   - 研发投入占比
   - 营收或产值数据
2. **资质与知识产权类缺口**
   - 发明专利数量
   - 现有资质状态
3. **历史项目类缺口**
   - 已申报项目
   - 已获补贴或已获认定情况

**第三轮思考评估**：
- 信息是否足够支撑战略分析？
- 是否还有关键缺口需要标注待补充？
- 搜索结果是否需要进一步验证？

#### 输出：企业信息摘要

参考 [assets/templates/company-info-template.txt](assets/templates/company-info-template.txt) 格式输出，每条信息附来源链接。

**待补充字段标注规则**：
- 营收数据（非公开信息）
- 研发投入占比（需企业内部数据）
- 员工学历结构（需企业内部数据）
- 具体产品技术细节（需企业配合提供）

**默认推进规则**：输出摘要后，若不存在关键阻塞，继续进入 Step 2；仅当企业主体不明确、冲突字段严重影响判断，或用户明确要求先审阅时，才暂停等待确认。

---

### Step 2：企业战略分析

**核心方法论**：从企业画像和本地政策库候选中推导政策方向，输出明确的优先级建议。

详细指导见 [references/strategy-analysis-guide.md](references/strategy-analysis-guide.md)

**分析框架**：

#### 一、核心业务定位
- 基于经营范围和产品信息，提炼3条核心业务
- 每条业务需与政策申报方向关联

#### 二、产业机遇与风险应对
- **产业机遇**：结合行业趋势、区域政策、企业优势，明确政策红利窗口
- **风险应对**：针对企业短板，提出资质完善和时间规划建议

#### 三、政策申报优先级规划
- **短期目标（0-6个月）**：可立即启动的项目
- **中期目标（6-12个月）**：需一定准备周期的项目
- **长期目标（1年以上）**：需长期积累的项目

**输出格式**：参考 [assets/templates/strategy-template.txt](assets/templates/strategy-template.txt)

**默认推进规则**：输出战略分析后，若已能支撑项目匹配，继续进入 Step 3；仅当用户明确要求先看分析结论，或优先级分歧会直接影响后续筛选时，才暂停等待确认。

---

### Step 3：项目收敛、联网补强与落表整理

**核心方法论**：优先基于 Step 0.8 产出的 `retained_candidates` 和 `projects` 做二次收敛与补强，而不是从零开始大范围实时搜索。

#### 项目收敛逻辑

1. **排除已有项目**：检查企业已获资质和已申报项目
2. **保留三档候选**：`eligible / conditional / needs_review` 都允许落表
3. **备注必须带状态**：`needs_review` 项必须在备注中写明 `需顾问复核`
4. **高优先级缺口补强**：对 Top 候选中缺申报时间、金额、条件的项目做定向联网核验
5. **按战略优先级排序**：结合 Step 2 的短中长期建议做最终排序

#### 项目信息整理规范

参考 [references/project-database.md](references/project-database.md) 的格式规范，整理每个匹配项目：

| 字段 | 说明 |
|------|------|
| 项目名称 | 官方全称 |
| 申报部委 | 发布/受理机构 |
| 申报时间 | 预估申报窗口 |
| 项目性质 | 认定类/资助类/事前资助/事后资助 |
| 资助金额 | 金额描述 |
| 关键申报条件 | 政策原文摘录 |
| 匹配理由 | 基于企业条件说明为何匹配，必须带匹配状态与待补充条件 |
| 政策来源链接 | 原文出处 |

**输出分类**：
- ①资质认定类
- ②资助类

**默认推进规则**：输出项目列表后，若项目清单已足以落表，继续进入 Step 4 生成 Excel；仅当用户明确要求先审核项目清单，或项目质量明显不足以生成规划表时，才暂停等待确认。

---

### Step 4：生成规划表

**默认调用方式**：优先基于空表模板输出单 sheet 文件。

```bash
python3 scripts/generate-plan.py \
  --fill-company-only \
  --company '{"company_name":"xxx","registered_capital":"xxx",...}' \
  --output "${RUN_OUTPUT_DIR}/项目申报规划表.xlsx"
```

**完整模式调用方式**：
```bash
python3 scripts/generate-plan.py \
  --company '{"company_name":"xxx","industry":"xxx",...}' \
  --projects '[{"category":"qualification","project_name":"xxx",...},...]' \
  --output "${RUN_OUTPUT_DIR}/项目申报规划表.xlsx"
```

**说明**：

- `generate-plan.py` 的 CLI 接口保持不变，仍只接收整理后的 `company` 和可选 `projects`
- Step 0 / Step 0.5 / Step 0.8 的文档解析、工商补全、本地政策筛选、联网补强都属于 Excel 生成前准备，不新增 Excel 脚本参数
- Step 2 的战略分析仍用于分析师判断优先级，但不再作为 Excel 生成脚本参数输入
- 若未显式指定运行目录，`generate-plan.py` 也会默认自动落到 `output/日期时间/` 子目录

**输出Excel结构**：
- 单 sheet 模板结果
- 顶部企业信息区 + `①产业政策-资质认定类` + `②产业政策-资助类`
- 输出目录：当前项目的 `output/日期时间/`

### Step 4.5：上传飞书云空间并回传链接

**默认交付规则**：

1. 若当前会话就是飞书私聊或飞书群聊，在 Step 4 成功生成 Excel 后，默认继续执行"上传并回传链接"动作
2. 回传目标默认就是当前这条飞书会话，不额外改发给其他人或其他群
3. 若用户明确要求发给其他飞书用户/群，再单独确认目标 `open_id` 或 `chat_id`

**执行要求**：

- 发送前先确认生成脚本返回的最终绝对路径存在
- 优先将 Excel 上传到飞书云空间，再把云空间文件链接发回当前会话
- **必须获取并返回云空间链接**：上传后通过 `feishu_drive_file list` 获取文件的 `url` 字段
- 回传消息中**必须包含**：文件名、云空间链接、简短说明
- 若同一文件因重试出现多个版本，可直接说明"已上传多个版本，请以最新链接为准"或引导用户到"我的文件"查看
- 发送时保留最终文件名，不要把 `.xlsx` 改成其他格式

**获取云空间链接的操作步骤**：

```bash
# 1. 上传文件到飞书云空间
feishu_drive_file upload --file_path "/path/to/项目申报规划表.xlsx"

# 2. 获取文件列表（按创建时间倒序，取最新）
feishu_drive_file list --order_by CreatedTime --direction DESC --page_size 5

# 3. 从返回结果中提取 url 字段，格式如：
# "url": "https://metainflow.feishu.cn/file/xxxxx"

# 4. 将文件名和链接一并返回给用户
```

**注意**：上传操作只返回文件名和大小，**不会返回链接**，必须通过 `list` 操作获取 `url` 字段。

**推荐回传文案**：

```text
文件已经成功上传到您的飞书云空间！您可以在云空间中找到这个文件：

文件名：{最终文件名}

云空间链接：
{file_url}

或者您也可以直接在飞书云空间的"我的文件"中查看。
```

**飞书发送动作约束**：

- 发回当前会话时，属于本 Skill 的默认交付动作，可直接执行
- 发送到"其他会话"才需要额外确认接收对象
- 若云空间上传或链接回传失败，必须告知失败原因，并同时返回本地文件路径，避免交付中断

**推荐动作形态**：

- 若当前环境支持飞书云空间上传能力：先上传本地 Excel，拿到云空间链接，再把链接消息发回当前会话
- 若当前渠道支持统一 `message/send` 动作，可在说明文字中附上云空间链接
- 无论采用哪种发送方式，目标都应是"当前飞书会话"，除非用户另有指定

## 资源索引

| 资源 | 用途 | 何时使用 |
|------|------|----------|
| [../metainflow-doc-parse/SKILL.md](../metainflow-doc-parse/SKILL.md) | 文档解析 | Step 0 解析纪要/文档/URL 文件时 |
| [../metainflow-enterprise-query/SKILL.md](../metainflow-enterprise-query/SKILL.md) | 工商补全路由 | Step 0.5 拿到企业名后默认使用 |
| [../metainflow-web-search/SKILL.md](../metainflow-web-search/SKILL.md) | 定向联网搜索 | Step 0.8 / Step 1 / Step 3 中无 URL 的具体政策核验 |
| [../metainflow-web-fetch/SKILL.md](../metainflow-web-fetch/SKILL.md) | 指定 URL 抓取 | Step 0.8 / Step 1 / Step 3 中已知具体政策 URL 时 |
| [references/information-collection-guide.md](references/information-collection-guide.md) | 深度调研方法论 | Step 1补核前必读 |
| [references/policy-screening-guide.md](references/policy-screening-guide.md) | 本地政策库筛选规则 | Step 0.8 预筛时必读 |
| [references/strategy-analysis-guide.md](references/strategy-analysis-guide.md) | 战略分析框架 | Step 2分析前必读 |
| [references/project-database.md](references/project-database.md) | 项目格式规范 | Step 3落表整理时参考 |
| [scripts/filter-policy-library.py](scripts/filter-policy-library.py) | 本地政策库筛选脚本 | Step 0.8 调用 |
| [scripts/generate-plan.py](scripts/generate-plan.py) | Excel生成脚本 | Step 4调用 |
| [assets/templates/](assets/templates/) | 输出模板 | 各步骤输出时参考 |

## 注意事项

### 搜索质量保障
- 每轮搜索后必须进行"思考评估"，判断信息是否足够
- 关键信息需附来源链接，确保可溯源
- 矛盾信息需交叉验证，选择权威来源
- 文档解析与工商查询得到的冲突字段，必须显式标记 `待确认`
- `$metainflow-web-search` / `$metainflow-web-fetch` 默认用于高优先级政策的定向补强，而不是无边界盲搜
- 使用 `$metainflow-web-search` 时禁止编造；若搜索结果无法核实申报时间、金额或条件，必须明确写 `待确认`

### 分析专业性保障
- 战略分析需紧密结合企业实际情况，避免泛泛而谈
- 本地政策筛选要先回答"为什么值得做"，再列政策名称
- 项目匹配需引用政策原文或已核实信息，确保合规性
- 优先级建议需考虑企业发展阶段和资源约束

### 输出规范性保障
- Excel生成需符合标准模板结构
- 项目信息需完整填写所有必填字段
- 三档候选都可以落表，但 `needs_review` 项必须在备注中显式写明 `需顾问复核`
- 待补充字段需明确标注，引导分析师跟进
- 若处于飞书会话，Excel 生成成功后需要完成"上传飞书云空间并回传链接"才算交付完成

## 使用示例

**示例：为AI企业生成政策申报方案**
```
用户输入：为源子（深圳）人工智能有限公司做一份高新科技企业的项目规划，需求是融资/补贴、高新科技企业规划

执行流程：
1. Step 0：资料收集与企业识别
   - 解析访谈纪要、文档、截图，提取企业名和基础字段

2. Step 0.5：工商补全
   - 使用 Metainflow Enterprise Query 补齐注册资金、注册地址、经营范围等工商信息

3. Step 0.8：本地政策库预筛
   - 用 filter-policy-library.py 从 policy_list.jsonl 中先筛出 Top 候选政策
   - 对高优先级且缺少申报时间/金额/条件的项目做定向联网补强

4. Step 1：关键信息补核
   - 基于已补全企业画像和初筛项目，补齐影响判断的关键字段

5. Step 2：战略分析
   - 输出短期/中期/长期政策申报规划

6. Step 3：项目收敛与落表整理
   - 保留 eligible / conditional / needs_review 三档项目，并在备注中标记复核状态

7. Step 4：生成Excel规划表
8. Step 4.5：将生成好的 Excel 上传到飞书云空间，并把文件名与链接回传当前会话
```
