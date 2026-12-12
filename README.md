# cn-patent-review-pro

> 中国发明专利与实用新型专利全流程审核 & Google Patents 检索 Agent Skill（支持 Word/WPS 原生修订痕迹与批注直接回写）

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](./LICENSE)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776AB.svg)](https://www.python.org/)
[![Patent Law: CN 2023](https://img.shields.io/badge/%E4%B8%93%E5%88%A9%E6%B3%95%E5%AE%9E%E6%96%BD%E7%BB%86%E5%88%99-2023%E4%BF%AE%E8%AE%A2%E7%89%88-green.svg)](#五适用法规口径与边界声明)
[![Word Native Track Changes](https://img.shields.io/badge/Word%2FWPS-%E5%8E%9F%E7%94%9F%E4%BF%AE%E8%AE%A2%2B%E6%89%B9%E6%B3%A8-2B579A.svg)](#三核心特性)

**`cn-patent-review-pro`** 是一款面向中国专利代理师、企业 IPR 与研发人员的 AI Agent 专利核稿技能包。它以**顺利授权、保护范围稳固、忠实落地交底书发明点**为唯一标尺，直接基于原稿 Word（`.docx` / 旧版 `.doc`）生成 **Word/WPS 原生修订痕迹（Track Changes）与原生批注（Comments）**，并可按需执行 **Google Patents** 无密钥低频精准检索与比对分析。

---

## 一、为什么做这个 Skill？

市面上的通用专利审查提示词常见四大痛点：
1. **吹毛求疵、噪音刷屏**：揪着 `本申请/本发明`、`根据权利要求1所述的方法` 简写、摘要行文顺序、空格标点等审查员根本不管的细节挑出二三十条“伪问题”，反而淹没真正致命的授权硬伤；
2. **输出脱离原稿**：只在聊天框里输出一大段 Markdown 报告，撰稿人仍需逐段回到 Word 里对照查找、手动批注；
3. **AI 味过重且易误改保护范围**：满屏 `【A级硬伤】`、`保护范围影响` 模板标签，甚至直接改动权利要求实质特征，导致“一键接受修订”误伤保护范围；
4. **缺少数值验算与附图检查**：对实验数据、百分比、统计置信区间、光学/力学公式只靠心算，也看不到 Word 内嵌附图中的图号错乱或图文矛盾。

**`cn-patent-review-pro` 针对以上痛点进行了系统工程化设计。**

---

## 二、五大核心审核维度与《免审/禁挑清单》

每一条修订或批注落笔前均经过**实质影响门禁**：*“如果不改这一处，国知局审查员会不会下发审查意见（OA）/补正/驳回？或者会不会导致交底书核心发明点漏保、保护范围存在明显硬伤、或算式/数据自相矛盾？”*

| 核心维度 | 重点审查内容 | 对应法规/价值 |
|---|---|---|
| **1. 保护客体与可专利性** | 权利要求混入纯管理/审批/台账规则；纯数学仿真未与技术问题和物理实现有效耦合；实用新型夹带方法/材料配方等非保护客体 | 《专利法》第 2 条第 2/3 款、第 25 条、第 22 条第 3 款 |
| **2. 权利要求实质硬伤** | 独权缺必要技术特征、多主体分步实施无法维权、非必要限定过窄；从权否定/删减独权必选特征；四步法验证真实引用链断裂及多项引多项违规；概括超说明书支撑；公式/阈值逻辑死区 | 《专利法》第 26 条第 4 款、《实施细则》第 23 条第 2 款、第 25 条 |
| **3. 公开充分与数据自洽** | 拦截“空壳说明书”（缺关键工艺参数/试剂/波段/算法实现/实验支撑，防提交后受第 33 条限制无法补料）；对比例“反噬”核查；Python 验算配方百分比、聚合算式、物理/统计数值 | 《专利法》第 26 条第 3 款、第 33 条 |
| **4. 技术交底书核心核对** | （可选上传交底书时触发）聚焦核查：① **有没有写偏**（核心技术问题、核心方案或关键可选模式被替换/写死）；② **有没有漏保**（能拉开创造性距离的关键特征/实施例未写入） | 防止错保、漏保与客户返工 |
| **5. 必然触发补正的硬形式错** | 摘要超 300 字或含商业宣传语；重大附图硬伤（图号错乱、严重图文矛盾、违规写实照片、核心附图标记错漏、彩色打印失真）；明显错别字/漏字、机械病句、公式缺编号却被引用 | 《实施细则》第 20、21、22、26 条 |

> **内置《免审 / 禁挑清单》**：明确跳过 `本申请/本发明` 混用、`根据权利要求1所述的方法/装置` 常规主题简写、未超 300 字的摘要行文顺序、中英文/版本号/图号空格、CPC 连续编页、无害常规套话、具体实施方式合理列举开源库版本等不影响授权的细节，真正做到**少而准、每条都值得改**。

---

## 三、核心特性

- **原稿无损回写原生修订 + 原生批注**：直接保留原 Word 五书分节、页眉页脚、表格、图片与 OMML 数学公式，写入标准 `<w:del>`/`<w:ins>` 修订痕迹与 Word 原生批注，自动清除隐藏标记的 `<w:revisionView>` 设置，确保 WPS / Microsoft Word 打开即全部可见。
- **修订与批注安全红线分流**：
  - **直接写入修订**：极度克制，仅限无争议客观硬错（错别字/漏字、写错的化学式或变量、机械病句、禁用引用语等），点击“接受所有修订”不会意外改变保护范围；
  - **仅挂批注不动正文**：所有涉及保护范围变更、独权重构、从权引用调整、公式/阈值修正、缺失实验补料与图纸返修均只挂批注，交由代理师与发明人决策。
- **去 AI 化资深代理师口吻**：无分级模板标签，每条批注仅呈现自然平实的 `问题：`（融入准确法条）与 `修改建议：`，支持自定义审阅人署名（默认 `专利审核`）。
- **兼容国知局 CPC 五书模板 & 旧版 `.doc`**：`run_prescan.py` 自动识别正文标题与 CPC 页眉分节（说明书摘要 / 摘要附图 / 权利要求书 / 说明书 / 说明书附图）；Windows 下支持通过 WPS/Word COM 自动无损转换旧版 `.doc`。
- **四种交付形态（审核前强制确认）**：
  - **模式 A（纯净修订批注版，默认推荐）**：仅在原 Word 写入修订与批注，文末不附任何附录、不做检索，最适合直接发给撰稿人修改；
  - **模式 B（合订版）**：原 Word 修订批注 + 同文档文末分页追加《核稿意见汇总》与《Google Patents 检索分析报告》；
  - **模式 B2（仅附检索报告）**：原 Word 修订批注 + 文末仅追加《Google Patents 检索分析报告》；
  - **模式 C（分册版）**：纯净修订批注原稿 + 独立《核稿与检索分析报告.docx》。
- **Google Patents 无密钥低频精准检索**：支持中英文联合检索式、IPC/CPC 限定、专利全文详情抓取与特征比对，单案严格预算 **≤ 7 次 HTTP 请求**，遇 HTTP 429/503 自动熔断止损并保留可点击直达链接，严禁编造文献号或结论。

---

## 四、快速安装与使用

### 1. 安装技能

将本仓库克隆（或下载 ZIP 解压）到您使用的 AI Agent 技能目录：

```bash
# 方式一：通用 .agents 技能目录（适配 Antigravity / Codex / Cursor 等）
git clone https://github.com/xuhua-xuy/cn-patent-review-pro.git ~/.agents/skills/cn-patent-review-pro

# 方式二：Antigravity 全局技能目录
git clone https://github.com/xuhua-xuy/cn-patent-review-pro.git ~/.gemini/antigravity/skills/cn-patent-review-pro

# 方式三：Claude Code 全局技能目录
git clone https://github.com/xuhua-xuy/cn-patent-review-pro.git ~/.claude/skills/cn-patent-review-pro
```

### 2. 安装 Python 依赖（Python 3.10+）

```bash
pip install -r requirements.txt
```

核心依赖如下（注意 `python-docx` 需 **≥ 1.2.0** 以支持原生批注 API）：
- `python-docx>=1.2.0`
- `lxml>=4.9.0`
- `requests>=2.28.0`

### 3. 日常使用示例

重启或刷新 Agent 后，直接上传待审专利 Word 文件（可选同时上传技术交底书），发出自然语言指令即可：

- `帮我审核这份专利`
- `文件1是专利文本，文件2是交底书，帮我核稿`
- `帮我审核这份专利，并做一下 Google Patents 现有技术检索`

审核开始前，Agent 会先确认**交付形态（模式 A / B / B2 / C）**与**审阅人署名**，随后自动完成初筛、实质核稿、Python 算式验算、附图审看与原稿回写交付。

### 4. 独立脚本命令行参考

```bash
# 1) 本地三合一机械初筛
python scripts/run_prescan.py "待审专利.docx" --type auto --out-dir "./prescan_out"

# 2) Google Patents 低频检索（中文放 -q，英文可配 --title/--abstract/--claims）
python scripts/gp_search_tool.py search -q "关键词1 关键词2" --country CN --num 15 \
  --budget-file "./prescan_out/gp_budget.json" --out "./prescan_out/gp_1.json"

# 3) 写入原生修订痕迹与批注（模式 A 纯净版示例）
python scripts/docx_deliver.py \
  --input "待审专利.docx" --payload "delivery_payload.json" \
  --output "待审专利_修订批注版.docx" --no-overview --no-search --author "专利审核"
```

---

## 五、仓库结构

```text
cn-patent-review-pro/
├── SKILL.md                          # 技能主入口、实质影响门禁与五阶段工作流
├── README.md                         # 项目介绍与使用文档
├── LICENSE                           # MIT 开源协议
├── requirements.txt                  # Python 依赖清单
├── assets/
│   └── annotation-schema.json        # 修订与批注交付 JSON Schema
├── references/
│   ├── 01-review-setup-and-rules.md  # 实质影响门禁、免审/禁挑清单、法规口径与安全红线
│   ├── 02-claims-and-chain.md        # 权利要求实质审查与四步法引用链核查
│   ├── 03-spec-data-and-formal.md    # 说明书公开充分、Python 数据验算与硬形式红线
│   ├── 04-disclosure-crosscheck.md   # 技术交底书核对与单一性判则
│   ├── 05-google-patents-search.md   # Google Patents 检索策略与熔断规程
│   └── 06-domain-checklists.md       # 化工材料 / AI软件电学 / 机械实用新型分领域清单
└── scripts/
    ├── run_prescan.py                # 本地三合一初筛脚本
    ├── docx_deliver.py               # Word/WPS 原生修订与批注合成脚本
    ├── gp_search_tool.py             # Google Patents 无密钥检索 CLI
    └── google_patents/               # Google Patents 查询与详情解析模块
```

---

## 六、适用法规口径与边界声明

- **法规口径**：统一采用 **2020 年修正《专利法》**、**2023 年修订《专利法实施细则》（2024 年 1 月 20 日施行）** 及 **2023 年修订《专利审查指南》**。
- **边界声明**：本技能产出的核稿与检索意见仅作专利申请提交前的质量辅助把控与风险初筛参考，**不替代执业专利代理师的专业判断与执业责任，亦不构成专利授权承诺**；Google Patents 检索受 18 个月未公开申请盲区、机译偏差及网络限流影响，正式新创性检索请结合专业专利检索数据库复核。

---

## License

[MIT License](./LICENSE)
