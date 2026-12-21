# 电解液逆合成 Benchmark 规格说明

> 版本：**v1.11**（2026-12-21：**Tier 1 金步增补 + 最终文件整理**（§1、§2.1、§2.2、§4.1、§6）——`benchmarks/tier1_reactions.json` 纳入 LR-F06 s2（TFP 高氯酸盐离子交换步，原 review），Tier 1 金步 95→**96**、唯一反应 94→**95**、review 步 24→**23**（总步数仍 119）；最终数据文件统一整理至 `benchmarks/`（`tier0a_anchor.json` / `tier0b_reactions.json` / `tier1_reactions.json` / `tier2_gold.json`，升级前旧版留 `*.v1.json` 备份）；零泄露主体合计 **168 金步 / 166 唯一反应**（Tier 1 96/95 + Tier 2 72/71）。v1.10 记录维持（2026-12-08：**Tier 2 身份重算修复**（§4.2、§6）——v1.7 的 `calibrate` 剔除只重算了路线长度（`n_steps`/`is_final_step`/`f5_route_steps`），漏了重算条目身份（`entry_inchikey`/`molecule_name`/`product_matches_entry`），导致路线收缩后终产物≠声明目标的 **10 条目被 `load_targets` 静默排除**（可评测仅 62/72），且跳过原因误报为 `no gold final product`、把排查带向「提取漏了复分解步」；复核 5 篇原文（T2-0042/0167/0586/3019/5031）确认复分解步**早已被正确提取且 3 要件齐备**，数据未丢失。`tier2_ingest.py` 新增身份重算：按 `entry_id` 升序**贪心**分流（贪心必要——存在 T2-0167-E1↔E2、T2-0586-E3↔E4 这类互相重复簇，独立判定会把整簇删光而真丢反应），冗余者整条剔除并留档 `identity_dropped.covered_by`（6 条），独有条目 retarget：`entry_inchikey` 改指存活终产物、终步 `product_matches_entry` 复位 True、写 `retargeted` 溯源块（4 条：T2-0167-E2→PPMTCl、T2-0586-E4→[C2moxa][OTs]、T2-3019-E1→Pip13Br、T2-5031-E5→TIL 13；名称取自 `tier2/retarget_names.json` 侧车）。**Tier 2 合计 72 金步 / 66 条目 / 71 唯一反应**——唯一反应数不变，即覆盖零损失；可评测率 62/72 → **66/66（100%）**，RDKit 独立重算 InChIKey 复核全部条目「终产物==声明目标」成立；known+known_new_route 占比 66.7%→**70.8%**（≥ 2/3 规则仍达标）；ionic_liquid 类别 19→13 金步。`load_targets` 跳过提示改为 `skip_reason()` 打印两个 InChIKey。v1.9 记录维持（2026-11-09：**wave-4 通道② 执行完成**（§4.2 本节末、§6）——2023+ 专利两波入库：s1（电解液原预设，6 件 → 10 候选）+ s2（邻域扩展预设 x_*，20 件 → 31 候选），合计 26 件 / 41 候选 → **31 条目 / 32 金步**入库、ord_hit 转投 10 条目 / 10 步；Tier 2 合计 **78 金步 / 72 条目 / 71 唯一反应**，B 带回到配额 60–80 区间，组成规则临界达标（known+known_new_route 66.7% ≥ 2/3）；通道③未触发、按主管指示不启用（脚本与 runbook 留档备查）。v1.8 记录维持（2026-11-06）：B 带补足通道定案（§4.2 本节末）——**通道② 2023+ 专利首选**（2023 子集开放、免除 per-model 训练快照核查，统一 ORD 双门筛查不变；EPO OPS key 就位，仓库根 `.env` 自动加载、不进 git）、**通道③ EuropePMC 之外 OA 文献备选**（OpenAlex key 就位，触发条件见 §4.2）；候选口径扩展至电解液邻域成键步（直接生效，非条目不足的降级预案）；三脚本（OA 检索 / 专利检索 / 出处核验）与 runbook（`tier2/供给通道前置工作说明.md`）就绪并冒烟通过；放量执行已完成（2026-11-09，见 v1.9 记录）。v1.7 记录维持：Tier 2 校准剔除——主管裁决新增 `calibrate` 动作，14 个离子交换/复分解非共价退化步移出 gold、转 `tier2/tier2_calibration_steps.json`（auto_eval=false，不计 B 带分母）；Tier 2 合计 **46 金步 / 41 条目 / 39 唯一反应**，B 带分母诚实记 39，低于配额 60–80 下限。v1.6 记录维持：wave-3 定向抓取完成（三轮检索池枯竭，9 篇文献贡献 13 条目/20 金步，`reject` 动作上线）；v1.5 决议维持：配额自 100–150 下调、B 带构成规则（known + known_new_route ≥ 2/3、new_compound ≤ 1/3）、层级→难度带映射（Tier 0→A、Tier 1→C/D、Tier 2→B）、双通道设计与逐条 ORD 泄露筛查）。抓取过程记录详见 `tier1_gold/M1.1_抓取报告.md`、`tier1_gold/M1.2_反应结构化报告.md`。

## 1. 定位与设计原则

本 benchmark 用于测量逆合成平台在**电解液领域**的能力：单步逆合成（跨模型对比）、多步路线搜索（平台级）、验证器领域可靠性（GTAR），并为排序器（Reranker）训练与校准提供正负样本（Tier 3）。被测系统：召回 AiZynthFinder / RXNGraphormer / ReaSyn（计划引入 RetroChimera / G2GT / RetroReasoner），验证 Chemformer / FlowER，排序特征 SAScore / SCScore / RAscore。

需要自建的原因：主流开源逆合成模型大多基于 USPTO / Pistachio / ORD 训练且偏药物分子分布，直接用常规测试集存在**数据泄露**（高估性能）与**领域失配**（缺 F/P/S/B 特征官能团）问题；此前内部使用的小规模评测集仅约 30 条，标准误 ~9%，样本量不足以支撑定量排序。

**设计原则：**
1. **彻底防泄露**：零泄露评测主体 = Tier 1/2 时间切分文献（Tier 1：2024–2026；Tier 2：2022–2026 + 逐条对本地 ORD 语料的产物级泄露筛查）——对外能力分数只出自这里；Tier 0（锚定 + ORD 质量带）明确允许污染并单独标记，永不计入零泄露声明。
2. **强领域相关**：覆盖电解液溶剂、成膜添加剂、阻燃剂、除水除酸捕获剂的化学空间（氟代醚 / S·P / B·Si / 多官能团四类）。
3. **难度梯度**：数据层级之上叠加四带难度（§2.2）。动因：Tier 1 条目全部带 novel_molecule / new_to_electrolyte 标记、63/96 金步产物含氟、B/Si 类仅 8 步可自动评测——全难集合会让各模型集体趴在 0–15% 区间，无法区分「模型不行」与「题不行」。
4. **总量克制**：零泄露评测主体 **168 金步 / 去重后 166 道唯一反应题**（Tier 1 96 步/95 唯一 + Tier 2 72 步/71 唯一，跨层无重复；Tier 2 经 §4.2 wave-4 通道② 专利波补足后回到配额 60–80 区间，并经 v1.10 身份重算修正为现行口径），不再扩张；另有污染允许的校准集 **258 条**（Tier 0a 锚定 25 + Tier 0b ORD 233），只用于回归/GTAR/RL 热身，不进能力分数。难度用**先验特征标注 + 基线解决率实证校准**双轨确定（§4.5）。
5. **可复现与防伪造**：SMILES 仅来自真实文献证据，校验脚本全部落盘 `scripts/`，宁缺毋滥（§3.3）。

## 2. 数据集架构

### 2.1 数据层级（来源与用途维度）

| 层级 | 名称 | 规模 | 来源 | 污染策略与用途 |
| :-- | :-- | :-- | :-- | :-- |
| **Tier 0a** | 锚定健全带 | **25 条** | 经典电解液分子的教科书/工业已知路线（不限时间） | **允许污染**（`contamination: anchor`，不计入零泄露声明）；回归守卫、harness 健全性检查、GTAR 上界参照（§4.3） |
| **Tier 0b** | ORD 质量带 | **150–250 条** | Open Reaction Database 的 USPTO 1976–2016 全量（41 个年度 parquet，CC-BY-SA-4.0）经电解液相关性过滤采样 | **全部在训练池内**（`contamination: in_training`：ORD ⊂ Pistachio/USPTO 训练语料，已核实无 2017+ 专利）；A 带统计量、GTAR 校准质量、RL 热身/奖励塑形、难度先验的频率语料（§4.2 通道 A） |
| **Tier 1** | 专家级金标准集 | **110 条目 / 96 金步**（已完成；95 唯一反应） | 2024–2026 顶刊新型电解液分子，手工精标 | 禁止污染；定性评估、失败归因、化学家盲测；主要承载 **C/D 带**（难端，不代表全集水平） |
| **Tier 2** | 零泄露时间外推集 | **72 金步 / 66 条目 / 71 唯一反应**（v1.10 身份重算后口径；配额 60–80 已达成；可评测率 100%，§4.2） | 2022–2026 时间切分文献（EuropePMC 脚本化批量检索 + 代理提取）+ 2023–2026 专利（EPO OPS，wave-4 通道②）（§4.2） | 禁止污染；自动化大规模评测、新模型定量对比；承载 **B 带**，是排序与消融主战场 |
| **Tier 3** | 排序与验证校准集 | **~1,000+ 正负样本对**（随 Tier 2 入库量弹性调整） | Tier 1/2 真值反应（Pos）+ 系统高分错误输出（Neg） | 验证器阈值校准、排序融合权重学习；按目标分子切分防自证（§4.4） |

### 2.2 难度带（评测语义维度，与数据层级正交）

难度不是单一总分、也不只靠先验判断，而是**用基线解决率实证标定**的独立报告轴：

| 难度带 | 定义 | 组成 | 规模 | 目标解决率 | 用途 |
| :-- | :-- | :-- | :-- | :-- | :-- |
| **A 锚定** | 教科书级已知路线，应解题 | Tier 0a 锚定 + Tier 0b ORD 质量带（**分列报告**；harness 冻结判据只看锚定子集） | 258 | **≥90%**（锚定子集低于 → harness 问题而非化学问题） | 回归守卫、健全性检查、归因基线；ORD 质量带另供 GTAR 统计与 RL 热身 |
| **B 中等** | 已知分子 × 经典转化为主，或常见转化 × 新分子（构成规则见 §4.2 通道 B） | Tier 2（入库先验即 B；终定带以 §4.5 后验为准） | **60–80** | **30–70%**（判别力甜点区） | 模型排序与消融主指标、微调/RL 的 curriculum |
| **C 困难** | 顶刊新分子、稀有杂原子（B/Si）、新方法学 | Tier 1 主体 | ~70 金步 | **0–20%**（headroom 追踪） | 失败归因、化学家盲测、长期进步测量 |
| **D 前沿** | 不可表示 / 不可自动验证 | Tier 1 review 子集：碳硼烷笼（18 步）、计量无解（SP-019）等 | ~19–24 步（随化学家终裁，部分可能回流 C 带） | 不自动评测 | 仅化学家定性评估；**不计入任何自动指标分母**，避免「工具表示能力」污染「逆合成能力」的测量 |

* **带 × 层映射（入库先验）**：Tier 0→A；Tier 1→C/D；Tier 2→B。出报告时以 §4.5 后验为准：先验只定采样配额与入库标注，条目终带随基线解决率矩阵移动（后验覆盖先验）。
* **类别（F / S·P / B·Si / 多官能团）与难度带是两条正交轴**：类别管「考什么」，难度带管「多难」，最终报告为「类别 × 难度带」矩阵（§5.3），不是单一总分。
* **总量核算**：**零泄露评测主体** = Tier 1 金步 96 + Tier 2 金步 72 = **168 路线步**；按 `reaction_smiles` 去重后为 **166 道唯一反应题**（Tier 1 95 + Tier 2 71，跨层无重复；重复拷贝系同文共享断裂，仅为路线完整性保留，计分不重复，见 §6 注意事项 1）。Tier 2 经校准剔除（2026-11-05，14 个退化步转校准池，§4.2）后一度低于配额区间 60–80 下限，经 wave-4 通道② 专利波补足（2026-11-09 完成：39 → 71 唯一反应，回到配额区间；通道③未触发、不启用，§4.2）；**污染允许校准集** = Tier 0a(25) + Tier 0b(233) = 258 条，与零泄露主体分列报告、不进能力分数。Band D 与 Tier 3（派生训练/校准集）不计入评测主体。各带样本量以「能支撑带级结论」为准（B 带 60–80 条时带级解决率标准误 ~±5–7pp @ p=0.5），不追求每类别逐一显著。

## 3. 数据规格

### 3.1 反应 SMILES 约定（USPTO 式，无原子映射）

| 约定 | 内容 |
| :-- | :-- |
| RHS（产物侧） | 仅目标分子；离子对盐允许多片段；**副产物一律不写入 RHS** |
| LHS（反应物侧） | 底物 + 文本命名的试剂/碱/催化剂；**N 当量 = N 个独立片段**（如 2 eq SOCl₂ 写 `O=S(Cl)Cl.O=S(Cl)Cl`）；不进入产物的试剂不复制 |
| 排序 | canonical 片段确定性排序（validator 重建，非转录原文） |
| 硬校验 | RDKit 原子包含性（LHS ⊇ RHS 逐元素）+ 净电荷守恒 + 终步产物与条目 canonical SMILES 的 InChIKey 一致 |

### 3.2 条目 Schema（关键字段）

`entry_id / category / molecule_name / step_index / n_steps / is_final_step / reaction_smiles / reactants_canonical / product_canonical / product_inchikey / conditions / evidence_grade / paper_title / url / extractable / checks{atom_containment, charge_conserved, …} / reactant_details[{smiles, name_as_written, role, smiles_basis, confidence}] / step_notes`，另加 **`difficulty_prior` / `difficulty_band`**（§4.5）与 **`contamination`**（`time_split` / `in_training` / `anchor`；Tier 0b 一律 `in_training`）。

**Tier 2 主底物口径。** `substrate` 标记保留或共同构建目标骨架的前体。偶联和环加成中各自提供骨架的组分均可标为 `substrate`。对已有骨架进行官能化的常规烷基供体、硼源或金属源可标为 `reagent`，即使它们也向产物贡献原子。例如 `T2-0036-E1` 的六氟异丙醇标为 `substrate`，硼氢化钠标为 `reagent`。碱和催化剂分别标为 `base` 和 `catalyst`。

主底物命中可用 `reactant_details` 中的 `substrate` 构建无序的 canonical SMILES 集合，忽略相同底物的当量重复。完整前体匹配还需判断参与构建产物的 `reagent`。路线依赖从完整反应物侧判定，供体若来自前一步，仍计入路线。

### 3.3 防伪造规则（全 Tier 通用）

* 所有 URL **真实访问过**；文献元数据经 **Crossref** 溯源核验（`scripts/check_provenance.py`）。
* SMILES 只允许三种来源：文献原文（`paper_text`）、IUPAC 名反推（`from_iupac_name`）、知名化合物（`known_compound`）；一律 **RDKit 本地重算**，不信任提取代理自报旗标。
* 证据不足（仅摘要、SI 不可达、付费墙）→ 诚实置空留 review，**宁缺毋滥，不编造近似结构**。

## 4. 构建 SOP

### 4.1 Tier 1（已完成）

* 配比：氟代醚 33 / S·P 添加剂 33 / B·Si 25 / 多官能团 19（30/30/23/17%）。
* 产出：110 条目 → 119 步 → **96 金步 / 23 review 步**（LR-F06 s2 于 2026-12-10 升入金标，唯一反应 95）；Crossref 溯源 110/110。
* 采集构成：110 条分三波（wave 1 90 条 + wave 2 19 条 + 定向补录 1 条），全部经同一防伪造管线与 Crossref 溯源，过程细节见 M1.1 报告 §7。已知缺口：四个氟代优先子类（碳酸酯/羧酸酯/砜/磷酸酯）两轮检索供给为 0，补齐需订阅库通道或化学家补录。

### 4.2 Tier 0b（ORD 质量带）与 Tier 2（时间切分文献）：双通道（A/B 已建成；B 带补足通道 wave-4 见本节末）

设计依据：ORD 的 USPTO 覆盖止于 **1976–2016**（41 个年度集；无 2017+ 专利、无电化学策展集），全量落在各被测模型训练池内——直接当 Tier 2 用会把 B 带做成 A 带（测记忆而非能力）。故 ORD 供给 A 带质量（通道 A），B 带仍出自时间切分文献、但规模瘦身并以脚本化检索替代逐篇人工爬取（通道 B）。2026-11 复查 ORD 新增发布（52 个新数据集）：均为 rexgen 论文拆分与 HTE/制药 ELN 数据，仍无 2017+ USPTO 授权——「ORD 不能供给时间切分 B 带」的结论维持不变。

**通道 A（ORD → Tier 0b，A 带质量带）：**
* **数据源**：`uspto-grants-1976…2016` 41 个年度 parquet（~1.14 GB）已下载至 `tier0/ord/raw/`（尺寸校验 41/41，清单 `manifest.json`）；许可 **CC-BY-SA-4.0**——对外再分发派生集须同许可并署名 Open Reaction Database。
* **电解液相关性过滤**（结构层面，非主题层面）：产物含 ≥1 个特征基团——F（含氟代醚/氟代碳酸酯）、碳酸酯 `OC(=O)O`、磺酸酯/硫酸酯、磷酸(酯)/膦酸酯、腈、硼酸酯 B(OR)₃、硅醚 Si–O–C、磺酰基（SMARTS 词表落盘脚本）；MW ∈ [80, 500]；元素白名单 C/H/O/F/P/S/B/Si/N/Li/Na。
* **清洗**：转 §3.1 约定（去原子映射、RHS 单目标化、溶剂移出 LHS 至 conditions）→ canonical 去重 → `validate_reactions.py` 硬检全量重跑。
* **采样与标注**：按转化频率分层采样 **150–250 条**（高频头部为主，保证 A 带先验成立）；全部 `contamination: in_training`；低频长尾不入评测集，留作 RL curriculum 与 Tier 3 负样本挖掘的储备池。
* **附加产出**：ORD 本地化后，`difficulty_prior` 特征 2（转化频率）与特征 3（产物最近邻 Tanimoto）对**所有 Tier** 变为可计算，不再留 `pending`（§4.5）。

**通道 B（2022–2026 文献 → Tier 2，B 带）：**
* **检索式**：`("electrolyte" OR "additive" OR "solvent") AND ("lithium" OR "battery" OR "sodium" OR "cathode" OR "anode")`；时间窗 `2022–2026`（按供给均匀补足，勿因数据库收录滞后阻塞）。下限从 2024 放宽到 2022 的前提是泄露判定不再单靠日期：逐条对本地 ORD 语料筛查（见「清洗与泄露筛查」），兜住最大的公开训练语料；经 EuropePMC API 脚本化批量检索，只进 OA 全文可达且正文含合成程序的论文；付费墙或程序仅藏于 SI 者直接跳过，不逐篇纠缠。**第三轮（wave-3，已完成）转向骨架词 × 合成方法学期刊**：电池域检索两轮后供给枯竭（正文多为商用配方复述、提取桩占比高），wave-3 检索词改为电解液功能分子的**具体骨架名**（氟代碳酸乙烯酯、碳酸亚乙烯酯、环丁砜、1,3-丙烷磺内酯、己二腈/丁二腈、亚磷酸三烷基酯、硼酸酯/硼氧环、LiBOB/LiDFOB 前体、氟代醚/糖醚类等）× 合成操作动词；收尾一轮按**期刊白名单**收敛（Molecules、ACS Omega、RSC Adv. 等正文 experimental 密集的 OA 合成期刊），可用率 90/300，显著高于电池词检索（45/300）。三轮后检索池枯竭；策划与提取按下方难度构成规则执行。
* **结构过滤**：产物 MW ∈ [80, 500]，且含至少一个特征杂原子或官能团（F, P, S, B, Si, 碳酸酯基, 磺酰基, 氰基）。**只保领域相关性，不得再叠加「新颖分子」筛选**——已知分子的再合成/衍生化（经典转化）恰是 B 带的供给主力；Tier 1 已把难端收满，Tier 2 若继续只筛难的，整个基准将没有中间带。
* **配额与难度构成**：目标 **60–80 条 B 带先验反应**（2026-11-05 决议自 100–150 下调：首批 40 金步已入库，ORD 无 2017+ 专利不能补口，电池期刊正文合成程序供给枯竭）；不设 C 带配额（C 带由 Tier 1 承担）；入库时计算 `difficulty_prior`（§4.5）。**难度构成规则**（防 B 带漂向 C）：新增供给以**已知分子 × 经典转化**为主——known + known_new_route ≥ 2/3、new_compound ≤ 1/3；优先单步/两步路线、起始原料常见可购、常见杂原子（C/H/O/F/P/S/B/Si/N/Li/Na），新奇骨架与稀有原子条目不作为供给目标。已入库首批（new_compound 12/30 条目）不做跨层移动，由 §4.5 后验难度切片标注消化。**达成（2026-11-05）**：wave3 新供给策划端达标（known + known_new_route 10/15 = 2/3）；泄露筛查又剔除 2 条 known 侧条目（1 条 Tier 1 重复、1 条 ORD 精确命中转投），落库构成为 new_compound 5/13 条目（38.5%，略超 1/3 上限）——再剔除即跌破配额下限，且该 5 条均为新骨架 × 经典转化（Menschutkin、CuAAC、阴离子交换等），如实记录并由 §4.5 后验切片消化。**校准剔除（2026-11-05）**：14 个离子交换/复分解非共价退化步（cation·X + LiY → cation·Y + LiX 型，无成键断键，对逆合成评测无区分度）经主管裁决 `calibrate` 动作移出 gold → `tier2_calibration_steps.json`（auto_eval=false，A 带校准材料候选，不计 B 带分母；B 带分母诚实记 39 唯一反应）。10 条两步 IL 条目收缩为单步（s1 季铵化成键步成为终步），T2-5031-E5 收缩为两步；T2-0042-E6/E7 整条剔除（膦鎓对甲苯磺酸酯前体为 Cytec 商品试剂，文内无成键步）；T2-4020-E1/E2 的 s1（ChCl+NaOH 释放游离胆碱，原料商品试剂）转校准池、s2 酸碱成盐目标步保留，条目收缩为单步。Tier 2 合计 **46 金步 / 41 条目 / 39 唯一反应**，低于配额 60–80 下限，补足走本节末 wave-4 通道（**2026-11-09 通道② 执行完成：78 金步 / 72 条目 / 71 唯一反应，回到配额区间**；**2026-12-08 身份重算修正后现行：72 金步 / 66 条目 / 71 唯一反应**，见本节末）。
* **清洗与泄露筛查**：步骤 1 标准化（去盐/去溶剂/去原子映射 → Canonical SMILES + InChIKey）→ **本地泄露筛查**：候选产物对本地 ORD USPTO 1976–2016 语料做 InChIKey 精确 / ECFP4 最近邻（Tanimoto ≥0.95）比对，命中即剔除（可转投 Tier 0b 候选池）——原豁免（2026-11-03 裁决）的外部黑名单下载由此本地筛查取代，IID/OOD 分列仍取消 → 步骤 4 可购性对齐（起始原料在底物库可检索或属常见大宗化学品；待用户底物库确定后执行）。残余风险留档：本地筛查盖不住 2017–2022 专利窗（Pistachio 尾部），由防泄露纪律的每模型核实兜底。
* **防泄露纪律**：每接入新模型前核实其训练数据实际版本（是否含 Pistachio 2024+ release、更新的 ORD 快照、2023+ USPTO）；对存疑模型收紧时间窗（如仅用 2024–2026 子集评测）。

**B 带补足通道（wave-4，2026-11-06 定案；2026-11-09 通道② 执行完成、通道③ 未启用）：**

B 带分母 39 当时低于配额 60–80 下限，补足走两条新通道；通道② 两波（s1+s2）执行完成后达 **71 唯一反应 / 72 金步**（金步数为 2026-12-08 身份重算后口径，原报 78；B 带分母以唯一反应计，始终为 71），目标达成，通道③ 未触发。runbook、供给量实测与冒烟记录见 `tier2/供给通道前置工作说明.md`；脚本 `tier2_oa_search.py` / `tier2_patent_search.py` / `tier2_check_provenance.py` 就绪，输出与 EuropePMC 波次同构，下游管线（策划→提取→consolidate→validate→裁决→screen→ingest）不变。

* **通道②（2023+ 专利，首选）**：难度适配性依据——专利 Example 为工艺化学取向，难度分布居中、最贴 B 带中段；working 三要件（用量/温度/收率）因充分公开要求天然齐备，提取质量最高；缺口家族（氟代醚/碳酸酯/磺酸酯）在电解液添加剂专利中覆盖密度极高；Markush 家族直接供给 known + known_new_route（B 带 ≥2/3 组成规则）。官方全文后端 EPO OPS（免费 key，已就位）；gp 非官方接口仅做计数摸底与题录 shortlist（`provenance=PENDING_official_verify`，不入库）。入库纪律：逐 Example 过 working/prophetic 分类（prophetic/unclear 一律弃，§3.3 宁缺毋滥）；单件专利入库条数设上限（防 Markush 家族近重复灌满单一类别）。**泄露纪律：2023 子集开放、免除 per-model 训练快照核查（2026-11-06 主管决定，核查表模板留作备查）；入库前统一 ORD 双门筛查（InChIKey 精确 + ECFP4 Tanimoto≥0.95）不豁免**——专利步骤 ord_hit 概率高于文献（老工艺多），转投 Tier 0b 属正常。**执行结果（2026-11-06–11-09，两波完成）**：OPS key 就位后走 P2–P3 主序列。**s1（电解液原预设）**：题录 287 件 → 全文扫描 → 6 件满足 working 三要件采纳 → 10 候选（T2-P001–P006）→ 筛查 9 pass / 1 ord_hit → **9 条目 / 10 金步**入库（P002/P004 无合格 Example，留诚实桩进 review 审计）。**s2（邻域扩展预设 x_* 八族）**：题录 235 件 → 177 件含用量/收率信号 → 86 件含 working 段 → 官方全文 46 件（277 个 working 段）→ 策划采纳 20 件 → **31 候选（T2-P007–P026）→ 筛查 22 pass / 9 ord_hit → 22 条目 / 22 金步**入库；提取切片 31/31 全过主管独立 RDKit 复检（0 review；策划端修复 8 处结构/立体描述错误后才放行，宁缺毋滥纪律生效）。通道② 合计：26 件专利 / 41 候选 / **31 条目 / 32 金步**入库、ord_hit 转投 10 条目 / 10 步（transfers 累计 20 条目 / 21 步）。单件专利条数上限执行（s2 每件 ≤3 条）。入库后 B 带组成规则达标：known 44 + known_new_route 8 = 52/78（66.7% ≥ 2/3）、new_compound 26/78（33.3% ≤ 1/3），双临界——专利 Markush 家族如预期主要供给 known 侧。
* **通道③（EuropePMC 之外 OA 文献，备选）**：OpenAlex（key 已就位，仓库根 `.env` 自动加载，不进 git）/ Crossref（含 ChemRxiv 预印本）/ DOAJ，覆盖 EuropePMC 盲区（RSC/Wiley/ACS/Elsevier OA）。触发条件（任一成立并经主管确认）：通道② 跑完后 B 带缺口家族仍缺或条目量不足；OPS 全文覆盖/配额受限；需补难带（新方法论）或 A 带基线题源（文献难度呈哑铃分布，与专利的中段互补）。ChemRxiv 预印本纪律：evidence_grade 降一级 + 评测发布前逐条撤稿复查 + ≤1/5 B 带分母。**状态（2026-11-09）：未触发、不启用**——通道② 完成后 B 带已达标（71 唯一反应），且主管明确指示不做 OA 文献放量抓取；脚本、key 与 runbook 留档备查，未来若需补难带/A 带题源再议。
* **候选口径（直接生效，非降级预案）**：不限于电解液相关分子/反应——以**成键步**为主体、分子属电解液邻域家族（季铵/季𬭸盐与离子液体、氟代醚/glyme、环状与链状碳酸酯、磺酸酯/磺内酯/磺酰胺、硼酸酯/螺硼/三氟硼酸盐、亚磷酸酯/磷酸酯/膦酸酯、硅醚/硅氮烷、二腈类）即可收录，应用领域不限（催化、CO2 捕集、药物中间体、表面活性剂等，非电池用途记 `other`/`additive_other` 并注明实际用途）；排除电极/无机材料、聚合物、纯计算/纯表征、仅退化复分解步。B 带归属与 `contamination=time_split` 不变，难度带仍后验（§4.5）。
* **配套小改（已完成，2026-11-06 随 s1 波入库落地）**：`tier2_ingest.py` 已补 `source_type`/`patent_no`/`provenance` 透传（原只透传 pmcid/doi）。runbook §3.3 所记 `year_counts` int/str 混键（JSON 重复键）为已知外观问题，s2 重跑后仍在，未修（consolidate 阶段统一年份类型即可，留待下次管线改动顺带处理）。

### 4.3 Tier 0a 锚定集（已完成，2026-11-10）

25 条教科书级单步反应，手工构造 SMILES，RDKit 全量硬检通过（原子包含 + 电荷守恒），存入 `benchmarks/tier0a_anchor.json`（构建脚本 `scripts/build_tier0a.py`，可复现/可追加）。

覆盖类别（11 类，25 条，无重复）：碳酸酯环加成 2（EC、PC）、碳酸酯酯化 5（DMC、DEC、EMC、五氟丙基碳酸甲酯、二氟乙基碳酸甲酯）、磺酰化 3（甲磺酸甲酯、三氟乙基甲磺酸酯、氟乙基对甲苯磺酸酯）、硅烷化 4（TMS/TBS 氟代烷氧基硅烷 + TMS-咪唑）、酰化 3（三氟乙酸甲/乙酯、氟乙基乙酸酯）、光气法对称碳酸酯 3（双三氟乙基/双氟乙基/二苯基碳酸酯）、卤素交换 1（Cl-EC + KF → FEC）、消除 1（Cl-EC + Et₃N → VC）、环加成 1（丁二烯 + SO₂ → 环丁砜）、磷酸化 1（POCl₃ + EtOH → 磷酸三乙酯）、环化 1（乙二醇 + SO₂Cl₂ → 硫酸亚乙酯/DTD 前体）。

* **不限时间、允许污染**：用途是校验「系统状态」而非测量「模型能力」，单独标记 `contamination: anchor`，**永不混入零泄露声明或对外能力分数**。
* **起始原料必须在底物库内**：保证锚定失败只可能来自召回/搜索/验证链路本身。
* **必跑时机**：① 每次基线评测前先跑（锚定不过 → 先修 harness，勿急于化学归因）；② 任何流水线/底物库/验证器变更后的回归测试；③ GTAR 测试时作为 ≈100% 上界参照。

### 4.4 Tier 3 正负样本与切分

* **Pos**：Tier 1 + Tier 2 清洗后的真值反应；**每对带 `difficulty_band` 元数据**，训练集构成优先 B 带（正负对比信号最密集，最利排序学习；后续若做召回模型 RL 微调即天然 curriculum，C 带仅保留做评估）。
* **Neg**：用现有三路系统对 Tier 2 全部目标跑 Top-10 挖掘——**类型 A** 自身置信度进 Top-3 但正向验证失败或位点竞争错误；**类型 B** 工程不可行（电池禁用试剂、步骤数虚高、原料极贵）；**类型 C** 评分失真（已知易合成添加剂被 SAScore / SCScore / RAscore 评为「难合成」→ 需在排序特征中降低药物导向评分权重）。
* **切分（防自证）**：按**目标分子**划分 Train / Dev / Test，同一文献或同一骨架不得跨切分；Reranker 与融合权重只在 Train 学习、Dev 调参；盲测所用 Tier 1 目标不得出现在任何训练切分。

### 4.5 难度标签

两套标签：**`difficulty_prior`**（先验，入库时计算，规则打分、脚本可复现）与 **`difficulty_band`**（后验，基线评测后定带）。

**先验六特征：**
1. **模板可得性**：关键断裂的 retro-template 能否在 AiZynthFinder 公开模板库查到（可得 → 易）；
2. **转化频率**：反应类别在 USPTO/Pistachio 中的出现频率（酯化、磺酰化、Williamson 醚化等高频类 → 易）；
3. **分子新颖度**：产物对 USPTO 产物的最近邻 ECFP4 Tanimoto 相似度（越高 → 易）；**仅作难度标注、不作剔除依据**（与 §4.2 豁免裁决不冲突：豁免的是「据以剔除」，此处仅「据以打标签」）；
4. **稀有原子**：产物/关键试剂含 B、Si 或超价 P/S（词表与模板薄弱区 → 难）；
5. **路线步数**：文献路线 1 步 < 2–3 步 < 4+ 步；
6. **选择性要求**：存在竞争反应位点、需保护基操作（→ 难）。

> 实施说明：ORD USPTO 1976–2016 语料本地化后（§4.2 通道 A），特征 2（转化频率）与特征 3（产物最近邻 Tanimoto）可直接本地计算，不再留 `pending`；特征 1（AiZynthFinder 模板可得性）待基线环境就绪后回填。此前已入库条目先以**可计算子集**（特征 4/5/6 + 反应类别 SMARTS 启发式频率）出 `difficulty_prior` 初值；实证标定本就会覆盖先验，不阻塞入库。

**实证标定（`difficulty_band`）：**
1. 基线评测后落盘**三路参考系统的 per-task × per-model Top-k 命中矩阵**，任务级结果随评测报告公开，不只给总分；
2. 定带：≥2/3 参考系统 Top-5 命中 → A/B；~1/3–2/3 → B；全灭 → C；真值不可表示或不可自动验证 → D；
3. **后验优先于先验，双标签并存**：「先验易但后验难」的条目是重点归因对象（可能是底物库缺口或验证器误杀，而非模型能力问题）；
4. **防饱和**：每接入新模型或召回模型大版本升级，重算矩阵、重定带；连续两个标定周期被全部参考系统 Top-1 命中的任务 → 退役进回归守卫集（不计入主分），由 2026 滚动文献补新题。

## 5. 评估指标与口径

### 5.1 召回指标
* **单步 Top-k Recall**（$k=1,3,5,10$）：文献真值反应（反应物集合经标准化后一致）出现在模型 Top-k 预测中的比例；跨模型对比的标准口径，不受搜索引擎与验证器质量干扰。
* **Solved Rate @ Top-k**：目标分子在 Top-k 中至少有一条路线与文献真值一致**或**通过验证的比例。⚠️「与文献一致」与「通过验证」两判据须**分列统计**——后者依赖验证器质量，而验证器正是本 benchmark 要校准的对象，混用会在验证器误杀时系统性低估搜索能力，形成循环论证。
* **Exact@k**：预测反应物集合的 Canonical SMILES 与文献记录完全一致的比例（严格指标，测模型对真实合成偏好的拟合度）。
* **Tier 2 逐题参考**见 `tier2/tier2_evaluation_references.json`，按 `entry_id`、`step_index` 和 `product_inchikey` 匹配。主底物命中允许 `substrate_aliases` 所列的具体投料盐替换对应的主底物，完整保留其他条目的离子组成。`last_step_references` 记录文献合写多个转化时可参考的末段前体，用于关键断裂或部分得分。`Exact@k` 仍按文献记录的整步前体比较。
* **Round-trip@k**：预测前驱体经校准的正向模型，产物能回到原目标分子的比例（宽松指标，包容合理替代路线）。
* **ReaSyn 分流率**：`Exact Target Match` / `Analog Match` 分列。

### 5.2 验证器校准（GTAR）
将真值反应直接喂给验证器（Chemformer / FlowER），统计判定「可行」的比例。**总体基准线 ≥95%**；**按 A（锚定）/ B / C 三带分列，锚定带应 ≈100%**——易步误杀是最高优先级修复信号（说明验证器存在领域系统性偏差，而非个别难化学问题）；困难带误杀结合失败归因后再定修复优先级。

### 5.3 分带报告纪律与区分度验收
* 所有指标**按 A/B/C 难度带分列统计**，并给出「类别 × 难度带」矩阵；**禁止只报总平均**（全难集合下总平均趋零会掩盖各环节问题）；Band D 不计入任何自动指标分母。
* **区分度验收（基线评测后执行，任一项不过 → 评测结论不得对外发布）**：
  1. **锚定检查**：**Tier 0a 锚定子集**解决率 ≥90% 且其 GTAR ≈100%，否则冻结结论，先修 harness（底物库 / SMILES 解析 / 搜索配置 / 验证器）；Tier 0b ORD 质量带分列报告（A 带 ORD 行），不触发 harness 冻结判据；
  2. **区分度检查**：B 带三路系统得分应呈梯度——不得全部 <10%，也不得全部 >90%，且非退化系统间分差 ≥5pp；否则难度标定失效，回 §4.5 重分层或调整 Tier 2 配额；
  3. **Headroom 检查**：C 带解决率 ≤20% 且专家预期多数可解（§5.5 标签），确认困难带是 headroom 而非坏题。

### 5.4 分层加权得分（平台级 partial credit）
避免全有全无导致难集零信号：

| 分值 | 判据 |
| :-- | :-- |
| **1.0** | 文献真值路线精确命中（即 §5.1 Top-k Recall 命中口径） |
| **0.7** | 有效替代路线：round-trip 验证通过**且**路线起点全部在底物库可购 |
| **0.4** | 关键断裂正确：命中真值关键断裂位点/模板类别，但试剂、计量、保护基等细节错误（判定实现建议比对主底物骨架片段，脚本落盘留档） |
| **0.1** | 化学有效输出：原子守恒、价态合法、RDKit 可解析，但路线错误（格式分） |

**用途限制（防循环论证）**：加权分仅用于平台整体对比、失败归因与（未来）RL 奖励塑形；跨模型硬对比仍用 §5.1 严格指标（Top-k Recall / Exact@k）；加权分与严格分并列报告，不互相替代。

### 5.5 人工评审与人类天花板
* 化学家对 Top-3 路线按**可执行 (Pass) / 需修改 (Modify) / 不可行 (Fail)** 三档打分，重点核查电池级约束：① 纯度与残留隐患（重金属催化剂残留、卤素离子 $\text{Cl}^-/\text{Br}^-$ 残留、难除水高沸点溶剂）；② 安全与设备合规（$\text{F}_2$ 气、无水 HF、光气级高危操作）；③ 官能团耐受性（含氟/亚磷酸酯等敏感结构在强酸/强碱/高温下是否副反应分解）。
* **人类天花板参照**：每个盲测目标附带**专家预期可解性**标签（无提示可解 / 有提示可解 / 专家亦需长时间检索）。C 带「agent 解决率 ≈0 但专家预期多数可解」→ headroom（好题）；「专家亦不可解 / 真值存疑」→ 剔除或移入 D 带。盲测 50 目标覆盖 B/C 两带（约 B 带 30 + C 带 20）。

## 6. 数据集现状与文件索引（截至 2026-12-21）

| Tier | 状态 | 位置 |
| :-- | :-- | :-- |
| Tier 0a（锚定） | ✅ 25 条教科书级反应、RDKit 全量硬检通过（原子包含 + 电荷守恒），11 类反应覆盖，手工构造 SMILES，`evidence_grade=textbook` | `benchmarks/tier0a_anchor.json`（构建脚本 `scripts/build_tier0a.py`） |
| Tier 0b（ORD 质量带） | ✅ 233 金标准 / 18 复核（相关性过滤 247,337 → 反应式去重 151,251 → 频率分层采样 251 → §3.1 清洗+硬检）；tail 层 102,359 条留作 RL 课程/Tier 3 储备；对外分发需 CC-BY-SA-4.0 署名（派生自 ORD） | `benchmarks/tier0b_reactions.json`（最终文件）；中间产物 `tier0/ord/tier0b/`（`tier0b_reactions.json`、`tier0b_reactions_review.json`、`tier0b_cleaning_report.json`）；采样池 `tier0/ord/tier0b_sample.jsonl` + `tier0b_sample_stats.json`；原始 parquet 与中间产物 `tier0/ord/{raw,products,relevant}/`（不入 git） |
| Tier 1 | ✅ 110 条目 / **96 金步 / 95 唯一反应**（v1.11 口径：LR-F06 s2 升入金标；同文共享仍仅 SP-001/SP-002 s1 一组；LR-F06 s2 为新增独立反应，未增加重复）/ 23 review 步 | **`benchmarks/tier1_reactions.json`**（最终文件；旧版 `tier1_reactions.v1.json` 为 95 金步/94 唯一）；中间产物 `tier1_gold/tier1_candidates.json`、`tier1_reactions.json`、`tier1_reactions_review.json`（24 步，含已升金的 LR-F06 s2）、`reactions_validation_report.json`；报告 `M1.1_抓取报告.md`、`M1.2_反应结构化报告.md`；已核验储备 2 条 `tier1_gold/raw/topup_s_candidates.json`（不入库，供终裁剔除时回填） |
| Tier 2（时间切分） | ✅ **72 金步 / 66 条目 / 71 唯一反应**（v1.10 身份重算后口径，v1.11 未变；唯一反应数与 wave-4 完成时持平，覆盖零损失；contamination 全部 time_split）。构成：首批两波 30 条目/40 金步 + wave3 13 条目/20 金步（三轮检索池枯竭：骨架词 6,590 命中→113 可用；电池词补充 2,085→45；期刊白名单短名单 300→90 可用；采纳 9 篇），再减校准剔除 14 步与 2 条目（§4.2），加 wave-4 通道② s1 9 条目/10 金步 + s2 22 条目/22 金步（执行记录见 §4.2 本节末）。wave3 管线：提取 23 记录（20 完整 + 3 诚实桩）/30 步 → 主管独立 RDKit 复检 + 裁决 → 22 金步 → 泄露筛查剔 2（T2-3000-E1 Tier 1 重复、T2-5009-E1 碳酸丙烯酯 ORD 命中转投）。全池（2026-11-09 全量重跑）：候选 104（base 63 + s1 10 + s2 31）→ ORD 双门筛查 101 → pass 78 / ord_exact 18 / ord_near 3 / tier1_duplicate 2；主管独立 RDKit 复检 138 记录 / 123 步 → gold 115 步 / 96 条目（s2 切片 31/31 全过、0 review）；裁决累计 60 条（promote 29 / allow_duplicate 9 / reject 8 / calibrate 14，本轮消化 46）；ingest 落库 **78 金步 / 72 条目 / 71 唯一**，ord_hit 转投累计 20 条目 / 21 步（去留待定），校准池 14 步，dropped 2；review 遗留 34 步（首批两波 32 + s1 诚实桩 2：P002-E1/P004-E1，留审计）；落库组成 known 44 / new_compound 26 / known_new_route 8（组成规则双临界达标），类别 ionic_liquid 19 / boronate 15 / other 11 / additive 10 / solvent 6 / additive_other 6 / carbonate 5 / salt 5 / nitrile 1；`difficulty_prior` f4/f5 已算（f1/f2/f3/f6 待基线回填） | **`benchmarks/tier2_gold.json`**（最终文件；旧版 `tier2_gold.v1.json`）；中间产物 `tier2/tier2_candidates.json`、`tier2_reactions.json`（+`_review`、`_validation_report`）、`screen_report.json`、`tier2_gold.json`、`tier2_calibration_steps.json`（校准池，不进评测分母）、`tier2_ord_hit_transfers.json`、`tier2_ingest_report.json`；裁决 `tier2/reactions/supervisor_adjudications.json`；原始检索 `tier2/raw/search/`、专利检索 `tier2/raw/search_patent_ops_*/`（s1）与 `..._x_*/`（s2，`x_consolidated/` 含漏斗中间产物）、全文 XML `tier2/raw/fulltext/`、提取切片 `tier2/reactions/extract_wave*.json` + `extract_patent_s1.json`/`extract_patent_s2.json`、候选波次 `tier2/raw/t2_candidates_wave_patent_s1.json`/`_s2.json`（原始数据不入 git） |
| Tier 3 | ⬜ 未开始（依赖 Tier 2 与基线评测） | — |

**评测侧注意事项：**
1. **去重**：SP-001 s1 与 SP-002 s1 反应串完全相同，按 `reaction_smiles` 去重后再计 Top-k Recall 分母；
2. **恒等变换**：SP-007 s2（15-冠-5 络合步）左右多重集相同，视评测口径可过滤；
3. **23 个 review 步**待化学家终裁：碳硼烷笼 18 步（RDKit 不可表示 → D 带）、SP-019 计量缺口无解、SP-027 组分身份存疑、LR-F03×2 / MF-004 低置信提取（LR-F06 s2 已于 2026-12-10 补齐阴离子来源并升入金标）；另有 SP-009 元数据冲突旗标；
4. **LR-B01** MW 1397.93 超 [80, 500] 窗口，窗口旗标保留（去留系化学家终裁）；
5. **可购性对齐**（§4.2 步骤 4）待用户底物库确定后执行。

**脚本索引**：`scripts/validate_tier1.py`（条目级校验）、`scripts/validate_reactions.py`（反应级硬校验，Tier 0b/2 复用）、`scripts/check_provenance.py`（Crossref 溯源）、`scripts/fix_entries_m12.py`（条目修复）；通道 A：`scripts/ord_probe.py`（语料勘察）、`scripts/ord_extract_relevant.py`（相关性过滤）、`scripts/tier0b_sample.py`（频率分层采样）、`scripts/tier0b_clean.py`（清洗入库）；通道 B：`scripts/tier2_europepmc_search.py`（检索+打分+全文抓取）、`scripts/jats_xmltext.py`（JATS 全文 XML→纯文本，供提取代理阅读）、`scripts/tier2_consolidate.py`（候选合并+RDKit 重算）、`scripts/tier2_screen.py`（ORD/Tier 1 泄露筛查）、`scripts/tier2_ingest.py`（金标准入库+ORD 命中转投+calibrate 校准门）。
