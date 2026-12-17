# 学术 PPT 模板与格式适配 Skill 提交说明

**Skill 名称**：`academic-ppt-template-adapter`（`ppt-710fbc72`：学术 PPT 模板与格式适配）

---

## 一、好任务（问题定义与科研场景价值）

在会议汇报、课题组答辩与机构统一模板迁移中，将已有演示稿（如旧版 4:3 幻灯片）或科研论文材料适配到新的目标 `.pptx` 模板，远不止“换个配色”那么简单：

1. **常见痛点**：现有 Agent 往往直接从空白 `Presentation()` 重建幻灯片，假冒模板配色而未真正继承目标母版（`slideMaster`、`theme1.xml`、真实 `slide_layouts` 与徽标页脚）；跨画幅比例迁移（如 4:3 → 16:9 或 16:9 → 4:3）时按画幅比例硬拉图片导致图表坐标轴与图形拉伸变形；正文框变窄后把字号硬压到 7–8 pt 导致现场无法阅读；或仅修了前 3 页、第 4 页起版式漂移且丢失原有表格与讲稿备注。
2. **核心价值与边界**：本 Skill 专注于“目标母版结构深度勘察 → 起始稿无损拆解与论文证据定位 → 真母版继承的批量适配与等比图文回流 → 导出渲染与 10 项不变量验真”全流程；不擅自篡改科研数据与图表编号，不伪造未执行的外部软件渲染结果。

---

## 二、好作品（Skill 架构、三大脚本与 10 项验真规则）

本提交包全部为纯 UTF-8 文本文件，针对 64 请求 / 900 秒预算组织为 6 阶段执行手册与三大核心可执行脚本：

1. **核心规范与模板资源（`SKILL.md`、`references/template_adaptation_spec.md`、`templates/`）**：
   - 规定母版继承、占位符缺失回退、可解释字号阶梯（标题 `21→18.5→17 pt`、正文 `16→11 pt` 严格下限）、WCAG 2.1 对比度（正文 `>= 4.5:1`、徽标/小字 `>= 3.0:1`）、单图/多图等比缩放与批量整册一致性规则。
2. **三大核心脚本（`scripts/`）**：
   - `scripts/profile_template_and_source.py`（Phase 0 勘察器）：只读快照 `/input/` 并计算 SHA-256；深度解析目标 `.pptx` 模板的画布尺寸、`slideMaster1.xml` 与 `theme1.xml` 指纹（主题字体、主题色及 WCAG 对比度）、全部 `slide_layouts` 与占位符坐标，自动识别母版上的静态徽标/页眉条作为 `master_exclusion_zones` 并计算每套版式的 `safe_content_box_in`；若输入含起始 `.pptx`，无损拆解全部页面、原生表格、讲稿备注及提取原始嵌入图片（记录真实像素与纵横比）至 `source_deck_ir.json`，同时索引随附论文的图表锚点至 `paper_index.json`。
   - `scripts/migrate_and_adapt_deck.py`（Phase 2 真母版迁移与批量适配引擎）：
     - 直接以 `Presentation(target_template)` 为基底，安全清理模板示例页后保留 100% 母版与主题 XML；同时支持**旧稿整册自动迁移（`--source-deck`/`--source-ir`）**与**声明式计划适配（`--plan`）**。
     - 对整册全部内容页统一标题基准坐标、主题色系、字体配对（中英自动搭配）、页脚出处与页码，避免“只修前三页”；所有单图及 2–3 图并排均严格锁定原始像素纵横比嵌入安全区并避让母版徽标区；使用目标主题色渲染原生可编辑表格（自动计算表头文字 WCAG 高对比前景色），保留全部讲稿备注并输出 `evidence_map.json/.md`、`adaptation_manifest.json` 与 `deviation_report.json`（逐页记录任何占位符回退、字号步降或缺失图异常）。
   - `scripts/verify_adaptation.py`（Phase 4 预览渲染与 10 项独立不变量审计 `A1`–`A10`）：
     - 优先通过 LibreOffice `soffice` + `pdftoppm` 渲染真实 PDF 与逐页 PNG 预览（无 LibreOffice 时启用诚实标注的 Python OOXML 渲染器，含母版静态徽标绘制，并在 `render_report.json` 中记录系统缺字检测结果）。
     - 独立检验：`A1` OOXML 可编辑性、`A2` **真母版/主题字体与色板/母版静态徽标/画幅尺寸继承校验**、`A3` 整册内容页标题坐标与批量一致性、`A4` 安全边界/母版徽标避让与零重叠、`A5` 全部嵌入图片纵横比零拉伸校验（`rel_err <= 2%`）、`A6` 字号下限 + WCAG 2.1 对比度 + 系统字体检测、`A7` 起始稿页面/原生表格/图片/讲稿备注零丢失、`A8` 页级证据映射完整性与论文图号核验、`A9` 预览渲染与 `result.json` `output_contract` 合规、`A10` `adaptation_manifest.json` SHA-256 溯源一致性。

---

## 三、好效果（离线合成自测验证与限制说明）

> **诚实说明**：以下验证全部基于提交前在隔离临时目录中运行的**本地离线合成自测**（`scripts/run_self_test.py` + `examples/synthetic_template_case/`），不代表平台 3 个固定隐藏案例的正式评测或与基础 Agent 的官方对比分数。

运行 `python3 -B scripts/run_self_test.py` 全部 5 组测试通过：

1. **4:3 旧稿 → 16:9 带徽标母版整册自动迁移（Test 1 — PASS）**：构造含封面、要点、单图、原生表格、双图并排及讲稿备注的 5 页 4:3 起始稿与带顶部色条及右上角 `SCI-CONF 2026` 徽标的 16:9 模板，端到端执行勘察、整册迁移、写 `result.json` 与独立审计，达成 **10/10 PASS**（母版徽标、主题色/字体、表格、全部图片纵横比与备注完整保留）。
2. **声明式计划 + 多图并排 + 论文证据映射适配（Test 2 — PASS）**：按 `adaptation_plan_example.json` 适配至 16:9 模板并关联 3 页合成论文的 `Figure 1`、`Figure 2`、`Table 1`，达成 **10/10 PASS**。
3. **反向跨比例适配（16:9 → 紧凑 4:3 模板，Test 3 — PASS）**：将同份内容无缝回流至 `10 × 7.5 in` 4:3 模板，零溢出、零图片拉伸，达成 **10/10 PASS**。
4. **缺失图源文件容错验证（Test 4 — PASS）**：引用不存在图片时引擎不崩溃，在 `deviation_report.json` 中准确记录 `missing_figure_asset` 并在安全区渲染带图号占位框。
5. **对抗性缺陷检出验证（Test 5 — PASS）**：人工注入四类典型失败——横向拉伸图片 1.45 倍、偏移第 4 页标题 0.8 英寸模拟半截适配、把第 2 页正文字号压到 7.5 pt、以及用空白非模板 `Presentation()` 冒充模板成品——`verify_adaptation.py --strict` 精准拦截 **`A2`（伪母版）、`A3`（批量漂移）、`A5`（图片拉伸）、`A6`（7.5 pt 字号崩塌）与 `A10`（SHA-256 漂移）**。
6. **人工视觉复查与限制说明**：逐页检查了 Test 1 渲染出的 16:9 成品 PNG 预览，确认母版色带与 `SCI-CONF 2026` 徽标在全部 5 页完整继承且无内容遮挡、跨页标题基准对齐、双图并排比例自然无拉伸、原生表格清晰；本地 Windows 环境未安装 LibreOffice，故离线自测在 `render_report.json` 中如实声明采用 Python OOXML 回退预览器（评测容器提供 `office-renderer` 与 `pdf-render-tool`，运行时会自动优先使用 `soffice` + `pdftoppm`）。
