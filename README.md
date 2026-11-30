<div align="center">

<img src="assets/icon-512.png" width="104" alt="jiege-writing">

# 杰哥写作 · jiege-writing

**把中文课程论文从「作业要求」做到「可提交的 Word 成稿」**

读要求 → 核验文献 → 写正文 → 排版 → 自检，一条流水线走完

[![Release](https://img.shields.io/github/v/release/mio929/jiege-writing?color=2b8a3e&label=release)](https://github.com/mio929/jiege-writing/releases)
[![License](https://img.shields.io/github/license/mio929/jiege-writing?color=2b8a3e)](LICENSE)
[![Python](https://img.shields.io/badge/python-3.9%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/)
[![Agent Skills](https://img.shields.io/badge/Agent%20Skills-compatible-6c5ce7)](https://agentskills.io)
[![Stars](https://img.shields.io/github/stars/mio929/jiege-writing?color=d4a017)](https://github.com/mio929/jiege-writing/stargazers)

Claude Code · OpenAI Codex · Google Antigravity · WorkBuddy · Cursor · VS Code Copilot

</div>

---

## 目录

- [这是什么](#这是什么) · [30 秒看效果](#30-秒看效果) · [它怎么工作](#它怎么工作) · [六步工作法](#六步工作法)
- [能力边界](#能力边界) · [一张实测的账](#一张实测的账) · [常见错误对照](#常见错误对照)
- [安装](#安装) · [常见问题](#常见问题) · [已知限制](#已知限制)
- [目录结构](#目录结构) · [示例](#示例) · [Roadmap](#roadmap) · [使用须知](#使用须知)

## 这是什么

一个给 AI 用的**中文论文写作技能**。装进 Claude Code、Codex、Antigravity 这类支持 [Agent Skills](https://agentskills.io) 的工具后，它会把「写一篇中文课程论文」拆成六步，用脚本把格式问题提前钉死，把判断留给你和模型。

它不生成观点，也不替你读文献。它管的是最容易丢分的那部分：字号、行距、字体、上标、文献著录、交叉引用、图表题注、字数口径。

| 做法 | 结果 |
| :--- | :--- |
| 手工调 Word | 八轮之后说不清哪次把字体弄乱了，格式全靠记忆维持 |
| Markdown 转 docx | 中文字体、上标、悬挂缩进、域代码被压平，看着像，查起来不过 |
| **spec + 脚本** | 文字与排版分离，改文字不碰格式，每轮报数字指标 |

## 30 秒看效果

```bash
pip install python-docx lxml
git clone https://github.com/mio929/jiege-writing.git && cd jiege-writing

python skills/jiege-writing/scripts/build_docx.py \
       skills/jiege-writing/assets/example_spec.json -o 试排.docx

python skills/jiege-writing/scripts/check_docx.py 试排.docx --strict
```

最后一条命令读回生成的 docx，打印这样一份体检报告：

```text
字体组合：{('Times New Roman', '宋体'): 321}
字号分布（半磅）：{'24': 243, '36': 3, '28': 9, '18': 45, '21': 19}
上标：126 处，字号 {'24': 126}
行距：{('360', 'auto'): 94}
孤行控制关闭：94 / 94
域：文献 24 ｜章节 1 ｜书签 35
文献：19 条，正文引用涉及 19 条
字数：正文 4979 汉字 + 34 英文词 ｜ Word 口径估算 5787

✓ 未发现格式异常
```

异常项打叉、以退出码 1 结束，可以直接挂到 CI 上卡交付。

## 它怎么工作

```mermaid
flowchart LR
    A["作业要求<br/>PDF / 截图 / Word"] --> B["拆成可核对清单"]
    B --> C["文献核验<br/>Crossref DOI 回查"]
    C --> D["spec.json<br/>正文 · 引用 · 图幅"]
    D --> E["build_docx.py<br/>字体 · 编号 · REF 域"]
    E --> F["insert_figs.py<br/>图 + 图注"]
    F --> G["check_docx.py<br/>十一项自检"]
    G --> H["可提交的 .docx"]
    G -. 异常回修 .-> D
```

**正文与排版分开**是整套设计的地基。`spec.json` 只放文字与引用键，字体、行距、编号、书签全由脚本生成。改一句话不会碰格式，换一个学校的模板也不会动内容。

```json
{
  "title": "农田土壤水肥盐一体化智能调控方法评述",
  "abstract": "……",
  "keywords": "水肥一体化；水盐调控；智能灌溉；土壤盐渍化；决策支持系统",
  "blocks": [
    ["h1", "1 引言"],
    ["p", "盐渍化是灌溉农业最常见的退化形式{{ref1}}。"],
    ["h1", "2 方法的原理与测度"],
    ["p", "……"]
  ],
  "refs": { "ref1": "作者. 题名[J]. 刊名, 年, 卷(期): 起止页." },
  "word_target": [4500, 5000]
}
```

## 六步工作法

| 步 | 做什么 | 关键约束 |
| :-- | :--- | :--- |
| 1 | 读要求 | 先看版式再看文字；扫描件不走 OCR；选题不明先问 |
| 2 | 核验文献 | Crossref DOI ＞ 期刊官网 ＞ 搜索快照；按题名检索会错配 |
| 3 | 定字数搭结构 | 字数从作业文件来，口径要问清（纯正文 vs Word 统计） |
| 4 | 生成 docx | 标题必须「编号 + 半角空格」；引用按首次出现自动编号 |
| 5 | 交付前自检 | 交叉引用、域、排版三道，前两道肉眼看不出来 |
| 6 | 交付说明 | 改了哪里、还剩什么要人工确认、文件在哪 |

## 能力边界

| 能做 | 不做 |
| :--- | :--- |
| 一至三级标题、多文献合并引用 `[1-3]` | 目录、页码、页眉页脚 |
| 字体字号行距、首行缩进、孤行控制 | 学位论文（封面、声明页、致谢页） |
| GB/T 7714 著录、作者截断、标点按语种切换 | 自动判断该引哪篇文献 |
| 三线表、插图与图注、交叉引用域 | 用图像生成模型造图 |
| 中文稿与英文稿（`"lang": "en"`） | 替你论证 |

## 一张实测的账

用这个技能实跑一篇方法学评述的真实数字，不是估算：

| 项 | 数值 |
| :--- | :--- |
| 用户给的条件 | 一句话：4500–5000 字、1–2 个表格、方法学评述、不署名 |
| 核验文献 | 20 个 DOI 换 17 条可用条目 |
| 初稿 | 5062 字，超上限 |
| 两轮调整后 | 4637 字（正文）、Word 口径 5338 |
| 结构调整 | 5.2 一节 707 字偏胖，拆成两节，拆后最大 409、最小 222 |
| 表格 | 2 个三线表（脚本不管，走占位段后处理） |
| 最终自检 | 十一项全绿 |

**字数这件事值得单说**：目标 4500–5000，正文 4637 达标，但 Word 统计 5338 已经超了 338 字。差的 701 字来自标题、摘要关键词和表格，学校的统计里全都算。写作前不问清按哪个口径，交上去就可能被判超。

## 常见错误对照

这些是实际踩出来的，`references/docx-pitfalls.md` 里有成因与改法：

| 现象 | 正确做法 |
| :--- | :--- |
| 引用显示成 `[[1]]` | 编号格式已带方括号，别在域外再套一层 |
| 合并引用变成 `[1][2][3]` | 数字图片开关，括号只归首尾两个域 |
| 连续两篇写成 `[4,5]` | 应为 `[4-5]`，GB/T 7714 规定连续序号用短横线 |
| 图在页底、图注跑到下一页 | 图和图注包进单格表格，行加 `cantSplit` |
| 表格紧贴下一段正文 | 表后补 6 pt 段前距 |
| α、β 变成全角宋体 | 希腊字母单独拆 run，`eastAsia` 设为 Times New Roman |
| 中文引号显示成窄形 | 含中文标点的 run 加 `w:hint="eastAsia"` |
| 更新域后编号整篇串位 | `_RefWnnn` 必须挂第 nnn 条文献，缓存值要与书签一致 |

## 安装

技能本体在 `skills/jiege-writing/`，整目录拷到对应位置即可。

<details open>
<summary><b>Google Antigravity</b></summary>

```bash
# 全局：Antigravity App 与 CLI 共用这一个目录
cp -r jiege-writing/skills/jiege-writing ~/.gemini/config/skills/

# 项目级：只在当前工作区生效
mkdir -p .agents/skills
cp -r jiege-writing/skills/jiege-writing .agents/skills/
```

App 只读 `~/.gemini/config/skills/` 与工作区的 `.agents/skills/`（也向上找父目录，旧写法 `.agent/skills/` 仍兼容）。CLI 还会多认 `~/.gemini/skills/` 与 `~/.gemini/antigravity-cli/skills/`。装完开新会话，或 TUI 里 `/skills reload`，再输入 `/jiege-writing` 显式调用。

</details>

<details>
<summary><b>Claude Code</b></summary>

```bash
cp -r jiege-writing/skills/jiege-writing ~/.claude/skills/
# 项目内共享则放到 .claude/skills/
```

</details>

<details>
<summary><b>OpenAI Codex</b></summary>

```bash
cp -r jiege-writing/skills/jiege-writing ~/.agents/skills/
# 也认 ~/.codex/skills/，项目级用 .agents/skills/
```

</details>

<details>
<summary><b>WorkBuddy（国内版）</b></summary>

```bash
cp -r jiege-writing/skills/jiege-writing ~/.workbuddy/skills/
# 项目级放 .workbuddy/skills/
```

</details>

<details>
<summary><b>豆包桌面端（工作界面）</b></summary>

左侧「插件 · 技能 · 伙伴」→「技能」→ 添加 → 上传技能，选 ZIP 或解压后的目录。包内需含 `SKILL.md`，frontmatter 至少要有 `name` 与 `description`。

入口只在**工作界面**有，普通聊天页看不到；脚本能否执行取决于豆包是否允许调用本地命令。不能执行时，写作规则照常生效，`build_docx.py` / `check_docx.py` 需自己在终端跑。

</details>

<details>
<summary><b>Cursor / VS Code Copilot</b></summary>

Cursor 读 `.agents/skills/` 与 `~/.cursor/skills/`；Copilot 读 `~/.copilot/skills/` 与 `.github/skills/`。两者也都兼容 `.claude/skills/`。

</details>

装完重启会话。Claude Code 与 Antigravity 都能用 `/jiege-writing` 显式调用，其余平台靠描述自动匹配。

**依赖**：Python 3.9+、`python-docx`、`lxml`。读 PDF 要求另需 `pymupdf`；自绘数据图另需 `matplotlib`（系统里要有 SimSun，否则图里中文变方框）。不需要 npm、MCP、任何账号授权。

## 常见问题

<details>
<summary><b>为什么不直接让模型写 Markdown 再转 Word？</b></summary>

转换工具会把中文字体、上标、悬挂缩进、域代码全部压平。学校查的是 docx 里的实际格式，不是看起来像。本技能直接生成 OOXML：字体按 `rFonts` 四字体位分流，上标是真上标，交叉引用是真 `REF` 域，Ctrl+单击能跳到文献表。

</details>

<details>
<summary><b>参考文献能自动找吗？</b></summary>

能核验，不能编造。脚本按 DOI 回查卷期页，核不过的条目会明确报错。选题与文献取舍仍需自己判断。「宁可少一条，不可编一条」是硬规则。

</details>

<details>
<summary><b>支持英文论文吗？</b></summary>

支持。spec 里写 `"lang": "en"`：全文 Times New Roman，标签换 Abstract / Keywords / References，首行缩进 0.5 英寸，字数按词计。同样内容英文比中文长约三成。

</details>

<details>
<summary><b>表格为什么不在 spec 里？</b></summary>

`build_docx.py` 只产段落，表格用占位段 `__TABLE_1__` 后处理替换。原因与写法见 `references/case-study.md` 第 4 节——三线表的边框、单元格 `rFonts`、表注绑定，逐格设比写成 block 更可控。

</details>

<details>
<summary><b>插图会不会被 AI 乱生成？</b></summary>

不会，技能里明令禁止。课程论文的图只有三条来路：自己的实测数据、文献原图、自绘示意图。文献图写「（引自文献[n]）」，自绘写「（据文献[n] 改绘）」，没有来源的图不要放。

</details>

<details>
<summary><b>检查脚本不过怎么办？</b></summary>

按报错项逐条改。`--strict` 的退出码是 1，适合卡在交付前。最容易踩的三类：字体混入 Arial、域指向不存在的书签、文献条数与正文引用数不等。

</details>

## 已知限制

| 限制 | 现象 | 绕法 |
| :--- | :--- | :--- |
| 表格 | spec 无 table block，自检对表格是盲区 | 占位段 + 后处理，见 `case-study.md` |
| 图 | spec 无 figure block，图注不做交叉引用域 | 占位段 + `insert_figs.py`，见 `figures.md` |
| 页码与目录 | 未实现 | Word 里手工加页脚 PAGE 域 |
| 页边距 | 写死上下 2.54、左右 3.17 cm | 改 `build()` 里的 `Cm()` 数值 |
| 字号行距 | 可用 `spec["styles"]` 覆盖，但无文档 | 传 `{"title_pt":18,"body_pt":12,"line":1.5}` |

## 目录结构

```text
jiege-writing/
├── SKILL.md                     # 主流程：六步工作法、格式硬指标、已知限制
├── references/
│   ├── input-formats.md         # 从 PDF / Word / 图片里读作业要求
│   ├── checklist.md             # 开工前与交稿前的双份清单
│   ├── writing-guide.md         # 结构编排、篇幅配比、语体与去 AI 味
│   ├── format-spec.md           # 字号字体参数表与 OOXML 键值
│   ├── gbt7714.md               # 六类文献格式、核验流程、常见错误
│   ├── cross-reference.md       # 交叉引用的域机制与手工步骤
│   ├── docx-pitfalls.md         # 踩坑清单：现象 → 成因 → 改法
│   ├── figures.md               # 插图与图注：三条来路、取图、尺寸、故障
│   └── case-study.md            # 一篇 4600 字论文的完整复盘
├── scripts/
│   ├── build_docx.py            # 稿件 JSON → 规范 docx
│   ├── check_docx.py            # 交付前自检
│   ├── insert_figs.py           # 图占位 → 图 + 图注
│   ├── fetch_pmc_figs.py        # 从 PMC 取开放获取原图
│   └── plot_style.py            # 数据图统一样式
└── assets/
    └── example_spec.json        # 最小可运行模板
```

## 示例

`examples/sample-paper.md` 是一篇走完六步流程写出的完整论文：《农田土壤水肥盐一体化智能调控方法评述》。

| 项 | 数值 |
| :--- | :--- |
| 正文 | 4637 汉字（Word 口径 5338） |
| 结构 | 6 个一级章节、13 个二级小节 |
| 文献 | 17 条，全部 DOI 复核 |
| 图表 | 2 个三线表 |
| 过程 | 两轮字数调整、一次小节拆分、十一项自检全绿 |

读它比读文档快：先扫标题层级，再看文献区怎么排的，最后看表格的三条线怎么画。

## Roadmap

- [x] 一至三级标题、多文献合并引用 `[1-3]`
- [x] 交叉引用域与书签一致性自检
- [x] 插图与图注、英文稿模式
- [ ] 表格进 spec（省掉后处理）
- [ ] 页码、页眉与目录
- [ ] 图注自动交叉引用
- [ ] 更多 harness 的实装验证（豆包、Cursor 已按文档支持，缺实测记录）

## 贡献

欢迎提 issue 与 PR。动手前先跑一遍：

```bash
python scripts/build_docx.py assets/example_spec.json -o t.docx
python scripts/check_docx.py t.docx --strict
```

`--strict` 必须退出码 0，否则说明改动破坏了既有格式。新增规则请同时更新 `SKILL.md` 与对应的 `references/` 文档——这个仓库里，文档和代码是同一件事的两面。

## 使用须知

这是写作与排版工具，替代不了你自己读文献、判断和论证。请遵守所在学校或期刊的学术规范，**不得用于代写、代改或任何形式的学术不端**。

`examples/sample-paper.md` 是走完六步流程写出的论文全文，只用于演示格式规范，**请勿直接提交**——它已随仓库公开发布，查重系统可能已经收录。

参考文献请务必自行复核。脚本给的是通行默认值，不是标准答案，各校模板常在这三处不一致：

- GB/T 7714 用 **2015 版**还是 **2025 版**（西文姓氏全大写 vs 只首字母大写）
- 中文条目用**全角标点**（`，．：（）`）还是**半角标点**
- **列不列 DOI**

逐条对照学校给的示例即可，`references/gbt7714.md` 讲了改哪里。

## License

[MIT](LICENSE)
