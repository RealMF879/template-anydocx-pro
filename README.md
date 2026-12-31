# template-anydocx-pro

**学习一份 Word 的排版与写法，把它变成“给要点就能写”的专属模板 Skill。**

提供一份公文、报告、周报或方案样例，`template-anydocx-pro` 会提取排版、辅助分析写作风格，并结合 AI 助手整理出的风格指南与结构骨架，生成可重复调用的模板 Skill。之后只需提供核心要点，助手就能按模板扩写内容、检查风格，再生成并校验 `.docx`。

```text
Word 样例
  → 解析排版与整理角色
  → 分析风格、编写指南与骨架
  → 构建并自检模板 Skill
  → 提供新要点 → 扩写 → 风格检查 → Word 渲染与格式校验
```

## Pro 增加了什么

[基础版 template-anydocx](https://github.com/RealMF879/template-anydocx) 侧重于复用 Word 排版。Pro 在此基础上增加写作风格层，让模板同时包含“怎么排”和“怎么写”。

| 能力 | 基础版 | Pro |
| --- | --- | --- |
| 提取并复用页面、段落、编号、页眉页脚及表格格式 | 支持 | 支持 |
| 生成后逐段格式校验 | 支持 | 支持 |
| 写作风格统计与分析 | — | 支持 |
| 风格指南与通用结构骨架 | — | 支持，由 AI 助手结合原文编写 |
| 编号、标点、日期、句长及表达规则检查 | — | 支持可量化规则 |
| 根据核心要点扩写全文 | — | 由 AI 助手按指南与骨架执行 |
| 仅排版模式 | 默认用途 | 可通过 `--format-only` 使用 |

## 模板中包含什么

| 生成内容 | 用途 |
| --- | --- |
| `assets/template.docx`、`assets/roles.json` | 保存模板排版及段落角色定义 |
| `references/style_guide.md` | 说明文体定位、结构、常用话术、写作规则、扩写方法及示例 |
| `assets/outline.md` | 保留固定标题与通用话术，将可变内容改成槽位和写作提示 |
| `assets/style_profile.json` | 保存可由机器检查的风格规则 |
| `scripts/style_lint.py` | 检查编号体系与连续性、标题标点、全角标点、日期、句长、必用或禁用表达、残留占位等 |
| `scripts/render_docx.py` | 渲染 Word，执行风格检查及生成后的格式校验 |

脚本负责可精确统计和校验的部分；语气、立场、话术归纳及扩写方法由 AI 助手理解与整理。

## 安装

需要 Python 3.6+、`python-docx` 和 `lxml`：

```bash
python3 -m pip install python-docx lxml
```

如果 AI 助手支持从 `~/.agents/skills/` 加载 Skill，可将仓库克隆到该目录：

```bash
mkdir -p ~/.agents/skills
git clone https://github.com/RealMF879/template-anydocx-pro.git \
  ~/.agents/skills/template-anydocx-pro
```

其他宿主环境请按其 Skill 加载方式安装。完整执行说明见 [SKILL.md](SKILL.md)。

## 在 AI 助手中使用

安装并加载后，上传 Word 样例并说明需求：

> 学习这份周报的格式和写法，做成“项目周报模板”。以后我只给要点，你按这个风格写成完整 Word。

助手会整理格式和写作风格，展示排版要点、代表性话术及结构概要，再确认模板名称、触发词，以及是否保存原文作为范文。**默认不保存原文；仅在用户明确同意时保存。**

模板生成后，可以这样使用：

> 用“项目周报模板”写一份周报，要点是：本周完成登录模块联调；接口测试还剩 3 项；下周安排验收。

扩写应只使用用户提供的事实；缺少的信息标注为 `【待补充】`，不编造数据、日期或工作成果。

## 命令行工作流

以下示例使用默认安装路径。将 `S` 改为实际脚本目录，将 `sample.docx` 替换为自己的样例。

### 1. 解析排版

```bash
S="$HOME/.agents/skills/template-anydocx-pro/scripts"
W="$PWD/docx-pro-work"

python3 "$S/extract_format.py" "sample.docx" -o "$W/work_report"
```

支持 `.docx`、`.dotx`、`.docm`。对于 `.doc`、`.wps`、`.rtf`，会尝试自动转换，能否成功取决于本机转换环境。推荐优先提供 `.docx`，减少格式转换造成的偏差。

### 2. 整理段落角色

阅读工作目录中的 `report.md`，合并格式变体，将不明确的 `para_N` 改为语义化角色，纠正误判并删除偶然格式。

```bash
python3 "$S/edit_roles.py" --work "$W/work_report" --merge-variants

# 如果解析结果中存在 para_1，且它确实是主送机关，可这样重命名：
python3 "$S/edit_roles.py" --work "$W/work_report" \
  --rename para_1=salutation:主送机关
```

一般保留 5–12 个角色即可。**角色整理必须先于风格分析完成**，后续分析和骨架会使用角色名。不要手动修改 `spec.json` 或 `flow.json`。

### 3. 分析写作风格

```bash
python3 "$S/analyze_style.py" --work "$W/work_report"
```

生成的文件包括：

| 文件 | 内容 |
| --- | --- |
| `style_brief.md` | 风格统计摘要 |
| `source_content.md` | 带角色标记的原文 |
| `outline_draft.md` | 结构草稿 |
| `style_stats.json` | 风格统计数据 |
| `style_profile.json` | 可机器检查的风格规则 |

### 4. 编写风格指南与结构骨架

这是需要 AI 助手或人工理解原文的核心步骤，不是运行分析脚本后就自动完成。

先阅读[风格指南撰写规范](references/style_guide_spec.md)，再结合 `source_content.md` 和 `style_brief.md`，在工作目录编写：

- **`style_guide.md`**：必须包含“文体定位、结构、常用话术、写作规则、扩写方法、示例”6 个章节。
- **`outline.md`**：基于 `outline_draft.md` 整理通用骨架，保留固定标题和通用话术，把具体事实替换为 `【槽位】` 及写作提示。

指南应具体到让后续写作助手无需查看原文，也能根据几条要点写出相近口吻的文档。避免只写“语言正式、逻辑清晰”等空泛描述。分析中发现的原文敏感信息应替换为占位符。

### 5. 构建模板 Skill

```bash
python3 "$S/build_template_skill.py" --work "$W/work_report" \
  --name project-report-template \
  --title "项目周报模板" \
  --triggers "项目周报,项目进展汇报"
```

常用选项：

| 选项 | 说明 |
| --- | --- |
| `--out-root` | 指定模板安装目录 |
| `--force` | 用户确认更新后，覆盖同名模板 |
| `--keep-source-text` | 用户明确同意后，将原文随模板保存为范文；原文含身份证号或银行卡号时会被拒绝 |
| `--format-only` | 仅构建排版模板，不需要第 3、4 步 |

默认安装到环境变量 `DOCX_TEMPLATE_SKILLS_DIR` 指定的目录；未设置时使用 `~/.agents/skills/`。

构建前会检查指南与骨架。章节缺失、内容过少、残留填写提示、泄露原文敏感信息、使用不存在的角色或规则块格式错误等，会返回 `BAD_STYLE`。构建自检包含格式检查、骨架渲染和风格检查器运行；**自检失败不会安装模板**。

### 6. 根据要点撰写并生成 Word

让 AI 助手读取新模板的指南和骨架，根据用户要点写出 `content.md`，再依次运行：

```bash
T="$HOME/.agents/skills/project-report-template"

python3 "$T/scripts/style_lint.py" "$W/content.md"
python3 "$T/scripts/render_docx.py" "$W/content.md" \
  -o "$W/项目周报_示例.docx"
```

如果自定义过模板安装目录，请相应调整 `T`。上述脚本负责检查和渲染，正文扩写由 AI 助手完成。若明确需要保留 `【待补充】` 等占位提示，可在检查与渲染命令中使用 `--allow-placeholders`，并在交付时说明待补充项。

## 原文与隐私处理

- 默认不随生成的模板保存原文范文，只有明确同意后才使用 `--keep-source-text`。
- 解析工作目录会包含原文和分析中间文件；“不保存范文”不等于这些工作文件会自动删除。
- 指南和骨架应将具体事实改成通用槽位；构建器会检查原文电话、邮箱、联系人、证件号等敏感信息的残留。
- 模板构建会清理原文正文、正文图片、批注、修订、宏等内容及作者等元数据；页眉页脚作为版式的一部分保留，仍需检查其中的原文专属文字。

## 已知限制

### 排版

- 多分节文档只保留最后一节的页面设置及页眉页脚。
- 文本框、目录、脚注、合并单元格等复杂元素需要生成后在 Word 中补充。
- 所有表格统一沿用原文第一个表格的格式。
- 字体不嵌入文件；电脑缺少相应字体时，Word 会替换显示。

### 写作风格

- 每次只能解析一份文档的排版，单篇原文中的偶然写法也可能被当作风格。可额外提供同类文档文字，由助手在编写指南时综合归纳。
- 机器校验只覆盖可量化规则；语气与话术是否贴切，取决于执行写作的助手是否遵循指南。
- 原文少于 300 字时，统计意义有限，需要更多人工归纳，并在指南中说明。

## 项目结构

```text
template-anydocx-pro/
├── README.md                       # 项目介绍与使用指南
├── SKILL.md                        # AI 助手执行说明
├── LICENSE                         # 许可证
├── references/
│   ├── style_guide_spec.md          # 风格指南撰写规范
│   └── troubleshooting.md          # 错误代码与常见问题
├── scripts/
│   ├── extract_format.py           # 解析 Word 排版
│   ├── edit_roles.py               # 整理段落角色
│   ├── analyze_style.py            # 分析写作风格
│   ├── build_template_skill.py     # 构建并安装模板 Skill
│   ├── style_lint.py               # 风格规则检查
│   ├── render_docx.py              # Word 渲染与校验
│   ├── docx_fmt_lib.py             # 格式处理公共库
│   └── style_common.py             # 风格处理公共逻辑
└── tests/
    └── run_tests.py                # 回归测试
```

## 测试与故障排查

在仓库根目录运行：

```bash
python3 tests/run_tests.py
```

测试覆盖基础排版，以及风格统计、编号连续性、占位拦截、隐私拦截、指南校验、保存原文的同意开关和端到端扩写等场景。修改脚本后，应全部通过再发布。

解析、构建或渲染出现问题时，请参考[故障排查指南](references/troubleshooting.md)。

## 许可证

请参阅 [LICENSE](LICENSE)。
