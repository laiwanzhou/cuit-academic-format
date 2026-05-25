# cuit-academic-format

## cuit-thesis-docx-format

用于检查和修复成都信息工程大学本科论文 `.docx` 格式的工具。

本项目当前以 **确定性 Word/OOXML 格式修复** 为主，LLM 仅作为可选的格式审查辅助，生成 HTML 建议报告，不自动修改 Word 文档。

- Skill 文件：`cuit-thesis-docx-format/SKILL.md`
- 核心脚本：`cuit-thesis-docx-format/scripts/cuit_thesis_docx_format.py`
- 规则文件：`cuit-thesis-docx-format/references/rules.json`

---

## 适用范围

支持：

- `.docx` 本科论文格式检查
- `.docx` 确定性格式修复
- Word/OOXML 结构检查
- 可选 DashScope / 百炼 `qwen-long` 双文档审查

不支持：

- `.pdf`
- `.tex`
- `.typ`
- 通过 LLM 直接自动改写 Word 文档
- 由 LLM 独立判断 Word 渲染页码、页眉页脚、字体字号、三线表边框等高风险版式问题

---

## 核心工作流

工具运行后不会修改原始输入文件，而是生成新的输出文件。

普通模式主要生成：

```text
<output-dir>/
  <stem>_format_comments_*.docx
  <stem>_format_fixed_*.docx
  <stem>_format_report_*.html
  json/
    <stem>_format_report_*.json
```

启用 LLM 审查后额外生成：

```text
<output-dir>/
  <stem>_llm_review_*.html
  json/
    <stem>_llm_review_*.json
    <stem>_llm_raw_*.json
    <stem>_llm_messages_*.json
```

说明：

- `*_format_comments_*.docx`：带标注/批注的检查文档。
- `*_format_fixed_*.docx`：确定性规则修复后的 Word 文档。
- `*_format_report_*.html`：普通格式检查报告，不包含 LLM 审查内容。
- `*_llm_review_*.html`：LLM 审查建议报告，仅供人工参考。
- `json/` 目录：保存机器可读调试数据，不作为主要用户阅读入口。
- 不再生成 `*_llm_fixed_*.docx`。
- 不再生成 `*_llm_edit_plan_*.json`。
- LLM 不会自动执行修改。

---

## 快速运行

普通检查与修复：

```powershell
python cuit-thesis-docx-format/scripts/cuit_thesis_docx_format.py thesis.docx `
  --output-dir ./output `
  --renderer ooxml `
  --screenshots never
```

启用 LLM 审查：

```powershell
python cuit-thesis-docx-format/scripts/cuit_thesis_docx_format.py thesis.docx `
  --output-dir ./output `
  --renderer ooxml `
  --screenshots never `
  --llm-review `
  --llm-review-spec-file-id file-fe-xxx `
  --llm-doc-model qwen-long `
  --llm-review-timeout 600 `
  --llm-review-doc-target fixed
```

其中：

- `--llm-review-spec-file-id file-fe-xxx`：已上传到百炼的论文规范文件 file-id。
- `--llm-doc-model qwen-long`：用于 `fileid://` 文档理解的模型。
- `--llm-review-doc-target fixed`：让 LLM 审查确定性修复后的文档。
- `--llm-review-doc-target original`：让 LLM 审查原始输入文档。

不要把真实 file-id 写入代码、README、测试或提交记录。

---

## 批量运行

```powershell
python cuit-thesis-docx-format/scripts/run_batch_matrix.py "a.docx" "b.docx" `
  --output-dir "./output" `
  --renderer ooxml `
  --screenshots auto
```

---

## 环境检查

先执行：

```powershell
python cuit-thesis-docx-format/scripts/check_environment.py
```

能力级别：

- `full`：依赖完整，可使用 Office/WPS COM。
- `ooxml-only`：仅使用 OOXML 能力。
- `blocked`：依赖缺失，不能正常运行。

---

## 渲染与风险

可选参数：

```text
--renderer auto|office|wps|ooxml
--screenshots auto|require|never
--allow-ooxml-layout-fixes
```

说明：

- `ooxml` 模式主要检查和修复 `.docx` 内部结构。
- `office` / `wps` 模式可用于更接近真实显示效果的渲染检查。
- `--screenshots never` 不生成截图，也不会得到真实页面文本。
- 没有真实渲染页面文本时，工具不会推测页码。
- 页码、页眉页脚、分节符、目录域、图片位置等属于高风险版式内容，不应由 LLM 直接断言。

---

## 论文结构识别规则

论文按以下模块识别：

1. 封面
2. 封二/声明
3. 摘要与关键词
4. 目录
5. 符号说明，若存在
6. 正文
7. 参考文献
8. 附录，若存在
9. 致谢

规则按模块生效，后续模块不会复用前一模块规则。

---

## 页眉与页码规则

页眉要求：

- 从声明页开始到最后页添加页眉。
- 页眉内容为：`成都信息工程大学学士学位论文`。
- 居中。
- 中文字体：宋体。
- 英文/数字：Times New Roman。
- 字号：小五号，约 9pt。

页码要求：

- 前置部分通常使用小写罗马数字，如 `i, ii, iii...`。
- 正文起通常使用 `第 X 页 共 Y 页`。
- 页码实际显示依赖 Word/WPS 渲染、分节符、页眉页脚域等，工具不会在无渲染依据时编造页码。

---

## 确定性修复能力

当前主流程会尽量执行低风险、可确定的格式修复，包括但不限于：

- 页面设置检查。
- 页眉内容写入。
- 标题样式规范化。
- 正文段落基础格式修复。
- 图题、表题、参考文献等格式检查。
- 中文正文两端多余手动空格的清理，并在批注中只保留简要示例，避免批注噪音过大。
- 目录、页码、页眉页脚等高风险项的提示。
- 表格边框 OOXML 检查，用于识别“可能不是三线表”的表格。

注意：

- 三线表检测基于 `.docx` 中显式 OOXML 边框信息。
- 如果表格边框由 Word 表格样式控制，可能无法从直接 OOXML 中确认。
- 工具只提示“可能不是三线表”或“需人工复核”，不会自动重绘表格边框。

---

## LLM 审查模式

LLM 审查是可选辅助功能，不参与 Word 自动修改。

当前设计原则：

1. LLM 只生成 HTML 建议报告。
2. LLM 不生成 `llm_fixed.docx`。
3. LLM 不自动执行 `safe_edit_plan`。
4. LLM 输出必须经过本地证据校验。
5. 没有论文原文证据的判断不会作为明确问题展示。
6. 版式类问题，如页眉页脚、页码域、目录域、三线表、字体字号、图片位置，归入人工复核。
7. 被过滤的低可信判断默认折叠，仅作为调试信息。

---

## LLM 报告结构

启用 `--llm-review` 后，会生成：

```text
<stem>_llm_review_*.html
```

HTML 报告主要包含：

1. 审查结论
2. 文档读取信息
3. 文本证据明确问题
4. 文本证据明确问题详情
5. 需要人工版式复核
6. 已过滤的低可信判断，默认折叠
7. 调试信息，默认折叠
8. 完整 JSON，默认折叠

### 文本证据明确问题

这部分只展示满足以下条件的问题：

- LLM 给出了论文原文证据。
- 本地 `.docx` 文本中能匹配该证据。
- 该问题属于文本型格式问题，而不是 Word 渲染版式问题。

例如：

- 标题编号空格异常。
- 图题/表题文本格式异常。
- 关键词文本格式异常。
- 明显异常空格。
- 参考文献文本编号或著录格式异常。

### 需要人工版式复核

这部分展示无法仅靠文本确认的问题，例如：

- 页眉页脚。
- 页码格式。
- 目录是否为 Word 自动目录。
- 图表是否随文出现。
- 表格是否为三线表。
- 字体字号。
- 图片位置。
- 分节符。

### 已过滤的低可信判断

这部分默认折叠。

这里存放：

- 缺少证据的问题。
- 本地文本未匹配的问题。
- 疑似模型误读或幻觉。
- 超出格式审查范围的判断。
- 需要外部数据库才能确认的判断。

这些内容不作为用户主要修改依据。

---

## DashScope / 百炼配置

`.env` 不要提交。

可以复制 `.env.example` 为 `.env`：

```powershell
Copy-Item .env.example .env
```

推荐配置：

```env
DASHSCOPE_API_KEY=your_api_key_here
DASHSCOPE_BASE_URL=https://dashscope.aliyuncs.com/compatible-mode/v1

# 用于 fileid:// 文档理解
DASHSCOPE_DOC_MODEL=qwen-long

# 普通文本 fallback/review 模型，可选
DASHSCOPE_REVIEW_MODEL=qwen3.6-plus
```

说明：

- `qwen-long` 用于 file-id 双文档理解。
- 不要让普通 `DASHSCOPE_MODEL` 覆盖文档理解模型。
- `.env`、真实 API Key、真实 file-id 都不能提交。

---

## DashScope 文件管理工具

列出已上传文件：

```powershell
python cuit-thesis-docx-format/scripts/dashscope_list_files.py --limit 20
```

删除已上传文件：

```powershell
python cuit-thesis-docx-format/scripts/dashscope_delete_files.py file-fe-xxx file-fe-yyy --yes
```

总结已上传文件：

```powershell
python cuit-thesis-docx-format/examples/dashscope/summarize_uploaded_file.py `
  --file-id file-fe-xxx
```

用规范文件审查一个论文文档：

```powershell
python cuit-thesis-docx-format/examples/dashscope/revise_docx_with_uploaded_spec.py `
  --spec-file-id file-fe-xxx `
  --target-docx thesis.docx `
  --output result.md
```

---

## LLM 主流程示例

使用已上传的规范文件 file-id：

```powershell
python cuit-thesis-docx-format/scripts/cuit_thesis_docx_format.py thesis.docx `
  --output-dir ./output `
  --renderer ooxml `
  --screenshots never `
  --llm-review `
  --llm-review-spec-file-id file-fe-xxx `
  --llm-doc-model qwen-long `
  --llm-review-timeout 600 `
  --llm-review-doc-target fixed
```

使用本地规范文件上传后审查，若当前脚本支持：

```powershell
python cuit-thesis-docx-format/scripts/cuit_thesis_docx_format.py thesis.docx `
  --output-dir ./output `
  --renderer ooxml `
  --screenshots never `
  --llm-review `
  --llm-review-spec-docx ./成都信息工程大学学士学位论文规范.docx `
  --llm-doc-model qwen-long `
  --llm-review-timeout 600 `
  --llm-review-doc-target fixed
```

---

## 输出目录示例

```text
output/
  thesis_format_comments_20260516_132341.docx
  thesis_format_fixed_20260516_132341.docx
  thesis_format_report_20260516_132341.html
  thesis_llm_review_20260516_132341.html
  json/
    thesis_format_report_20260516_132341.json
    thesis_llm_review_20260516_132341.json
    thesis_llm_raw_20260516_132341.json
    thesis_llm_messages_20260516_132341.json
```

---

## 安全与提交约束

不要提交：

- `.env`
- API Key
- 真实 file-id
- 真实论文 `.docx`
- 规范文件 `.docx`
- `res1/`、`res2/`、`res3/` 等临时输出目录
- `output/`、`outputs/`、`format_results/` 等运行结果目录

建议 `.gitignore` 包含：

```gitignore
.env
res[0-9]*/
resx/
output/
outputs/
format_results/
*.tmp
*_llm_fixed_*.docx
*_llm_edit_plan_*.json
```

---

## 测试

运行语法检查：

```powershell
python -m py_compile cuit-thesis-docx-format/scripts/cuit_thesis_docx_format.py
```

运行测试：

```powershell
cd cuit-thesis-docx-format
python -m pytest tests -q
cd ..
```

提交前请确认：

```powershell
git status --short
```

确保没有提交：

- `.env`
- `.docx`
- `res*` 输出目录
- 真实 API Key
- 真实 file-id

---

## 当前版本关键特性

- 确定性生成 comments / fixed / 普通 HTML 报告。
- 所有 JSON 输出进入 `output-dir/json/`。
- LLM 仅生成 HTML 审查建议，不自动改 Word。
- LLM HTML 报告使用中文分区、多表格和问题详情卡片。
- LLM 文本问题必须经过本地证据校验。
- 低可信 LLM 判断默认折叠，不作为主要问题展示。
- 表格三线表检测使用确定性 OOXML 边框检查。
- 页码未知时不在用户主报告中展示页码列。
- file-id 在调试 messages JSON 中脱敏保存。
- 不再生成 `llm_fixed` 和 `llm_edit_plan`。

---

## 参考

详细行为、限制与完整工作流请查看：

- `cuit-thesis-docx-format/SKILL.md`
- `cuit-thesis-docx-format/tests/pressure-scenarios.md`
