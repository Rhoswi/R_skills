# 通用 DOCX 生成、标记语法与后处理流程

## 1. 可移植工具链

本技能不绑定特定宿主平台，默认采用跨平台可移植依赖：

- **Python 3.10+** + **`python-docx >= 1.1.0`**（含 `lxml`）：用于生成全预设样式参考文档、单源控制标记编译、OOXML 后处理与结构审计。
- **Pandoc 3.x**（推荐）：用于把含 LaTeX 公式和扩展标记的 Markdown 一步转为原生 OMML DOCX。安装说明：https://pandoc.org/installing.html 。
- **渲染预览**：Word、WPS 或 LibreOffice（用于实际页面渲染验收，非脚本运行硬依赖）。

在技能根目录安装 Python 依赖：

```bash
python -m pip install -r requirements.txt
```

## 2. 单一源五种控制标记语法

为保证学生版与教师版题号、题干、数据和配图 100% 同步，所有资料默认先整理为**同一份 Markdown 源文件**，使用以下 5 类注释标记（标记须严格成对、不嵌套）：

| 控制标记 | 学生版渲染行为 | 教师版渲染行为 | 典型用途 |
|---|---|---|---|
| `<!-- TEACHER_START -->` ... `<!-- TEACHER_END -->` | 整块移除 | 移除标记保留内容 | 随题思路点拨、微点辨析、卷末答案与解析 |
| `<!-- STUDENT_START -->` ... `<!-- STUDENT_END -->` | 移除标记保留内容 | 整块移除 | 班级/姓名/考号栏、考生注意事项、学生错因自查表 |
| `<!-- CLOZE: 答案 -->` 或 `<!-- CLOZE(12): 答案 -->` | 固定长度下划线（默认 8 个 `_`，或括号指定 4–24 个 `_`） | 加粗带下划线答案（含 `$公式$` 时保留公式并加下划线） | 导学案“必备知识·自主梳理”挖空 |
| `<!-- ANSWER_SPACE: 50mm -->`（可选 `, style=blank\|box\|lines, teacher=omit\|keep`；也可用 `lines=5`） | 生成原生无边框/指定样式且防跨页（`cantSplit`）定高留白格 | 默认移除（除非写 `teacher=keep`） | 选择订正区、作图区、计算解答题无横线作答留白 |
| `<!-- PAGEBREAK -->` | 转为原生 OpenXML 分页符 | 转为原生 OpenXML 分页符 | 卷末参考答案、逐题解析独立另起页 |

示例：

```markdown
<!-- STUDENT_START -->
班级：____________　姓名：____________
<!-- STUDENT_END -->

牛顿第二定律的表达式为 <!-- CLOZE(10): $F_{\text{合}}=ma$ -->，其加速度方向总是与 <!-- CLOZE: 合外力方向 --> 相同。

1. （12分）质量为 $m$ 的物块从斜面滑下……
<!-- ANSWER_SPACE: 60mm -->

<!-- TEACHER_START -->
<!-- PAGEBREAK -->
# 参考答案与解析
...
<!-- TEACHER_END -->
```

## 3. 三种 DOCX 生成实现路径

### 路径 A：Pandoc + 脚本一键生成双版本（首选）

`scripts/build_docx.py` 自动按 `--preset` 生成对应版本页眉页脚的参考文档、展开五种控制标记、调用 Pandoc（启用 `+tex_math_dollars+raw_attribute+bracketed_spans`）转换 OMML，并自动执行 `scripts/postprocess_docx.py` 精修表格与保护公式行距：

```bash
# 1. 课堂导学案（默认 preset=handout，同时输出学生版与教师版）
python scripts/build_docx.py input/lesson.md --output-dir output

# 2. 课时分层练（worksheet 紧凑排版）
python scripts/build_docx.py input/homework.md --output-dir output --preset worksheet

# 3. A3 横向双栏月考卷（含学科页脚前缀）
python scripts/build_docx.py input/exam.md --output-dir output --preset exam_a3 --footer-prefix 物理试题

# 4. 仅生成单版，或仅展开双版 Markdown 进行校验（不调用 Pandoc）
python scripts/build_docx.py input/lesson.md --output-dir output --mode student
python scripts/build_docx.py input/lesson.md --output-dir output --dry-run-markdown
```

### 路径 B：无 Pandoc 环境的纯 Python / OOXML 路径

若宿主机未安装 Pandoc，**严禁将公式降级为截图**。按以下流程组装：

1. 先用 `scripts/create_reference_docx.py --preset <预设> --output template.docx` 生成带完整中文样式、预设页边距/栏数、`docDefaults` 和 `第 X 页（共 Y 页）` 页脚的参考底板；
2. 通过宿主 Word/Office 工具或 `python-docx` 向底板追加标题、题干、选项表格（无边框 `option-grid` / `side-by-side`）、嵌入式高清图、留白表格及原生 OMML 公式（如借助 `mathml2omml` / `latex2mathml` / 宿主原生公式接口）；
3. 完成后统一运行 `scripts/postprocess_docx.py` 精修表格、保护含公式段落不被切行距，并运行 `scripts/audit_docx.py` 初查。

### 路径 C：已有 DOCX 的重排与精修

编辑用户发来的已有 `.docx` 时，优先保留原文档合法的 OMML 公式、矢量图/高清图和对象关系；先将页面、样式、题号和行距统一至规范标准，再运行后处理脚本加固防跨页与表头重复。

## 4. 常用脚本速查

1. **生成样式参考模板**：
   ```bash
   python scripts/create_reference_docx.py --preset exam_a3 --header-text "高二物理期中测试" --footer-prefix "物理试题" --profile-label "学生版" --output assets/reference_exam_a3.docx
   ```
2. **DOCX 后处理精修**（防公式切行距、智能补数据/答案表边框与重复表头、保护无边框布局/留白表、加固图片与图题同页、学生版属性去敏）：
   ```bash
   python scripts/postprocess_docx.py output/lesson_学生版.docx --sanitize-student
   ```
3. **DOCX 结构审计与双版比对**：
   ```bash
   python scripts/audit_docx.py output/lesson_学生版.docx --profile student --no-answer-lines --require-formulas
   python scripts/audit_docx.py output/lesson_教师版.docx --profile teacher --require-formulas --compare-with output/lesson_学生版.docx
   ```

## 5. 跨平台路径与视觉验收

- 图片全部使用相对于 Markdown 源文件的相对路径（如 `figures/fig1.png`），不要写死个人绝对路径。
- 无论本地或云端生成完成，都必须把学生版与教师版放到可用渲染器（Word / WPS / LibreOffice）打开或导出渲染图片核查首页、含复杂公式页、含图页、留白页、跨页边界和答案末页；若当前环境无法渲染视觉图，在回复中如实声明“未完成视觉渲染检查，仅通过脚本结构审计”。
