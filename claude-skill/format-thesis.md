# 毕业论文一键排版

对指定的毕业论文 .docx 文件进行一键排版，包括正文格式化、目录生成、参考文献添加、目录缩进修复。

## 使用方式

用户提供论文 docx 文件路径，执行排版脚本进行处理。

## 执行步骤

1. **确认输入文件**：用户需要提供 .docx 文件路径。如果用户没有提供，请询问。使用变量 `$ARGUMENTS` 获取用户传入的参数（即文件路径）。

2. **定位脚本**：找到 `thesis_formatter.py` 的位置。优先查找：
   - 当前目录下的 `thesis_formatter.py`
   - 通过 `which format-thesis` 查找已安装的命令
   - 用户 home 目录下常见位置

3. **检查依赖**：确认 python-docx 和 lxml 已安装：
   ```
   pip install python-docx lxml 2>/dev/null || pip3 install python-docx lxml 2>/dev/null
   ```

4. **执行排版脚本**：
   ```
   python3 thesis_formatter.py --input "$ARGUMENTS"
   ```
   如果用户只想运行某个模块，可以加 `--only` 参数：
   - `--only format` — 仅排版正文
   - `--only toc` — 仅生成目录
   - `--only references` — 仅添加参考文献（需配合 `--references refs.json`）
   - `--only fix-toc` — 仅修复目录缩进

   如果用户提供了配置文件，加 `--config config.json`。
   如果用户提供了参考文献文件，加 `--references refs.json`。

5. **报告结果**：告知用户排版完成，输出文件路径，以及注意事项（目录页码为估算值，需在 Word 中手动核对）。

## 排版规范

脚本按以下学校规范排版（可通过 --config 自定义）：
- **页面**：A4，上下 2.54cm，左右 3.17cm
- **一级标题**：三号黑体加粗，居中，段前 24pt 段后 18pt，前分页
- **二级标题**：小四号黑体加粗，左对齐
- **三级标题**：小四号黑体不加粗，左对齐
- **正文**：小四号宋体，两端对齐，首行缩进 2 字符，1.5 倍行距
- **图标题**：五号宋体，居中
- **表标题**：五号黑体加粗，居中
- **表格**：三线表样式，表头黑体加粗
- **参考文献**：GB/T 7714-2015 格式，悬挂缩进
- **摘要/关键词**：三号黑体标题，小四号宋体正文
