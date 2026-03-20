# format-thesis

中国高校毕业论文 Word (.docx) 一键排版工具。

自动完成论文格式化工作，包括页面设置、标题样式、正文排版、图表处理、目录生成、参考文献插入等，符合国内高校常见的毕业论文格式规范。

## 功能模块

| 模块 | 命令 | 说明 |
|------|------|------|
| 正文格式化 | `--only format` | 页面设置、字体字号、行距缩进、图表标题、三线表 |
| 生成目录 | `--only toc` | 自动收集三级标题，生成带点线前导符的目录页 |
| 参考文献 | `--only references` | 插入 GB/T 7714-2015 格式参考文献及交叉引用 |
| 修复目录缩进 | `--only fix-toc` | 修复 Word 目录样式的悬挂缩进问题 |

## 安装

```bash
pip install python-docx lxml
```

或者克隆后安装：

```bash
git clone https://github.com/yourname/format-thesis.git
cd format-thesis
pip install -e .
```

## 快速开始

```bash
# 运行全部模块（不含参考文献）
python thesis_formatter.py --input 论文.docx

# 仅排版正文
python thesis_formatter.py --input 论文.docx --only format

# 带参考文献
python thesis_formatter.py --input 论文.docx --references refs.json

# 使用自定义配置
python thesis_formatter.py --input 论文.docx --config config.json

# 指定输出文件（默认覆盖原文件）
python thesis_formatter.py --input 论文.docx --output 论文_formatted.docx

# 不创建备份
python thesis_formatter.py --input 论文.docx --no-backup
```

## 配置文件

通过 JSON 配置文件自定义排版参数，覆盖默认值即可，无需写全。

示例：只修改页边距和正文字体：

```json
{
  "page": {
    "left_margin_cm": 2.5,
    "right_margin_cm": 2.5
  },
  "body_style": {
    "cn_font": "仿宋"
  }
}
```

完整配置示例见 [examples/config.json](examples/config.json)。

## 参考文献文件格式

```json
{
  "references": [
    "[1]  张三, 李四. 论文标题[J]. 期刊名, 2023, 46(1): 100-115.",
    "[2]  SMITH J. Paper title[J]. Journal Name, 2022, 73: 1-50."
  ],
  "citations": [
    {
      "paragraph": 10,
      "reference": 1,
      "reason": "引用说明（可选，仅供备注）"
    }
  ]
}
```

- `references`: GB/T 7714-2015 格式的参考文献列表，编号从 `[1]` 开始
- `citations`: 交叉引用位置，`paragraph` 为段落索引（从 0 开始），`reference` 为文献编号
- `reason` 字段可选，仅作为备注不影响排版

示例见 [examples/references.json](examples/references.json)。

## 默认排版规范

| 元素 | 格式 |
|------|------|
| 页面 | A4，上下 2.54cm，左右 3.17cm |
| 一级标题 | 三号黑体加粗，居中，段前 24pt 段后 18pt，前分页 |
| 二级标题 | 小四号黑体加粗，左对齐 |
| 三级标题 | 小四号黑体不加粗，左对齐 |
| 正文 | 小四号宋体，两端对齐，首行缩进 2 字符，1.5 倍行距 |
| 图标题 | 五号宋体，居中 |
| 表标题 | 五号黑体加粗，居中 |
| 表格 | 三线表样式，表头黑体加粗 |
| 参考文献 | GB/T 7714-2015 格式，悬挂缩进 |
| 摘要标题 | 三号黑体加粗，居中 |

所有参数均可通过配置文件覆盖。

## 作为 Claude Code Skill 使用

将 `claude-skill/format-thesis.md` 复制到 `~/.claude/commands/` 目录：

```bash
cp claude-skill/format-thesis.md ~/.claude/commands/
```

然后在 Claude Code 中使用：

```
/format-thesis 论文.docx
```

## 注意事项

- 运行前会自动创建 `_backup.docx` 备份文件（可用 `--no-backup` 关闭）
- 目录页码为估算值，请在 Word 中打开后右键更新目录
- 段落类型通过正则匹配识别，要求标题格式为 `1 绪论`、`1.1 背景`、`1.1.1 详情`
- 图标题格式为 `图 X-Y 标题名`，表标题格式为 `表 X-Y 标题名`

## License

MIT
