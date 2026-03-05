# Markdown 转 Word 文档 (md-to-docx)

## 功能描述

将 Markdown 文件转换为格式化的 Word (.docx) 文档，支持：

- 多级标题（H1-H4）
- 有序和无序列表
- 代码块（带语法高亮标识）
- 表格
- 引用块
- 内联格式（粗体、斜体、行内代码）
- 分割线

## 使用方法

### 方法一：直接调用

```
用户：把 XXX.md 转换成 docx
用户：把这个 Markdown 文件转成 Word 文档
```

### 方法二：指定文件路径

```
用户：将 D:/文档/README.md 转换为 docx 格式
```

## 执行步骤

1. **确认文件路径**：获取用户要转换的 Markdown 文件路径
2. **检查依赖**：确保 `marked` 和 `docx` npm 包已安装
3. **执行转换**：运行转换脚本
4. **输出结果**：在同目录下生成同名的 .docx 文件

## 脚本位置

```
~/.claude/skills/md-to-docx/scripts/md-to-docx.js
```

## 依赖要求

需要在文件所在目录安装以下 npm 包：

```bash
npm install marked docx --save-dev
```

## 输出格式

- 字体：Microsoft YaHei（正文）
- 代码字体：Consolas
- 页边距：1 英寸
- 标题样式：自动分级，带间距
- 列表样式：正确的缩进和项目符号

## 示例

```bash
# 转换单个文件
node ~/.claude/skills/md-to-docx/scripts/md-to-docx.js "D:/文档/README.md"

# 输出文件
D:/文档/README.docx
```

## 注意事项

1. 源文件必须是 UTF-8 编码
2. 复杂的 Markdown 语法（如嵌套表格、脚注）可能不完全支持
3. 图片链接会保留但不会嵌入文档
4. 生成后建议在 Word 中检查格式
