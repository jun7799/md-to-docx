/**
 * Markdown 转 Word 文档转换器
 * 用法: node md-to-docx.js <input.md> [output.docx]
 */
const fs = require('fs');
const path = require('path');
const { marked } = require('marked');
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
        HeadingLevel, AlignmentType, BorderStyle, WidthType, ShadingType,
        LevelFormat } = require('docx');

// 获取命令行参数
const args = process.argv.slice(2);
if (args.length === 0) {
  console.error('[ERROR] 请提供 Markdown 文件路径');
  console.error('用法: node md-to-docx.js <input.md> [output.docx]');
  process.exit(1);
}

const inputPath = args[0];
const outputPath = args[1] || inputPath.replace(/\.md$/i, '.docx');

// 检查输入文件是否存在
if (!fs.existsSync(inputPath)) {
  console.error(`[ERROR] 文件不存在: ${inputPath}`);
  process.exit(1);
}

// 读取 Markdown 文件
const mdContent = fs.readFileSync(inputPath, 'utf-8');
console.log(`[INFO] 正在转换: ${inputPath}`);

let listCounter = 0;

// 解析 Markdown 为 docx 元素
function parseMarkdown(md) {
  const tokens = marked.lexer(md);
  const elements = [];

  for (const token of tokens) {
    switch (token.type) {
      case 'heading':
        elements.push(createHeading(token.text, token.depth));
        break;
      case 'paragraph':
        if (token.text.trim()) {
          elements.push(createParagraph(token.text));
        }
        break;
      case 'list':
        elements.push(...createListItems(token.items, token.ordered));
        break;
      case 'code':
        elements.push(...createCodeBlock(token.text, token.lang || ''));
        break;
      case 'table':
        elements.push(createTable(token));
        break;
      case 'hr':
        elements.push(createHorizontalRule());
        break;
      case 'blockquote':
        elements.push(createBlockquote(token.text));
        break;
      case 'space':
        elements.push(new Paragraph({ children: [] }));
        break;
    }
  }

  return elements;
}

function createHeading(text, level) {
  const headingLevels = {
    1: HeadingLevel.HEADING_1,
    2: HeadingLevel.HEADING_2,
    3: HeadingLevel.HEADING_3,
    4: HeadingLevel.HEADING_4
  };

  return new Paragraph({
    heading: headingLevels[level] || HeadingLevel.HEADING_1,
    spacing: { before: 300, after: 200 },
    children: [new TextRun({ text, bold: true })]
  });
}

function createParagraph(text) {
  return new Paragraph({
    spacing: { before: 100, after: 100 },
    children: parseInlineFormatting(text)
  });
}

function parseInlineFormatting(text) {
  const runs = [];
  const parts = text.split(/(\*\*.*?\*\*|\*.*?\*|`.*?`)/g);

  for (const part of parts) {
    if (!part) continue;
    if (part.startsWith('**') && part.endsWith('**')) {
      runs.push(new TextRun({ text: part.slice(2, -2), bold: true }));
    } else if (part.startsWith('*') && part.endsWith('*') && !part.startsWith('**')) {
      runs.push(new TextRun({ text: part.slice(1, -1), italics: true }));
    } else if (part.startsWith('`') && part.endsWith('`')) {
      runs.push(new TextRun({
        text: part.slice(1, -1),
        font: 'Consolas',
        shading: { fill: 'F0F0F0' }
      }));
    } else {
      runs.push(new TextRun({ text: part }));
    }
  }

  return runs.length > 0 ? runs : [new TextRun({ text })];
}

function createListItems(items, ordered) {
  const listRef = ordered ? `numbered-${listCounter++}` : `bullet-${listCounter++}`;
  const paragraphs = [];

  for (const item of items) {
    const text = item.text || (item.tokens && item.tokens[0] && item.tokens[0].text) || '';
    paragraphs.push(new Paragraph({
      numbering: { reference: listRef, level: 0 },
      spacing: { before: 50, after: 50 },
      children: parseInlineFormatting(text)
    }));

    if (item.tokens) {
      for (const subToken of item.tokens) {
        if (subToken.type === 'list') {
          paragraphs.push(...createListItems(subToken.items, subToken.ordered));
        }
      }
    }
  }

  return paragraphs;
}

function createCodeBlock(code, lang) {
  const lines = code.split('\n');
  const paragraphs = [];

  if (lang) {
    paragraphs.push(new Paragraph({
      spacing: { before: 200, after: 0 },
      shading: { fill: 'E8E8E8' },
      children: [new TextRun({ text: lang, font: 'Consolas', size: 20, color: '666666' })]
    }));
  }

  for (const line of lines) {
    paragraphs.push(new Paragraph({
      spacing: { before: 0, after: 0 },
      shading: { fill: 'F5F5F5' },
      indent: { left: 360 },
      children: [new TextRun({ text: line || ' ', font: 'Consolas', size: 20 })]
    }));
  }

  paragraphs.push(new Paragraph({ children: [] }));
  return paragraphs;
}

function createTable(token) {
  const border = { style: BorderStyle.SINGLE, size: 1, color: 'CCCCCC' };
  const cellBorders = { top: border, bottom: border, left: border, right: border };
  const columnCount = token.header.length;
  const colWidth = Math.floor(9360 / columnCount);

  const rows = [
    new TableRow({
      children: token.header.map(cell =>
        new TableCell({
          borders: cellBorders,
          width: { size: colWidth, type: WidthType.DXA },
          shading: { fill: 'E0E0E0', type: ShadingType.CLEAR },
          children: [new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [new TextRun({ text: cell.text, bold: true })]
          })]
        })
      ),
      tableHeader: true
    })
  ];

  for (const row of token.rows) {
    rows.push(new TableRow({
      children: row.map(cell =>
        new TableCell({
          borders: cellBorders,
          width: { size: colWidth, type: WidthType.DXA },
          children: [new Paragraph({ children: parseInlineFormatting(cell.text) })]
        })
      )
    }));
  }

  return new Table({ columnWidths: Array(columnCount).fill(colWidth), rows });
}

function createHorizontalRule() {
  return new Paragraph({
    spacing: { before: 200, after: 200 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: 'CCCCCC' } },
    children: []
  });
}

function createBlockquote(text) {
  return new Paragraph({
    spacing: { before: 100, after: 100 },
    indent: { left: 720 },
    border: { left: { style: BorderStyle.SINGLE, size: 12, color: 'CCCCCC' } },
    children: [new TextRun({ text, italics: true, color: '555555' })]
  });
}

// 创建文档
const doc = new Document({
  styles: {
    default: { document: { run: { font: 'Microsoft YaHei', size: 24 } } },
    paragraphStyles: [
      { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal',
        run: { size: 48, bold: true, color: '1a1a1a' },
        paragraph: { spacing: { before: 400, after: 200 } } },
      { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal',
        run: { size: 36, bold: true, color: '333333' },
        paragraph: { spacing: { before: 300, after: 150 } } },
      { id: 'Heading3', name: 'Heading 3', basedOn: 'Normal', next: 'Normal',
        run: { size: 28, bold: true, color: '444444' },
        paragraph: { spacing: { before: 200, after: 100 } } },
      { id: 'Heading4', name: 'Heading 4', basedOn: 'Normal', next: 'Normal',
        run: { size: 24, bold: true, color: '555555' },
        paragraph: { spacing: { before: 150, after: 80 } } }
    ]
  },
  numbering: {
    config: [
      ...Array.from({ length: 100 }, (_, i) => ({
        reference: `bullet-${i}`,
        levels: [{ level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } } }]
      })),
      ...Array.from({ length: 100 }, (_, i) => ({
        reference: `numbered-${i}`,
        levels: [{ level: 0, format: LevelFormat.DECIMAL, text: '%1.', alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } } }]
      }))
    ]
  },
  sections: [{
    properties: { page: { margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
    children: parseMarkdown(mdContent)
  }]
});

// 生成 docx 文件
Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync(outputPath, buffer);
  console.log(`[OK] 文档已生成: ${outputPath}`);
  console.log(`[INFO] 文件大小: ${(buffer.length / 1024).toFixed(1)} KB`);
}).catch(err => {
  console.error('[ERROR] 生成失败:', err);
  process.exit(1);
});
