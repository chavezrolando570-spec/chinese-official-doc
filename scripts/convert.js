/**
 * 中国党政机关公文转换器
 * 根据 GB/T 9704-2012 标准生成公文格式文档
 */

const { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, BorderStyle, Table, TableRow, TableCell, WidthType, ShadingType, VerticalAlign } = require('docx');
const fs = require('fs');
const path = require('path');

// ==================== 配置常量 ====================

// GB/T 9704-2012 页面设置 (单位: DXA, 1英寸 = 1440 DXA)
const PAGE_CONFIG = {
  // A4纸张: 210mm × 297mm
  // 页边距: 上37mm, 下35mm, 左28mm, 右26mm
  margin: {
    top: 37 * 56.7,   // 37mm → DXA
    bottom: 35 * 56.7, // 35mm → DXA
    left: 28 * 56.7,  // 28mm → DXA
    right: 26 * 56.7  // 26mm → DXA
  }
};

// 字体字号配置
const FONT_CONFIG = {
  // 发文机关标志 - 红色小标宋体
  orgTitle: { font: 'SimSun', size: 72, color: 'FF0000', bold: true },
  // 标题 - 2号小标宋体
  title: { font: 'SimSun', size: 44, bold: true },
  // 副标题 - 3号小标宋体
  subtitle: { font: 'SimSun', size: 36, bold: true },
  // 正文 - 3号仿宋体
  body: { font: 'SimKai', size: 32 },
  // 主送/抄送 - 仿宋体
  recipient: { font: 'SimKai', size: 32 },
  // 发文字号 - 3号仿宋体
  docNumber: { font: 'SimKai', size: 32 },
  // 签发人 - 3号仿宋体
  signer: { font: 'SimKai', size: 32 },
  // 附件 - 3号黑体
  attachment: { font: 'SimHei', size: 32 },
  // 页码 - 4号半角阿拉伯数字
  pageNumber: { font: 'Times New Roman', size: 28 },
  // 抄送/印发 - 4号仿宋体
  cc: { font: 'SimKai', size: 28 }
};

// 行距配置 (单位: 磅)
const LINE_SPACING = {
  // 3号仿宋体行距一般为 28 磅
  body: 28 * 20,  // 28磅 → DXA (约)
  title: 44 * 20
};

// ==================== 公文类型配置 ====================

const DOC_TYPE_CONFIG = {
  notice: {
    name: '通知',
    hasOrg: true,
    hasAttachment: true
  },
  report: {
    name: '报告',
    hasOrg: true,
    hasAttachment: false
  },
  letter: {
    name: '函',
    hasOrg: true,
    hasAttachment: false
  },
  decision: {
    name: '决定',
    hasOrg: true,
    hasAttachment: false
  },
  reply: {
    name: '批复',
    hasOrg: true,
    hasAttachment: false
  },
  announcement: {
    name: '公告',
    hasOrg: true,
    hasAttachment: false
  },
  opinion: {
    name: '意见',
    hasOrg: true,
    hasAttachment: true
  },
  minutes: {
    name: '纪要',
    hasOrg: true,
    hasAttachment: false
  }
};

// ==================== 主转换器类 ====================

class OfficialDocConverter {
  constructor(options = {}) {
    this.options = {
      type: options.type || 'notice',
      title: options.title || '',
      mainOrg: options.mainOrg || '',
      ccOrg: options.ccOrg || '',
      org: options.org || '',
      docNumber: options.docNumber || '',
      signer: options.signer || '',
      date: options.date || this.formatDate(new Date()),
      secret: options.secret || '',
      urgency: options.urgency || '',
      copyCount: options.copyCount || '',
      template: options.template || 'default',
      ...options
    };

    this.typeConfig = DOC_TYPE_CONFIG[this.options.type] || DOC_TYPE_CONFIG.notice;
  }

  /**
   * 格式化日期为中文格式
   */
  formatDate(date) {
    const year = date.getFullYear();
    const month = date.getMonth() + 1;
    const day = date.getDate();
    return `${year}年${month}月${day}日`;
  }

  /**
   * 从 Markdown 内容创建公文
   */
  async fromMarkdown(markdownContent, outputPath) {
    // 解析 Markdown 内容
    const parsed = this.parseMarkdown(markdownContent);
    
    // 生成 Word 文档
    const doc = this.generateDocument(parsed);
    
    // 保存文件
    await this.saveDocument(doc, outputPath);
    
    return outputPath;
  }

  /**
   * 从 Word 文档创建公文
   */
  async fromWord(wordPath, outputPath) {
    // TODO: 实现 Word 到 Word 的格式转换
    // 需要使用 pandoc 转换为中间格式
    throw new Error('Word to Word conversion not yet implemented');
  }

  /**
   * 解析 Markdown 内容，提取公文要素
   */
  parseMarkdown(markdown) {
    const lines = markdown.split('\n');
    const result = {
      title: '',
      mainOrg: '',
      body: [],
      org: '',
      date: '',
      attachment: ''
    };

    let inBody = false;
    let bodyLines = [];

    for (let i = 0; i < lines.length; i++) {
      const line = lines[i].trim();
      
      // 跳过空行
      if (!line) {
        if (inBody) bodyLines.push(line);
        continue;
      }

      // 标题行 (# 开头)
      if (line.startsWith('# ')) {
        result.title = line.substring(2).trim();
        continue;
      }

      // 主送机关识别 (检测 "xx部"、"xx单位" 等模式，或末尾带冒号)
      if (!result.mainOrg && (line.includes('：') || /^[上下左右内外]+[\s]*[部局厅司处室]/.test(line))) {
        result.mainOrg = line.replace(/[：:]$/, '');
        continue;
      }

      // 落款识别
      if (!result.org && /^[一-龥]{2,10}$/.test(line) && lines[i + 1] && /\d{4}年\d{1,2}月\d{1,2}日/.test(lines[i + 1])) {
        result.org = line;
        continue;
      }

      // 日期识别
      if (!result.date && /\d{4}年\d{1,2}月\d{1,2}日/.test(line)) {
        result.date = line.match(/\d{4}年\d{1,2}月\d{1,2}日/)[0];
        // 如果日期在落款前面，交换
        if (!result.org && result.date) {
          result.org = '';
        }
        continue;
      }

      // 正文内容
      inBody = true;
      bodyLines.push(line);
    }

    result.body = bodyLines;
    
    // 使用选项中的默认值
    if (!result.title && this.options.title) result.title = this.options.title;
    if (!result.mainOrg && this.options.mainOrg) result.mainOrg = this.options.mainOrg;
    if (!result.org && this.options.org) result.org = this.options.org;
    if (!result.date && this.options.date) result.date = this.options.date;

    return result;
  }

  /**
   * 生成 Word 文档
   */
  generateDocument(parsed) {
    const children = [];

    // 1. 发文机关标志 (红色小标宋体)
    if (this.options.org) {
      children.push(
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 0, after: 0 },
          children: [
            new TextRun({
              text: this.options.org,
              font: 'SimSun',
              size: FONT_CONFIG.orgTitle.size,
              color: 'FF0000',
              bold: true
            })
          ]
        })
      );
    }

    // 2. 发文字号 + 签发人 (如果需要)
    const headerLine = [];
    if (this.options.docNumber) {
      headerLine.push(
        new TextRun({
          text: this.options.docNumber,
          font: FONT_CONFIG.docNumber.font,
          size: FONT_CONFIG.docNumber.size
        })
      );
    }
    
    if (this.options.signer) {
      while (headerLine.length < 2) {
        headerLine.push(new TextRun({ text: '  ', font: 'SimKai', size: 32 }));
      }
      headerLine.push(
        new TextRun({
          text: '签发人：' + this.options.signer,
          font: FONT_CONFIG.signer.font,
          size: FONT_CONFIG.signer.size
        })
      );
    }

    if (headerLine.length > 0) {
      children.push(
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 200, after: 200 },
          children: headerLine
        })
      );
    }

    // 3. 密级和保密期限
    if (this.options.secret) {
      children.push(
        new Paragraph({
          alignment: AlignmentType.LEFT,
          spacing: { before: 100, after: 100 },
          children: [
            new TextRun({
              text: '密级：' + this.options.secret,
              font: 'SimHei',
              size: 32,
              color: 'FF0000'
            })
          ]
        })
      );
    }

    // 4. 紧急程度
    if (this.options.urgency) {
      children.push(
        new Paragraph({
          alignment: AlignmentType.LEFT,
          spacing: { before: 100, after: 100 },
          children: [
            new TextRun({
              text: '紧急程度：' + this.options.urgency,
              font: 'SimHei',
              size: 32,
              color: 'FF0000'
            })
          ]
        })
      );
    }

    // 5. 公文标题
    const title = parsed.title || this.options.title || '公文标题';
    children.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 480, after: 320 }, // 约 3-4 行间距
        children: [
          new TextRun({
            text: title,
            font: FONT_CONFIG.title.font,
            size: FONT_CONFIG.title.size,
            bold: true
          })
        ]
      })
    );

    // 6. 主送机关
    if (parsed.mainOrg || this.options.mainOrg) {
      children.push(
        new Paragraph({
          alignment: AlignmentType.LEFT,
          spacing: { before: 240, after: 240 },
          indent: { left: 2240 }, // 2个字符缩进 (28mm -> 约 2240 DXA)
          children: [
            new TextRun({
              text: '主送：' + (parsed.mainOrg || this.options.mainOrg),
              font: FONT_CONFIG.recipient.font,
              size: FONT_CONFIG.recipient.size
            })
          ]
        })
      );
    }

    // 7. 正文
    const bodyLines = parsed.body && parsed.body.length > 0 ? parsed.body : ['正文内容'];
    
    for (const line of bodyLines) {
      if (!line.trim()) {
        // 空行保持段落间距
        children.push(
          new Paragraph({
            spacing: { before: 0, after: 0 },
            children: [new TextRun({ text: ' ', font: FONT_CONFIG.body.font, size: FONT_CONFIG.body.size })]
          })
        );
      } else {
        children.push(
          new Paragraph({
            alignment: AlignmentType.LEFT,
            spacing: { before: 0, after: 0, line: LINE_SPACING.body },
            children: [
              new TextRun({
                text: line,
                font: FONT_CONFIG.body.font,
                size: FONT_CONFIG.body.size
              })
            ]
          })
        );
      }
    }

    // 8. 附件说明
    if (parsed.attachment || this.options.attachment) {
      children.push(
        new Paragraph({
          alignment: AlignmentType.LEFT,
          spacing: { before: 240, after: 240 },
          children: [
            new TextRun({
              text: '附件：' + (parsed.attachment || this.options.attachment),
              font: FONT_CONFIG.attachment.font,
              size: FONT_CONFIG.attachment.size
            })
          ]
        })
      );
    }

    // 9. 发文机关署名和成文日期
    const footerLines = [];
    
    if (parsed.org || this.options.org) {
      footerLines.push(
        new TextRun({
          text: (parsed.org || this.options.org) + '  ',
          font: FONT_CONFIG.body.font,
          size: FONT_CONFIG.body.size
        })
      );
    }
    
    footerLines.push(
      new TextRun({
        text: parsed.date || this.options.date,
        font: FONT_CONFIG.body.font,
        size: FONT_CONFIG.body.size
      })
    );

    children.push(
      new Paragraph({
        alignment: AlignmentType.RIGHT,
        spacing: { before: 480, after: 240 },
        children: footerLines
      })
    );

    // 10. 附注
    if (this.options.remark) {
      children.push(
        new Paragraph({
          alignment: AlignmentType.LEFT,
          spacing: { before: 240, after: 240 },
          children: [
            new TextRun({
              text: '（' + this.options.remark + '）',
              font: FONT_CONFIG.cc.font,
              size: FONT_CONFIG.cc.size
            })
          ]
        })
      );
    }

    // 11. 抄送机关
    if (parsed.ccOrg || this.options.ccOrg) {
      children.push(
        new Paragraph({
          alignment: AlignmentType.LEFT,
          spacing: { before: 240, after: 240 },
          children: [
            new TextRun({
              text: '抄送：' + (parsed.ccOrg || this.options.ccOrg),
              font: FONT_CONFIG.cc.font,
              size: FONT_CONFIG.cc.size
            })
          ]
        })
      );
    }

    // 12. 印发机关和日期
    const printInfo = this.options.printInfo || 'xxx办公室   ' + this.formatDate(new Date());
    children.push(
      new Paragraph({
        alignment: AlignmentType.LEFT,
        spacing: { before: 120, after: 0 },
        children: [
          new TextRun({
            text: printInfo,
            font: FONT_CONFIG.cc.font,
            size: FONT_CONFIG.cc.size
          })
        ]
      })
    );

    // 创建文档
    return new Document({
      sections: [{
        properties: {
          page: {
            margin: PAGE_CONFIG.margin
          }
        },
        children: children
      }]
    });
  }

  /**
   * 保存文档
   */
  async saveDocument(doc, outputPath) {
    const buffer = await Packer.toBuffer(doc);
    fs.writeFileSync(outputPath, buffer);
    return outputPath;
  }
}

// ==================== 命令行接口 ====================

async function main() {
  const args = process.argv.slice(2);
  
  if (args.length < 2) {
    console.log(`
用法: node convert.js <输入文件> <输出文件> [选项]

选项:
  --type <类型>        公文类型: notice, report, letter, decision, reply, announcement
  --title <标题>       公文标题
  --org <机关>         发文机关
  --main-org <机关>    主送机关
  --doc-number <编号>  发文字号
  --signer <姓名>      签发人
  --date <日期>        成文日期
  --secret <密级>      密级
  --urgency <程度>     紧急程度

示例:
  node convert.js input.md output.docx --type notice --org "xxx公司" --title "关于xxx的通知"
    `);
    process.exit(1);
  }

  const inputPath = args[0];
  const outputPath = args[1];
  
  // 解析选项
  const options = {};
  for (let i = 2; i < args.length; i += 2) {
    const key = args[i].replace('--', '');
    const value = args[i + 1];
    options[key] = value;
  }

  // 读取输入文件
  let content;
  try {
    content = fs.readFileSync(inputPath, 'utf8');
  } catch (e) {
    console.error('无法读取输入文件:', e.message);
    process.exit(1);
  }

  // 执行转换
  const converter = new OfficialDocConverter(options);
  
  try {
    await converter.fromMarkdown(content, outputPath);
    console.log('转换成功:', outputPath);
  } catch (e) {
    console.error('转换失败:', e.message);
    process.exit(1);
  }
}

// 导出模块
module.exports = { OfficialDocConverter };

// 如果直接运行
if (require.main === module) {
  main();
}
