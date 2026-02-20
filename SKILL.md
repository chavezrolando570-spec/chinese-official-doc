---
name: chinese-official-doc
description: 将 Markdown 或 Word 文档转换为中国党政机关标准公文格式（GB/T 9704-2012）。支持通知、报告、函、决定、批复、公告等公文类型，自动识别公文要素并应用标准格式。
---

# 中国党政机关公文格式转换

## 概述

本技能将 Markdown (.md) 或 Word (.docx) 文档转换为符合 **GB/T 9704-2012《党政机关公文格式》** 国家标准的正式公文文档。

## 何时使用本技能

- 用户需要将 Markdown 文档转换为标准公文格式
- 用户需要将现有 Word 文档排版为党政机关公文格式
- 用户需要创建符合国家标准的正式公文（通知、报告、函、决定、批复等）

---

## 公文格式标准 (GB/T 9704-2012)

### 公文要素

| 要素 | 说明 | 格式要求 |
|------|------|----------|
| **份号** | 公文印制份数编号 | 6位阿拉伯数字，如：000001 |
| **密级和保密期限** | 秘密等级 | 绝密★30年、机密★20年、秘密★10年 |
| **紧急程度** | 公文送达时限 | 特急、加急 |
| **发文机关标志** | 公文版头 | 居中红色小标宋体 |
| **发文字号** | 机关代字+年份+序号 | 如：中办发〔2024〕15号 |
| **签发人** | 文件签发者姓名 | 平行排列于发文字号右侧 |
| **标题** | 公文标题 | 2号小标宋体，居中 |
| **主送机关** | 受理机关名称 | 3号仿宋体，顶格 |
| **正文** | 公文主体内容 | 3号仿宋体 |
| **附件说明** | 附件信息 | 3号仿宋体 |
| **发文机关署名** | 落款单位 | 3号印章 |
| **成文日期** | 文件形成日期 | 3号阿拉伯数字 |
| **印章** | 公章 | 居中下压成文日期 |
| **附注** | 说明事项 | 3号仿宋体 |
| **抄送机关** | 抄送单位 | 4号仿宋体 |
| **印发机关和日期** | 印发信息 | 4号仿宋体 |
| **页码** | 页面编号 | 4号半角阿拉伯数字 |

### 页面设置

- **纸张**: A4 (210mm × 297mm)
- **页边距**: 上37mm，下35mm，左28mm，右26mm
- **版心**: 156mm × 225mm

### 字体字号

| 要素 | 字体 | 字号 |
|------|------|------|
| 发文机关标志 | 小标宋体 | 红色 |
| 密级/紧急程度 | 3号黑体 | 红色 |
| 发文字号 | 3号仿宋体 | 黑色 |
| 签发人 | 3号仿宋体 | 黑色 |
| 标题 | 小标宋体 | 2号 |
| 主送机关 | 仿宋体 | 3号 |
| 正文 | 仿宋体 | 3号 |
| 附件标题 | 3号黑体 | 黑色 |
| 抄送/印发 | 仿宋体 | 4号 |
| 页码 | 半角阿拉伯数字 | 4号 |

---

## 使用方法

### 方式一：从命令行转换

```bash
# Markdown 转公文
node scripts/convert.js input.md output.docx --type notice

# Word 转公文
node scripts/convert.js input.docx output.docx --type report

# 指定自定义模板
node scripts/convert.js input.md output.docx --template custom
```

### 方式二：在对话中转换

用户提供 Markdown 或 Word 内容后，按照以下流程：

1. **识别公文类型**：根据内容判断公文类型（通知/报告/函/决定/批复/公告）
2. **提取公文要素**：识别标题、主送、正文、落款等
3. **生成标准公文**：调用转换脚本生成符合 GB/T 9704-2012 的文档

---

## 支持的公文类型

| 类型 | 英文 | 适用场景 |
|------|------|----------|
| 通知 | notice | 传达要求下级机关执行的事项 |
| 报告 | report | 向上级机关汇报工作 |
| 函 | letter | 不相隶属机关商洽工作 |
| 决定 | decision | 对重要事项作出决策 |
| 批复 | reply | 答复下级机关请示 |
| 公告 | announcement | 公布重要事项 |
| 通告 | notice-announcement | 公布应当遵守事项 |
| 意见 | opinion | 对重要问题提出见解 |
| 纪要 | minutes | 记录会议主要精神 |

---

## 公文模板

预置模板位于 `templates/` 目录：

- `notice.json` - 通知模板
- `report.json` - 报告模板
- `letter.json` - 函模板
- `decision.json` - 决定模板
- `reply.json` - 批复模板
- `announcement.json` - 公告模板

详见 `references/templates.md`

---

## 转换脚本

核心转换脚本：`scripts/convert.js`

### 主要功能

1. **输入解析**：识别 Markdown 或 Word 内容
2. **要素提取**：自动识别公文各要素
3. **格式转换**：应用标准公文格式
4. **输出生成**：生成符合标准的 .docx 文件

### 编程接口

```javascript
const { OfficialDocConverter } = require('./scripts/converter');

const converter = new OfficialDocConverter({
  type: 'notice',           // 公文类型
  template: 'default',      // 模板名称
  title: '关于xxx的通知',    // 手动指定标题
  mainOrg: 'xxx办公室',      // 主送机关
  org: 'xxx公司',           // 发文机关
  date: '2024年1月1日'      // 成文日期
});

// 从Markdown转换
await converter.fromMarkdown(markdownContent, 'output.docx');

// 从Word转换
await converter.fromWord(wordPath, 'output.docx');
```

详见 `references/api.md`

---

## 示例

### 输入 (Markdown)

```markdown
# 关于召开2024年度工作会议的通知

xx部、xx部：

为总结2024年度工作，部署2025年度任务，经研究，决定召开年度工作会议。现将有关事项通知如下：

一、会议时间：2024年12月25日（星期三）上午9:00
二、会议地点：机关五楼会议室
三、参会人员：各部门负责人

请各部门接此通知后，认真准备参会材料，准时参加会议。

xxx办公室
2024年12月20日
```

### 输出

生成的 .docx 文件将包含：
- 发文机关标志（红色小标宋体）
- 发文字号
- 标题（2号小标宋体居中）
- 主送机关（3号仿宋体顶格）
- 正文（3号仿宋体）
- 落款和日期（3号）
- 符合 GB/T 9704-2012 的所有格式要素

---

## 依赖

- `docx`: `npm install -g docx` - 用于生成 Word 文档
- `pandoc`: 用于将 Word 转换为 Markdown
- `turndown`: 将 HTML 转换为 Markdown

---

## 参考文档

- `references/gb9704-2012.md` - GB/T 9704-2012 完整规范
- `references/templates.md` - 模板使用说明
- `references/api.md` - 编程接口文档
- `references/examples.md` - 转换示例
