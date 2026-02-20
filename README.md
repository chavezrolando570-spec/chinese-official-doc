# 中国党政机关公文格式转换 Skill

将 Markdown 或 Word 文档转换为符合 GB/T 9704-2012 标准的党政机关公文格式文档。

## 目录结构

```
chinese-official-doc/
├── SKILL.md                    # 主技能文件
├── README.md                   # 说明文档
├── scripts/
│   └── convert.js              # 核心转换脚本
├── templates/
│   ├── notice.json             # 通知模板
│   ├── report.json             # 报告模板
│   ├── letter.json             # 函模板
│   ├── decision.json           # 决定模板
│   ├── reply.json              # 批复模板
│   └── announcement.json       # 公告模板
├── config/
│   └── default.json            # 默认配置
├── references/
│   ├── gb9704-2012.md          # GB/T 9704-2012 标准说明
│   ├── templates.md            # 模板使用说明
│   ├── api.md                  # API 文档
│   └── examples.md             # 示例
└── test/
    └── sample-notice.md        # 测试用例
```

## 使用方法

### 命令行转换

```bash
# 基本用法
node scripts/convert.js input.md output.docx

# 指定公文类型
node scripts/convert.js input.md output.docx --type notice

# 指定发文机关
node scripts/convert.js input.md output.docx --org "xxx公司"

# 完整参数示例
node scripts/convert.js input.md output.docx \
  --type notice \
  --org "xxx公司" \
  --title "关于xxx的通知" \
  --main-org "各部门" \
  --doc-number "〔2024〕15号" \
  --signer "张三" \
  --date "2024年1月1日"
```

### 编程使用

```javascript
const { OfficialDocConverter } = require('./scripts/convert');

const converter = new OfficialDocConverter({
  type: 'notice',
  org: 'xxx公司',
  docNumber: '〔2024〕15号',
  signer: '张三'
});

await converter.fromMarkdown(markdownContent, 'output.docx');
```

## 支持的公文类型

| 类型 | 说明 |
|------|------|
| notice | 通知 |
| report | 报告 |
| letter | 函 |
| decision | 决定 |
| reply | 批复 |
| announcement | 公告 |
| opinion | 意见 |
| minutes | 纪要 |

## 公文要素

根据 GB/T 9704-2012，支持以下要素：

- **份号**：公文印制份数编号
- **密级**：绝密、机密、秘密
- **紧急程度**：特提、特急、加急、平急
- **发文机关标志**：红色小标宋体
- **发文字号**：如〔2024〕15号
- **签发人**
- **标题**：2号小标宋体居中
- **主送机关**：3号仿宋体顶格
- **正文**：3号仿宋体
- **附件说明**
- **发文机关署名**
- **成文日期**
- **印章**
- **附注**
- **抄送机关**
- **印发机关和日期**
- **页码**

## 依赖

- Node.js
- docx: `npm install -g docx`

## 标准参考

GB/T 9704-2012《党政机关公文格式》
