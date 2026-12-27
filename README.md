# docx-skill-4-shnu-paper

面向 **上海师范大学学术学位硕士研究生学位论文（应用经济学，2025年12月定稿）** 的 AI Agent Word（`.docx`）排版与质检 Skill。

本项目基于 [Gostyan/docx-skill-4-cn-paper](https://github.com/Gostyan/docx-skill-4-cn-paper) 二次定制，完整内置上海师范大学应用经济学硕士学位论文全部 10 个组成部分（封面、独创性声明与授权声明、中文摘要、英文摘要、目录、正文、参考文献、附录、攻读学位期间取得的研究成果、致谢）的页面、分节、双面外侧页码、字体、自动间距控制、标题、三线表、OMML 公式、脚注与盲审质检规范。

## 核心定制参数一览

| 部位 / 项目 | 定制规范 |
| :--- | :--- |
| **纸张与页边距** | A4（21.00 × 29.70 cm），上下 2.54 cm、左右 3.17 cm，有效版心 `8312` DXA；页眉/页脚距边界 2.00 cm |
| **分节、页眉与双面页码** | 封面与声明无页眉页码；中英文摘要、目录连续使用大写罗马数字（`I, II, III...`）；第 1 章重新从阿拉伯数字 `1` 开始；各章独立分节并显示当前章节名称页眉；启用 `<w:evenAndOddHeaders/>`，双面打印页码置于外侧（奇数页右、偶数页左） |
| **正文段落与中西文间距** | 小四号宋体（英文与数字 Times New Roman），两端对齐，首行缩进 2 字符，1.5 倍行距，段前段后 0 磅；显式关闭 `<w:autoSpaceDE w:val="0"/>` 与 `<w:autoSpaceDN w:val="0"/>` 并清理中数/中西多余空格 |
| **标题层级** | 一级（章、`第1章 标题`）三号黑体加粗居中、每章另起一页；二级（`1.1`）小三号黑体；三级（`1.1.1`）四号黑体；四级小四号黑体；标题数字与英文统一使用 Times New Roman |
| **摘要与目录标题** | 统一锁定为**三号黑体加粗居中**（英文 `Abstract` 三号 Times New Roman 加粗居中），段前段后 1 行；目录位于英文摘要之后 |
| **图题与表题** | 图题位于图下，**五号宋体不加粗**居中（段前 6 磅、段后 12 磅）；表题位于表上，**五号黑体加粗**居中（段前段后 6 磅） |
| **三线表与公式** | 三线表（1.5pt / 0.75pt / 1.5pt，表内与注释小五宋体）；独立公式三列无边框表 `[567 | 7178 | 567]` DXA，原生 Word OMML（Cambria Math）居中，分章编号 `(3-1)` 右对齐 |
| **引注、脚注与参考文献** | 应用经济学正文采用**作者（出版年）**制；脚注每页单独编号（`eachPage`）；文后参考文献按 GB/T 7714-2015 拼音正序 `[1]` 列示（五号宋体 1.5 倍行距） |
| **专项质检 (`validate_shnu.py`)** | 一键检查页面分节、字体、段落与自动间距、图表三线表、原生公式、页眉页码、引文脚注、盲审脱敏与修订批注 8 大模块 |

完整 10 个部位逐项格式细则见 `docx-editor-cn/references/shnu-applied-econ-spec.md`。

## 目录结构

```text
docx-skill-4-shnu-paper/
├── README.md
├── LICENSE.txt
├── .gitignore
└── docx-editor-cn/
    ├── SKILL.md                           # Skill 主说明文件
    ├── package.json                       # Node.js 依赖 (docx, temml, fast-xml-parser)
    ├── package-lock.json
    ├── references/
    │   └── shnu-applied-econ-spec.md      # 上师大应用经济学全要素规范细则
    ├── examples/
    │   └── legacy_convert_paper.js        # 归档的原通用版示例脚本（9070 DXA，仅供参考）
    └── scripts/
        ├── new_doc.js                     # 上师大多分节、双面外侧页码与自动间距控制生成脚本
        ├── validate_shnu.py               # 上师大应用经济学 8 模块论文专项格式与盲审检查脚本
        ├── mathml-to-docx.js              # MathML -> Word 原生 OMML 转换器
        ├── table.py                       # 上师大三线表 XML 插入脚本 (8312 DXA)
        ├── formula.py                     # 上师大三列公式表 XML 插入脚本 (8312 DXA)
        ├── comment.py                     # 批注插入脚本
        ├── accept_changes.py              # 批量接受修订脚本
        └── office/                        # unpack / pack / validate / soffice 工具集
```

## 快速安装与使用

### 1. 在支持 Agent Skills 的客户端导入

将仓库中的 `docx-editor-cn/` 文件夹直接放入你的 Agent Skills 目录（或直接提供本仓库链接让 Agent 自动导入）。

### 2. 本地生成与双重校验

```bash
cd docx-editor-cn
npm install

# 1) 生成上师大规范 Word 文档（支持多分节、双面外侧页码与自动间距关闭）
node scripts/new_doc.js your_paper.md output.docx

# 2) OOXML 结构合法性校验
python3 scripts/office/validate.py output.docx

# 3) 上师大应用经济学 8 模块专项检查（盲审模式可附带敏感词列表）
python3 scripts/validate_shnu.py output.docx --blind-review --redact "学生姓名,学号,导师姓名"
```

## 致谢与许可

上游核心架构与 OOXML 工具脚本来自 [Gostyan/docx-skill-4-cn-paper](https://github.com/Gostyan/docx-skill-4-cn-paper)，许可协议见 `LICENSE.txt`。
