# docx-skill-4-shnu-paper

面向 **上海师范大学学术学位硕士研究生学位论文（应用经济学，2025年12月定稿）** 的 AI Agent Word（`.docx`）排版 Skill。

本项目基于 [Gostyan/docx-skill-4-cn-paper](https://github.com/Gostyan/docx-skill-4-cn-paper) 二次定制，完整内置上海师范大学应用经济学硕士学位论文全部 10 个组成部分（封面、独创性声明与授权声明、中文摘要、英文摘要、目录、正文、参考文献、附录、攻读学位期间取得的研究成果、致谢）的页面、字体、标题、三线表、OMML 公式、脚注与盲审排版规范。

## 核心定制参数一览

| 部位 / 项目 | 定制规范 |
| :--- | :--- |
| **纸张与页边距** | A4（21.00 × 29.70 cm），上下 2.54 cm、左右 3.17 cm，有效版心 `8312` DXA；页眉/页脚距边界 2.00 cm |
| **正文段落** | 小四号宋体（英文与数字 Times New Roman），两端对齐，首行缩进 2 字符，1.5 倍行距，段前段后 0 磅 |
| **标题层级** | 一级（章、`第1章 标题`）三号黑体加粗居中、每章另起一页；二级（`1.1`）小三号黑体；三级（`1.1.1`）四号黑体；四级小四号黑体 |
| **摘要与目录标题** | 统一锁定为**三号黑体加粗居中**（英文 `Abstract` 三号 Times New Roman 加粗居中），段前段后 1 行 |
| **图题与表题** | 图题位于图下，**五号宋体**居中（段前 6 磅、段后 12 磅）；表题位于表上，**五号黑体加粗**居中（段前段后 6 磅） |
| **三线表与公式** | 三线表（1.5pt / 0.75pt / 1.5pt，表内与注释小五宋体）；独立公式三列无边框表 `[567 | 7178 | 567]` DXA，原生 Word OMML 居中，分章编号 `(3-1)` 右对齐 |
| **引注、脚注与参考文献** | 应用经济学正文采用**作者（出版年）**制；脚注每页单独编号；文后参考文献按 GB/T 7714-2015 拼音正序 `[1]` 列示（五号宋体 1.5 倍行距） |
| **页眉、页码与盲审** | 封面与声明不加页眉页码（学校代码 `10270`，盲审留空姓名/学号/导师）；中英文摘要与目录编罗马页码；第 1 章起编阿拉伯页码，支持双面奇偶页设置 |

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
    └── scripts/
        ├── new_doc.js                     # 已按上师大版心与样式预配置的 docx-js 生成模板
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

### 2. 本地运行脚本

```bash
cd docx-editor-cn
npm install
node scripts/new_doc.js your_paper.md output.docx
python3 scripts/office/validate.py output.docx
```

## 致谢与许可

上游核心架构与 OOXML 工具脚本来自 [Gostyan/docx-skill-4-cn-paper](https://github.com/Gostyan/docx-skill-4-cn-paper)，许可协议见 `LICENSE.txt`。
