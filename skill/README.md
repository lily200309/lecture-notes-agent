# Skill 版：听课记录归档

这是给 AI 助手（如 WorkBuddy）用的 Skill 技能包。上传手写听课记录图片，AI 会自动识别、润色，并生成规范 Word 文档。

## 安装

把这个 `skill` 文件夹整个复制到 AI 助手的技能目录：

- WorkBuddy：`~/.workbuddy/skills/听课记录归档/`
- 其他助手：放到它约定的技能目录，确保能读到 `SKILL.md`

复制后目录结构应为：

```
听课记录归档/
├── SKILL.md
├── scripts/
│   └── generate_record.py
└── README.md
```

## 依赖

生成脚本需要 python-docx：

```bash
pip install python-docx
```

## 使用

装好后，对 AI 助手说「归档听课记录」并上传图片即可。

首次使用会让你指定一个**输出目录**（放生成的 Word 文件）。脚本会自动维护序号，从「听课记录_1.docx」开始，跨会话递增。

手动调用脚本：

```bash
python scripts/generate_record.py --data 数据.json --output-dir 输出目录
```

查看下次序号：

```bash
python scripts/generate_record.py --peek --output-dir 输出目录
```

## 说明

- 识别图片由 AI 助手的多模态能力完成，不需要额外 OCR 工具
- 脚本本身不含 API 调用，只负责排版生成 Word，无密钥问题
- 输出目录、Python 路径均可配置，不写死，任意电脑可用
