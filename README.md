# 听课记录智能体

一个把**手写听课记录图片**自动整理成**规范 Word 电子听课记录**的本地智能体应用。面向高中信息技术听课场景，但也适用于其他学科。

上传图片 → 自动识别手写内容 → 按学科教学常识润色成文 → 生成带表格的 Word 文档，序号自动递增。

![license](https://img.shields.io/badge/license-MIT-blue.svg)

## 功能

- 支持一次上传多张手写图片，按上传顺序合并识别
- 自动提取学科、授课人、听课班级、课题、听课时间，并撰写教学过程、评析、反思与总结
- 严格遵守红线：识别不清的字段留空，不编造教师姓名、时间、案例
- 小标题自动加粗（课堂导入、新知讲授、课堂亮点等），反思与总结正文首行缩进
- 序号自动递增，文件名与表内标题同步
- 可自定义 Word 模板（.docx），也可使用内置标准版式
- 数据全程留在本机，不经过任何第三方服务器

## 下载与使用（Windows）

1. 到 [Releases](https://github.com/lily200309/lecture-notes-agent/releases/latest) 下载 `tingke-agent.exe`，放到任意文件夹（建议单独建一个文件夹）
2. 双击运行，浏览器会自动打开设置页面
3. 按提示填写：
   - **DeepSeek API Key**：到 [platform.deepseek.com/api_keys](https://platform.deepseek.com/api_keys) 注册并创建，复制粘贴。费用自理，本软件不收取任何费用
   - **文件保存位置**：生成的 Word 存到哪里
   - **自定义模板**（可选）：你自己的 .docx 听课记录表
4. 点「保存设置并开始使用」，之后每次双击 exe 直接进主界面
5. 上传图片，点「开始生成 Word」

> 忘记密钥或想改设置：打开浏览器访问 `http://127.0.0.1:8765/setup`，或删除程序目录下的 `config.json` 后重启。

## 从源码运行

需要 Python 3.10+：

```bash
pip install -r requirements.txt
python app.py
```

浏览器会自动打开。首次按提示设置即可。

## 自己打包 exe

```bash
pip install pyinstaller
pyinstaller --onefile --noconsole --name 听课记录智能体 \
  --add-data "web;web" \
  --hidden-import docx \
  app.py
```

生成的 exe 在 `dist/` 目录。

## 两种形态

本项目提供两种使用方式：

1. **exe 桌面应用**（dist/听课记录智能体.exe）：独立运行，自己调 AI 接口，需填 DeepSeek API Key。适合不懂技术的用户。
2. **Skill 技能包**（skill/ 目录）：给 AI 助手（如 WorkBuddy）装的能力包，由 AI 助手负责识别图片，脚本只管生成 Word，无需 API Key。适合已经在用 AI 助手的用户。详见 skill/README.md。

## 文件说明

- `config.json`：你的配置（API Key、保存路径），**请勿提交到 Git**
- `模板.docx`：你上传的自定义模板（可选），程序会自动识别表头填入内容
- `.听课记录序号.txt`：保存在你的输出目录里，记录当前序号

## 隐私与安全

- API Key 只保存在你本机 `config.json`，不会上传到任何地方
- 图片直接由本机发送给 DeepSeek 官方接口，不经过第三方中转
- 如果你不放心，可以随时删除 `config.json` 重置

## 开源协议

MIT License。可自由使用、修改、分发，但请保留原作者信息。

## 致谢

基于 DeepSeek 视觉模型与 python-docx 构建。
