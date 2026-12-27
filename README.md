# AI Desktop Assistant

基于 Python 的个人 AI 桌面助手，将 **tkinter 悬浮窗** 与 **Gradio 网页界面** 结合，面向阅读、笔记整理和截图问答等桌面场景。

## 功能

- **悬浮阅读助手**：全局热键唤起，捕获当前选中的文字或复制的文件，读取内容后进行摘要、问答和翻译。
- **工具调用**：基于 OpenAI 兼容 API 的 Function Calling，支持联网搜索、打开链接、保存 Word、长期记忆 4 类工具；单轮对话最多进行 6 轮工具调用。
- **网页端功能**：智能笔记整理并导出 Word、全屏/区域截图 OCR 问答、自适应出题。
- **桌面集成**：系统托盘、置顶悬浮窗、划词翻译弹窗、流式回复、剪贴板备份与恢复。
- **会话保存**：支持最近一次对话恢复、长期记忆和完整聊天日志的本地保存。
- **依赖兼容**：处理可选的 PaddleOCR 依赖缺失，并兼容 PaddleOCR 2.x/3.x 的 API 差异。

## 快速开始

环境：Windows（全局热键、剪贴板捕获仅 Windows 支持）；建议 Python 3.12/3.13。

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
# 需要截图 OCR 时再安装：
pip install -r requirements-ocr.txt
python app.py
```

只启动 tkinter 悬浮窗、不启动 Gradio：

```powershell
python app.py --no-web
```

## 配置

通过界面“API 设置”或环境变量提供 OpenAI 兼容服务：

- `OPENAI_API_KEY`：API Key。
- `OPENAI_BASE_URL`：兼容 API 地址，默认 `https://api.openai.com/v1`。
- `AI_MODEL`：模型名，默认 `gpt-4o`。
- `HOTKEY`：唤起阅读助手的热键，默认 `ctrl+alt+a`。
- `HOTKEY_TRANSLATE`：划词翻译热键，默认 `ctrl+alt+t`。

> **隐私提醒**：通过界面保存设置时，API Key 会写入程序目录下的 `config.json`；会话与记忆会写入本地 Markdown/JSON 文件。这些运行数据已被 `.gitignore` 排除，请勿把它们上传到 GitHub 或发给他人。

## 主要代码结构

- `app.py`：桌面悬浮窗、网络与 OCR 调用、工具调用循环、Gradio UI。
- `requirements.txt`：基础依赖。
- `requirements-ocr.txt`：可选 OCR 依赖，PaddlePaddle 暂不支持 Python 3.14。

## 说明

这是个人学习与实践项目，使用时应遵守所接入 API 服务商的条款，并妥善保管自己的密钥。
