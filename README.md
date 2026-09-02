# Python Account

一个使用 Python 编写的命令行个人记账程序，支持记录和管理日常支出与收入，并以日元和人民币显示金额。

## 主要功能

- 记录支出和收入
- 根据关键词或 OpenAI API 自动分类
- 中文语音记账，并允许在保存前修改识别结果
- 查看今日、本周、本月及近 7 日消费汇总
- 按分类查看消费明细与占比
- 搜索、删除和撤回删除记录
- 生成消费图表
- 导出 Excel 文件
- 自动备份本地账目

## 环境要求

- Python 3.10 或更高版本
- macOS、Linux 或 Windows

## 安装

克隆仓库并进入项目目录：

```bash
git clone https://github.com/cbingxuan97-lang/Python_Account.git
cd Python_Account
```

建议创建虚拟环境：

```bash
python3 -m venv .venv
source .venv/bin/activate
```

Windows 用户使用：

```powershell
.venv\Scripts\activate
```

安装基础依赖：

```bash
pip install -r requirements.txt
```

如需使用语音记账，请安装可选依赖：

```bash
pip install -r requirements-voice.txt
```

macOS 安装 `PyAudio` 前可能还需要：

```bash
brew install portaudio
```

## 运行

```bash
python3 记账.py
```

程序首次运行时会在本地自动创建账目数据文件。

## 可选：启用 AI 自动分类

程序在没有 API Key 时仍可通过本地关键词分类。若要使用 OpenAI 自动分类，请先设置环境变量：

```bash
export OPENAI_API_KEY="your_api_key_here"
```

请勿将真实 API Key 写入代码或提交到 GitHub。

## 数据隐私

账目 CSV、删除记录、备份、智能分类记录和 Excel 导出文件均被 `.gitignore` 排除，不会上传到 GitHub。请勿强制提交包含个人财务信息的文件。

## 项目状态

这是一个个人学习项目，目前主要通过命令行使用。
