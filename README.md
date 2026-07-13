# WordTick

一个内嵌于 Microsoft Word 的 AI 文档助手（Office 加载项）。选中文字，用自然语言下达指令，让 AI 直接帮你改写、排版、校核数据、插入表格与公式——所有改动都落在当前文档里，无需在 Word 和网页之间来回复制粘贴。

支持 OpenAI 与 Anthropic 两大模型协议，也可接入兼容这两种协议的第三方网关。

## 功能特性

- **文本改写**：修改当前选区，或在全文中查找并替换指定文本
- **格式调整**：加粗、斜体、下划线、字号、颜色、对齐方式等一键设置
- **表格插入**：按指定行列数建表，并可由 AI 自主决定边框样式（三线表、无框表、外框表、虚线分隔等任意组合）
- **数据校核**：以前文为准，自动核对选区内的参数、单位、公式变量与计算结果，只改不一致处，保留原文其余内容
- **公式支持**：可插入 OOXML 数学公式
- **多配置管理**：保存多套 API 配置（Key / Base URL / 模型），随时切换
- **双协议支持**：OpenAI（GPT 系列）与 Anthropic（Claude 系列），也支持兼容协议的第三方网关

## 环境要求

- Microsoft Word（Mac 版或 Windows 桌面版，支持 Office 加载项）
- Node.js（用于本地起 HTTPS 服务器托管加载项文件）
- 一个 OpenAI 或 Anthropic 的 API Key（运行时在界面填写，**不写入代码、不上传仓库**）

## 快速开始（Mac）---win用cc/codex配置安装 or debug（win未测试）

### 1. 安装本地 HTTPS 证书

Office 加载项强制要求 HTTPS，首次使用需安装本地开发证书（只需一次）：

```bash
npm run certs:install
```

### 2. 启动本地服务器

```bash
npm start
```

服务器会在 `https://127.0.0.1:3000` 托管加载项文件，保持该终端窗口开启。

### 3. 侧载到 Word

另开一个终端执行：

```bash
npm run sideload:mac
```

然后**完全退出 Word 再重新打开**，在「开始」选项卡即可看到 **WordTick** 按钮，点击打开任务窗格。

### 4. 填写 API 配置

在任务窗格中选择模型提供方（OpenAI / Anthropic），填入 API Key 与（可选的）Base URL，保存即可开始使用。

## 常用命令

| 命令 | 说明 |
| --- | --- |
| `npm start` | 启动本地 HTTPS 服务器（端口 3000） |
| `npm run certs:install` | 安装本地开发证书 |
| `npm run sideload:mac` | 侧载加载项到 Mac 版 Word |
| `npm run unsideload:mac` | 从 Mac 版 Word 移除加载项 |
| `npm run clear-cache:mac` | 清理 Office 加载项缓存 |

## 更新加载项后如何刷新

- **改了 `manifest.xml`（显示名、按钮等）**：需重新侧载——先 `npm run unsideload:mac`，再 `npm run clear-cache:mac`，最后 `npm run sideload:mac`，然后完全退出并重开 Word。
- **只改了页面或脚本（`app.js`、`index.html` 等）**：一般关掉任务窗格再重开即可；顽固不更新时清一次缓存。

## 安全说明

- **API Key 不进代码**：密钥仅在运行时由界面读取，保存在 Word 任务窗格的浏览器本地存储（localStorage）中，不写入任何源码文件，也不会随仓库上传。
- **本地证书私钥不入仓库**：`*.pem`（如 `localhost-key.pem`）已在 `.gitignore` 中排除，不会被提交。

## 项目结构

```
word-ai/
├── index.html              # 任务窗格界面
├── commands.html           # 命令入口页
├── app.js                  # 界面逻辑与初始化
├── styles.css              # 样式
├── manifest.xml            # Office 加载项清单
├── ai/                     # AI 协议适配层
│   ├── api-handler.js      # 配置管理与请求分发
│   ├── openai-adapter.js   # OpenAI 协议适配
│   └── anthropic-adapter.js# Anthropic 协议适配
├── utils/
│   ├── command-parser.js   # 指令解析
│   └── document-utils.js   # Word 文档操作（改写/表格/公式等）
└── scripts/                # 侧载与缓存清理脚本
```

## 许可证

本项目采用 [Apache License 2.0](LICENSE) 开源许可证。
