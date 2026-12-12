# custom_docs — 自定义中文文档

本目录存放团队自定义的**全中文 Word 文档**，与官方 `docs/` 分离。后续文档请都写在这里。

## 如何查看目录

用 Microsoft Word 或 WPS 打开任意 `.docx` 后，选中文首「目录」→ 右键 → **更新域**，即可生成带页码的目录。文首另有「快速目录」列表，不更新域也能浏览章节。

## 文档列表

| 文件 | 说明 |
|---|---|
| [00-文档总览与索引.docx](./00-文档总览与索引.docx) | 索引、术语速查、维护约定 |
| [01-整体架构.docx](./01-整体架构.docx) | 架构图、轮次、能力接缝 |
| [02-部署与启动.docx](./02-部署与启动.docx) | 安装、构建、profile 启动 |
| [03-仓库目录与功能点.docx](./03-仓库目录与功能点.docx) | 顶层目录与包分组地图 |
| [04-Cordis插件框架.docx](./04-Cordis插件框架.docx) | Cordis 核心概念与事件语义 |
| [05-桌面应用.docx](./05-桌面应用.docx) | Electron 桌面结构与运维 |
| [06-Python-SDK.docx](./06-Python-SDK.docx) | Python SDK 与内置运行时 |
| [07-插件与配置运维.docx](./07-插件与配置运维.docx) | plugin／bundle／patch／排障 |

### 模块文档（modules/）

| 文件 | 模块 |
|---|---|
| [modules/01-核心主干-core.docx](./modules/01-核心主干-core.docx) | 核心主干 |
| [modules/02-大语言模型-llm.docx](./modules/02-大语言模型-llm.docx) | 大语言模型 |
| [modules/03-会话持久化-session.docx](./modules/03-会话持久化-session.docx) | 会话持久化与检索 |
| [modules/04-执行与沙箱-shell-sandbox.docx](./modules/04-执行与沙箱-shell-sandbox.docx) | 命令执行与进程限制 |
| [modules/05-文件系统与技能-fs-skill.docx](./modules/05-文件系统与技能-fs-skill.docx) | 文件系统、技能与文档 |
| [modules/06-智能体协作-subagent-team.docx](./modules/06-智能体协作-subagent-team.docx) | 子智能体与协作 |
| [modules/07-人机交互-interaction.docx](./modules/07-人机交互-interaction.docx) | 人机协作与账号 |
| [modules/08-Web界面-host-client.docx](./modules/08-Web界面-host-client.docx) | Web 宿主与客户端 |
| [modules/09-SDK与自动化-sdk-acp.docx](./modules/09-SDK与自动化-sdk-acp.docx) | SDK、自动化与扩展 |
| [modules/10-应用与原生-apps-native.docx](./modules/10-应用与原生-apps-native.docx) | 应用、原生与外围 |

## 推荐阅读顺序

1. `00` 总览与术语 → `01` 架构 → `04` Cordis
2. `02` 部署启动 → `07` 插件运维（按需 `05` 桌面 / `06` Python）
3. `03` 目录地图 → `modules/*` 对应模块

## 重新生成

```sh
python3 custom_docs/scripts/generate_docs.py
```

注意：重新生成会覆盖同名 Word 文件。若有手工增补，请先备份。
