# custom_docs / 智能体规约（中文）

本文件给在本仓库工作的 AI／Agent 读。官方英文守则仍以根目录 [AGENTS.md](../AGENTS.md) 为准；此处强调团队额外要求。

## 多端同步（必读）

**对 Harness 源码的任何产品行为更新，必须同步到各交付面，禁止只改一端。**

| 原则 | 做法 |
|---|---|
| 共享优先 | 会话／工具／模型／循环／能力接缝写在 `packages/` 与共享组合包（如 `dsh-base`），由各 profile 共同消费 |
| 同变更对齐 | GUI 可见 → 同改 Web + Desktop；循环／会话契约 → 同改 TS SDK + Python SDK；默认能力 → 检查相关 `bundle/*` |
| 禁止单端补丁 | 不要只在 `apps/web` 或只在 `apps/desktop` 复制业务修复；壳层只留真正平台特有逻辑 |
| 完成前自检 | 列出受影响的 web／desktop／headless／sdk／acp／python，确认无遗漏 |

交付面包括但不限于：

- Web：`packages/client`、`packages/host`、`apps/web`，profile `web`
- 桌面：`apps/desktop`、`apps/desktop-host`，profile `desktop`
- Headless / SDK / ACP：对应 profile 与 `packages/sdk`、`python/`
- 共享组合：`packages/bundle/*`

Cursor 常驻规则：[.cursor/rules/multi-surface-sync.mdc](../.cursor/rules/multi-surface-sync.mdc)

## 文档

自定义中文 Word 文档在本目录；阅读顺序见 [阅读顺序.md](./阅读顺序.md)。
