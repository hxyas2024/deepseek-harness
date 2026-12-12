#!/usr/bin/env python3
"""生成 DeepSeek Harness 中文 Word 文档到 custom_docs/。"""

from __future__ import annotations

import os
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parents[2]
OUT = Path(__file__).resolve().parents[1]
MODULES = OUT / "modules"


def set_run_font(run, name="微软雅黑", size=11, bold=False, color=None):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold
    if color is not None:
        run.font.color.rgb = color


def style_doc(doc: Document):
    section = doc.sections[0]
    section.top_margin = Cm(2.2)
    section.bottom_margin = Cm(2.2)
    section.left_margin = Cm(2.4)
    section.right_margin = Cm(2.4)
    normal = doc.styles["Normal"]
    normal.font.name = "微软雅黑"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
    normal.font.size = Pt(11)
    for level in range(1, 4):
        style = doc.styles[f"Heading {level}"]
        style.font.name = "微软雅黑"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
        style.font.color.rgb = RGBColor(0x1A, 0x1A, 0x2E)
        style.font.bold = True
        style.font.size = Pt(18 - (level - 1) * 2)


def add_heading(doc, text, level=1):
    p = doc.add_heading(text, level=level)
    for run in p.runs:
        set_run_font(run, size=18 - (level - 1) * 2, bold=True, color=RGBColor(0x1A, 0x1A, 0x2E))
    return p


def add_para(doc, text, *, bold=False, size=11, space_after=8):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    run = p.add_run(text)
    set_run_font(run, size=size, bold=bold)
    return p


def add_bullets(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        run = p.add_run(item)
        set_run_font(run)
        p.paragraph_format.space_after = Pt(4)


def add_code(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(8)
    p.paragraph_format.left_indent = Cm(0.4)
    run = p.add_run(text)
    set_run_font(run, name="Menlo", size=9)
    run.font.name = "Menlo"
    shading = OxmlElement("w:shd")
    shading.set(qn("w:fill"), "F5F5F7")
    shading.set(qn("w:val"), "clear")
    p._p.get_or_add_pPr().append(shading)
    return p


def add_table(doc, headers, rows):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = ""
        run = cell.paragraphs[0].add_run(h)
        set_run_font(run, size=10, bold=True)
        shading = OxmlElement("w:shd")
        shading.set(qn("w:fill"), "E8EEF7")
        shading.set(qn("w:val"), "clear")
        cell._tc.get_or_add_tcPr().append(shading)
    for r_i, row in enumerate(rows):
        for c_i, val in enumerate(row):
            cell = table.rows[r_i + 1].cells[c_i]
            cell.text = ""
            run = cell.paragraphs[0].add_run(str(val))
            set_run_font(run, size=10)
    doc.add_paragraph()
    return table


def add_toc_field(doc):
    """插入 Word 目录域；用 Word/WPS 打开后右键「更新域」即可生成页码。"""
    add_para(doc, "目录（打开文档后右键目录 → 更新域，可刷新页码）", bold=True, size=12)
    p = doc.add_paragraph()
    run = p.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = ' TOC \\o "1-3" \\h \\z \\u '
    fld_separate = OxmlElement("w:fldChar")
    fld_separate.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_separate)
    hint = p.add_run("（请在 Word / WPS 中更新此目录）")
    set_run_font(hint, size=10, color=RGBColor(0x66, 0x66, 0x66))
    run2 = p.add_run()
    run2._r.append(fld_end)
    doc.add_paragraph()


def add_manual_toc(doc, entries):
    """静态目录列表，不依赖 Word 更新域也能浏览。"""
    add_para(doc, "快速目录", bold=True, size=12)
    for title in entries:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.left_indent = Cm(0.3)
        run = p.add_run(f"· {title}")
        set_run_font(run, size=10, color=RGBColor(0x33, 0x55, 0x88))
    doc.add_paragraph()


def new_doc(title: str, subtitle: str, toc_entries: list[str]) -> Document:
    doc = Document()
    style_doc(doc)
    t = doc.add_paragraph()
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = t.add_run(title)
    set_run_font(run, size=22, bold=True, color=RGBColor(0x1A, 0x1A, 0x2E))
    s = doc.add_paragraph()
    s.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = s.add_run(subtitle)
    set_run_font(run, size=11, color=RGBColor(0x55, 0x55, 0x55))
    meta = doc.add_paragraph()
    meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = meta.add_run("DeepSeek Harness（智能体框架）· 自定义中文文档 · custom_docs")
    set_run_font(run, size=9, color=RGBColor(0x88, 0x88, 0x88))
    doc.add_paragraph()
    add_manual_toc(doc, toc_entries)
    add_toc_field(doc)
    return doc


def save(doc: Document, path: Path):
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(path)
    print(f"wrote {path.relative_to(OUT)}")


# ---------------------------------------------------------------------------
# 模块数据（全中文说明；专有名词附中文释义）
# ---------------------------------------------------------------------------

MODULE_GROUPS = [
    {
        "file": "01-核心主干-core.docx",
        "title": "核心主干模块（core）",
        "zh_name": "核心主干",
        "path": "packages/core/",
        "role": "产品应用程序接口（API）主干：会话、系统提示词、工具、智能体服务与具体循环。",
        "ctx": "ctx.sessions / ctx.sessionData / ctx.systemPrompt / ctx.tools / ctx.agents / ctx.agentLoop",
        "packages": [
            ("agent", "智能体接口、活跃注册表与 agent/* 事件"),
            ("agent-loop", "实现智能体接口的默认驱动器（智能体循环）"),
            ("agent-default-model", "默认模型选择"),
            ("agent-tool-presentation", "工具结果的展示约定"),
            ("session", "会话事件定义与仅追加日志语义"),
            ("session-store", "内存中的会话存储"),
            ("session-data", "会话数据接缝（能力接缝）"),
            ("system-prompt", "提示词片段与工具模式（schema）组装"),
            ("tools", "作用域化工具注册表与带把关的执行流水线"),
            ("scope", "按智能体划分作用域的注册原语"),
        ],
        "features": [
            "持久会话历史与模型可见事实的日志化",
            "系统提示词与工具模式（schema）组装",
            "工具注册、作用域遮蔽与执行流水线（预执行 / 执行 / 后执行）",
            "轮次（turn）与步骤（step）生命周期",
            "智能体创建、恢复、分叉（fork）与关闭",
        ],
        "notes": "改动本模块前请先阅读仓库 docs/architecture.zh.md。智能体循环（agent-loop）的改动需同步更新架构文档。",
    },
    {
        "file": "02-大语言模型-llm.docx",
        "title": "大语言模型模块（llm）",
        "zh_name": "大语言模型",
        "path": "packages/llm/",
        "role": "大语言模型（LLM）能力系列：抽象服务 + 提供方适配器。",
        "ctx": "ctx.llm",
        "packages": [
            ("llm", "提供方无关的消息、内容块与流式分片词汇及适配器接缝"),
            ("llm-deepseek", "DeepSeek 提供方适配器"),
            ("llm-deepseek-api-key", "接口密钥认证"),
            ("llm-deepseek-account", "账号体系认证"),
            ("llm-pi-ai", "pi-ai 多提供方桥接"),
            ("llm-retry", "重试执行"),
            ("deepseek-llm-api-extensions", "DeepSeek 接口线扩展"),
        ],
        "features": [
            "流式请求与助手流事件",
            "提供方协议格式（wire format）翻译为统一词汇",
            "重试、计量与请求元数据",
            "通过在 ctx.llm 注册适配器扩展新模型提供方",
        ],
        "notes": "密钥通过环境变量 DEEPSEEK_API_KEY 或 Harness 主目录（home）下的 .env 提供，切勿提交到仓库。",
    },
    {
        "file": "03-会话持久化-session.docx",
        "title": "会话持久化模块（session / session-query）",
        "zh_name": "会话持久化与检索",
        "path": "packages/session/、packages/session-query/",
        "role": "持久会话数据平面与检索系列。",
        "ctx": "ctx.sessionProjections 等",
        "packages": [
            ("session-*", "持久化接缝、后端、格式迁移、投影、标题、检查点"),
            ("session-query", "逻辑语料库、有界读取、血缘、语义过滤"),
            ("session-query-sqlite", "SQLite 全文搜索后端"),
            ("session-log-export", "会话日志导出"),
            ("tool-session-list", "面向模型的会话列表工具"),
        ],
        "features": [
            "仅追加会话日志；模型可见即已记录",
            "版本命名的世代文件（generation），已提交路径不重命名、不覆盖、不删除",
            "相邻迁移包负责 vN → vN+1",
            "投影接缝折叠已提交事件供客户端视图使用",
            "全文搜索与 ZIP 导出",
        ],
        "notes": "SQLite 使用单调 SCHEMA_VERSION。破坏性外部可感知变更需同步升级指南。",
    },
    {
        "file": "04-执行与沙箱-shell-sandbox.docx",
        "title": "执行与沙箱模块（shell / subprocess / sandbox / terminal / ssh）",
        "zh_name": "命令执行与进程限制",
        "path": "packages/shell/、subprocess/、sandbox/、terminal/、ssh/、ptc-runtime/",
        "role": "命令执行、子进程、沙箱限制、持久终端与远端 POSIX 执行。",
        "ctx": "ctx.shell / ctx.subprocess / ctx.sandbox / ctx.terminals",
        "packages": [
            ("shell / bash-* / pwsh-*", "Bash / PowerShell 执行器接缝与本地／沙箱实现"),
            ("tool-bash / tool-pwsh", "面向模型的命令工具"),
            ("subprocess / subprocess-local", "共享子进程启动与进程树"),
            ("sandbox / sandbox-local", "进程限制接缝（bwrap / Landlock / Seatbelt）"),
            ("terminal / terminal-bash", "持久伪终端（PTY）会话"),
            ("ssh / fs-ssh / subprocess-ssh", "远端 POSIX 主机上的文件／进程／沙箱"),
            ("ptc-runtime", "可编程工具调用（PTC）执行运行时"),
        ],
        "features": [
            "前台命令与后台任务",
            "只读 / 工作区可写 / 完全访问等文件效果策略",
            "跨工具调用保持的交互式 shell",
            "把文件系统与子进程指向远端沙箱时，Bash、PTY、LSP 一并迁移",
        ],
        "notes": "扩展插件应依赖服务定义（Service Definition），绝不依赖具体提供方实现。",
    },
    {
        "file": "05-文件系统与技能-fs-skill.docx",
        "title": "文件系统与技能模块（fs / skill / lsp / document / attachment / spill）",
        "zh_name": "文件系统、技能与文档",
        "path": "packages/fs/、skill/、lsp/、document/、attachment/、spill/、deliverables/",
        "role": "受策略约束的文件访问、技能目录、语言服务器、Office 与附件。",
        "ctx": "ctx.fs 等",
        "packages": [
            ("fs / fs-local / fs-sandbox", "文件系统接缝与后端"),
            ("tool-fs / tool-fs-search", "读写与搜索工具"),
            ("skill / skill-filesystem", "技能（skill）目录与加载"),
            ("lsp / lsp-stdio / tool-lsp", "语言服务器协议导航"),
            ("office-kit / tool-document", "Office 渲染、转换与重算"),
            ("attachment*", "持久图片附件"),
            ("spill*", "超大工具结果外溢存储"),
            ("deliverables*", "轮次交付物与工作区改动记录"),
        ],
        "features": [
            "编辑前读取等观察策略",
            "按需加载可复用任务指令（技能）",
            "转到定义、查找引用等代码导航",
            "工具结果超限时外溢并返回取回指引",
        ],
        "notes": "能力接缝需同时设计服务定义、提供方与消费方三角色。",
    },
    {
        "file": "06-智能体协作-subagent-team.docx",
        "title": "智能体协作模块（subagent / team / jobs / workflow / goal / schedule）",
        "zh_name": "子智能体与协作",
        "path": "packages/subagent/、team/、jobs/、workflow/、goal/、schedule/、todo/、plan/、preset/、guard/",
        "role": "任务委派、团队协调、后台任务、工作流、目标与定时。",
        "ctx": "ctx.jobs / ctx.goals 等",
        "packages": [
            ("subagent*", "子智能体提供方注册与委托工具"),
            ("agent-team / tool-agent-team", "共享任务板与团队策略"),
            ("jobs / tool-jobs", "后台任务运行时"),
            ("workflow / workflow-ptc", "编排脚本与可编程工具调用引擎"),
            ("goal*", "同会话持久完成目标"),
            ("schedule*", "主机拥有的定时后续操作"),
            ("tool-todo", "会话级待办列表"),
            ("plan-mode", "计划模式：先设计后执行"),
            ("agent-preset*", "按会话组装智能体能力"),
            ("guard*", "重复调用提醒与工具超时"),
        ],
        "features": [
            "进程内新建／分叉子智能体，或委派到 ACP／Codex／Claude Code 等",
            "根会话开启团队后共享任务归属与依赖",
            "目标跨重启、恢复、分叉保持；/goal 人类命令不耗模型轮次",
            "RFC 5545 重复任务，主机重启后仍保留",
        ],
        "notes": "子智能体激活（Activation）拥有运行时树成员关系；血缘以数据表达，不通过作用域继承。",
    },
    {
        "file": "07-人机交互-interaction.docx",
        "title": "人机交互模块（interaction / feedback / identity / credentials / account / settings）",
        "zh_name": "人机协作与账号",
        "path": "packages/interaction/、feedback/、identity/、credentials/、account/、settings/、workspace/、storage/",
        "role": "批准、命令、提问、反馈、身份、凭据、账号与设置。",
        "ctx": "ctx.commands 等",
        "packages": [
            ("commands", "斜杠人类命令平面"),
            ("user-approval / permission-presets", "敏感操作批准与权限预设"),
            ("tool-ask-user / user-questions", "向用户提问"),
            ("action-cards", "操作卡片"),
            ("feedback*", "会话与消息级人类反馈（不到达模型）"),
            ("anonymous-user-id", "按 Harness 主目录的匿名身份"),
            ("credentials*", "凭据引用与本地存储"),
            ("deepseek-account*", "DeepSeek 账号登录"),
            ("settings", "由插件配置模式派生的设置表单"),
            ("workspace / storage*", "工作区实体与非会话存储"),
        ],
        "features": [
            "无需模型轮次即可分派的人类命令",
            "沙箱模式与审批行为可通过权限预设一并选择",
            "配置引用机密名字而非嵌入机密值",
            "命名有序的项目列表与会话分组",
        ],
        "notes": "自动化场景可通过 ACP（智能体客户端协议）走非交互路径。",
    },
    {
        "file": "08-Web界面-host-client.docx",
        "title": "Web 界面模块（host / client / api / typert / boot / bundle）",
        "zh_name": "Web 宿主与客户端",
        "path": "packages/host/、client/、api/、typert/、boot/、bundle/、shared-texture/",
        "role": "Web 图形界面宿主、浏览器半侧、远程业务前门（BFF）、类型图与启动组装。",
        "ctx": "ctx.remote 等",
        "packages": [
            ("host/*", "HTTP(S) 服务器、静态前端、目录选择、插件清单、产品遥测"),
            ("client/*", "浏览器壳、协议层、对话 UI、设置与批准界面"),
            ("api/*", "远程层与控制器：会话、工作区、终端、任务等"),
            ("typert/*", "类型图生成、产物加载与运行时注册表"),
            ("app-boot / cmdline / hmr", "配置解析、启动加载器、热更新"),
            ("plugin-manager / plugin-market", "插件管理与市场"),
            ("bundle/*", "可安装的 profile 补丁层：base、web-app、headless 等"),
            ("shared-texture", "主机到文档的共享纹理（GPU 帧）"),
        ],
        "features": [
            "Host / Client 隔离的 TypeScript 聚合工程",
            "通过 @Remote 声明可从浏览器调用的主机方法",
            "profile = 有序组合包 + 补丁；web / headless / sdk / acp 等模板",
            "插件管理器支持运行时安装外部插件",
        ],
        "notes": "受支持的 Node 应用只能通过具名 dsh profile 启动，禁止包 bin 或 SDK 参数逃逸绕过。",
    },
    {
        "file": "09-SDK与自动化-sdk-acp.docx",
        "title": "软件开发工具包与自动化模块（sdk / acp / mcp / extensions / connector）",
        "zh_name": "SDK、自动化与扩展",
        "path": "packages/sdk/、acp/、mcp/、extensions/、connector/、web/、browser-use/、computer-use/、compaction/、context/、telemetry/、experimental/",
        "role": "进程外 SDK、自动化协议、外部工具协议、第三方连接器与实验能力。",
        "ctx": "视具体包而定",
        "packages": [
            ("sdk client/server/protocol", "按换行分帧的 JSON-RPC 驱动完整运行时"),
            ("acp", "仅面向自动化的智能体客户端协议服务器"),
            ("mcp-*", "将外部模型上下文协议（MCP）工具接入为原生工具"),
            ("extensions / tool-cordis", "运行时自修改与 Cordis 检查"),
            ("connector/*", "钉钉、飞书、Notion、Linear 等第三方服务插件"),
            ("web / tool-web", "网页搜索与抓取"),
            ("browser-use / computer-use", "浏览器／桌面操作提供方注册"),
            ("compaction*", "上下文压缩与工具结果修剪"),
            ("context*", "工作区指令、时间上下文、引用等模型可见上下文"),
            ("telemetry / otel", "开放遥测（OTel）上报通道"),
            ("experimental/*", "评估中、无产品支持承诺的能力"),
        ],
        "features": [
            "TypeScript / Python SDK 默认启动 dsh --profile sdk",
            "ACP 支持创建／恢复会话、权限提示、取消，无需人类 UI",
            "MCP 管理器支持设置驱动的运行时编队",
            "长会话接近上下文上限时自动压缩历史",
        ],
        "notes": "实验性状态独立于是否可选安装；非实验包需有产品用途或显式分类。",
    },
    {
        "file": "10-应用与原生-apps-native.docx",
        "title": "应用与原生模块（apps / native / python / vendor）",
        "zh_name": "应用、原生与外围",
        "path": "apps/、native/、python/、vendor/、website/、scripts/",
        "role": "可交付应用、原生插件、Python SDK、供应商化 Cordis 与文档站。",
        "ctx": "—",
        "packages": [
            ("apps/web", "Web 应用资源与测试"),
            ("apps/desktop / desktop-host", "Electron 桌面应用与私有宿主"),
            ("apps/cli", "命令行入口相关"),
            ("native/", "node-addon-system 等原生源码"),
            ("python/", "Python SDK 与运行时 wheel"),
            ("vendor/", "钉扎的 Cordis 等源码副本"),
            ("website/", "VitePress 文档投影"),
            ("scripts/", "门禁、生成器与校验脚本"),
        ],
        "features": [
            "桌面应用在签名资源中携带精确匹配的生产运行时",
            "桌面拥有保留的 $DSH_HOME/profiles/desktop",
            "Python 运行时 wheel 打包普通 dsh CLI",
            "vendor 更新须按 vendor/README 同步流程并重跑测试与构建",
        ],
        "notes": "Desktop 与 npm CLI 共享产品数据，但包、启用选择与锁文件保持独立。",
    },
]


def write_overview():
    toc = [
        "1. 文档说明",
        "2. 产品简介",
        "3. 推荐阅读顺序",
        "4. 文档清单",
        "5. 术语速查",
        "6. 后续维护约定",
    ]
    doc = new_doc("DeepSeek Harness 中文文档总览", "自定义文档索引（custom_docs）", toc)

    add_heading(doc, "1. 文档说明", 1)
    add_para(
        doc,
        "本目录 custom_docs 存放面向团队内部阅读的全中文 Word 文档，与仓库官方 docs/（Markdown）相互独立。"
        "后续新增说明请一律写到本目录；各模块单独成文，避免单文件过长。",
    )
    add_para(doc, "每份 Word 文首含「快速目录」与可更新的 Word 目录域（右键 → 更新域）。", bold=True)

    add_heading(doc, "2. 产品简介", 1)
    add_para(
        doc,
        "DeepSeek Harness（简称 dsh，中文可称「DeepSeek 智能体框架」）是 DeepSeek AI 开发的开源智能体框架（agent harness）。"
        "它构建于「一切皆插件」架构之上，由 Cordis（可时空组合的插件框架）驱动。",
    )
    add_para(
        doc,
        "产品目前处于开发者预览阶段，公开应用程序接口（API）为预稳定状态，未来可能出现破坏兼容性的变更。运行前请阅读仓库 SAFETY.zh.md 安全说明。",
    )

    add_heading(doc, "3. 推荐阅读顺序", 1)
    add_bullets(
        doc,
        [
            "入门：00 总览术语 → 01 整体架构 → 04 Cordis 插件框架",
            "上手：02 部署与启动 → 07 插件与配置运维",
            "按场景：05 桌面应用／06 Python SDK／03 目录地图 → modules 对应模块",
        ],
    )

    add_heading(doc, "4. 文档清单", 1)
    add_table(
        doc,
        ["文件", "内容"],
        [
            ["00-文档总览与索引.docx", "本文件：索引、术语、维护约定"],
            ["01-整体架构.docx", "架构图、能力接缝、轮次流程、核心包"],
            ["02-部署与启动.docx", "环境、安装、构建、各 profile 启动方式"],
            ["03-仓库目录与功能点.docx", "顶层目录与 packages 分组功能地图"],
            ["04-Cordis插件框架.docx", "Cordis 核心概念、事件模式、Loader"],
            ["05-桌面应用.docx", "Electron 桌面结构、窗口退出、内置 CLI"],
            ["06-Python-SDK.docx", "Python SDK、内置运行时、启动约定"],
            ["07-插件与配置运维.docx", "组合包、补丁、热更新、排障"],
            ["modules/*.docx", "各模块：架构示意、包列表、流程与扩展提示"],
        ],
    )

    add_heading(doc, "5. 术语速查", 1)
    add_table(
        doc,
        ["英文／缩写", "中文释义"],
        [
            ["DeepSeek Harness / dsh", "DeepSeek 智能体框架"],
            ["Cordis", "Cordis 插件框架（可时空组合）"],
            ["profile", "配置档案／运行配置档（具名插件组装）"],
            ["bundle", "组合包（可安装的配置补丁层）"],
            ["plugin", "插件"],
            ["agent / agent loop", "智能体／智能体循环"],
            ["session", "会话"],
            ["turn / step", "轮次／步骤"],
            ["capability seam", "能力接缝（服务定义＋提供方＋消费方）"],
            ["Service Definition / Provider / Consumer", "服务定义／服务提供方／消费方"],
            ["LLM", "大语言模型"],
            ["SDK", "软件开发工具包"],
            ["ACP", "智能体客户端协议（Agent Client Protocol）"],
            ["MCP", "模型上下文协议（Model Context Protocol）"],
            ["BFF", "后端业务前门（Backend for Frontend）"],
            ["RPC / JSON-RPC", "远程过程调用／JSON 远程过程调用"],
            ["Host / Client", "宿主（服务端半侧）／客户端（浏览器半侧）"],
            ["sandbox", "沙箱（进程／文件效果限制）"],
            ["PTY", "伪终端"],
            ["HMR", "热模块替换／热更新"],
            ["PTC", "可编程工具调用（Programmable Tool Calling）"],
            ["OTel", "开放遥测（OpenTelemetry）"],
            ["LSP", "语言服务器协议"],
            ["skill", "技能（可复用任务指令）"],
            ["subagent", "子智能体"],
            ["Harness home / $DSH_HOME", "Harness 主目录"],
            ["patch / overlay", "补丁／叠加层"],
            ["waterfall event", "瀑布式事件（必须调用 next() 委托）"],
        ],
    )

    add_heading(doc, "6. 后续维护约定", 1)
    add_bullets(
        doc,
        [
            "所有自定义中文说明只写入 custom_docs/，不要与官方 docs 混写。",
            "一个主题／模块一个 Word 文件；大改时更新对应文件与本索引。",
            "专有英文名首次出现时附中文释义，其后可用简称。",
            "用 Word 或 WPS 打开后，对文首「目录」执行「更新域」以刷新页码。",
            "可用 scripts/generate_docs.py 重新生成（会覆盖同名文件，请先备份手工增补内容）。",
        ],
    )
    save(doc, OUT / "00-文档总览与索引.docx")


def write_architecture():
    toc = [
        "1. 设计总览",
        "2. 总体架构图",
        "3. 配置档案与组合包",
        "4. 核心包一览",
        "5. 事件与轮次流程",
        "6. 能力接缝",
        "7. 会话日志原则",
        "8. 扩展行为归属",
    ]
    doc = new_doc("DeepSeek Harness 整体架构", "架构图 · 核心包 · 轮次与能力接缝", toc)

    add_heading(doc, "1. 设计总览", 1)
    add_para(
        doc,
        "Cordis（插件框架）是 dsh 的底层：插件向共享上下文（Context）贡献服务、类型化事件与可逆副作用。"
        "产品每一部分都是插件——模型适配器、工具注册表、会话日志、智能体循环本身均可从配置替换。"
        "不存在需要打补丁的特权内核：扩展方式是把插件挂到其他插件旁边；注册是副作用，插件卸载时撤销。",
    )

    add_heading(doc, "2. 总体架构图", 1)
    add_para(doc, "下列为逻辑分层示意（文本架构图）：")
    add_code(
        doc,
        """
┌─────────────────────────────────────────────────────────────────┐
│  应用层 Application                                              │
│  Web UI · Desktop（Electron）· Headless · SDK · ACP              │
└───────────────────────────────┬─────────────────────────────────┘
                                │ 具名 profile 启动（dsh --profile）
┌───────────────────────────────▼─────────────────────────────────┐
│  组装层 Composition                                              │
│  组合包 bundle（base → web-app / headless / sdk-app / acp-app）   │
│  + cordis.patch.yml + home 补丁 + --patch 叠加层                 │
└───────────────────────────────┬─────────────────────────────────┘
                                │ Cordis Loader 挂载插件树
┌───────────────────────────────▼─────────────────────────────────┐
│  核心主干 Core                                                   │
│  会话 Session · 系统提示词 · 工具 Tools · 智能体 Agent            │
│  智能体循环 Agent Loop（轮次 turn / 步骤 step）                   │
└───────┬─────────────────┬─────────────────┬─────────────────────┘
        │                 │                 │
┌───────▼──────┐  ┌───────▼──────┐  ┌───────▼──────────────────────┐
│ 大语言模型 LLM│  │ 能力接缝 Seams│  │ 持久化 Persistence            │
│ 适配器注册表  │  │ 文件系统 FS   │  │ 会话日志 JSONL 世代           │
│ 流式请求      │  │ Shell／沙箱   │  │ 投影／检索／导出               │
│              │  │ 子智能体／MCP │  │ 设置／凭据／工作区             │
└──────────────┘  └──────────────┘  └────────────────────────────────┘
""".strip(),
    )
    add_para(doc, "桌面应用路径（简述）：")
    add_code(
        doc,
        """
Electron 窗口
  → Desktop Host（Electron Node）
    → 共享 CLI profile 运行器 + 完整 Web 应用
      → 打包 Web 资源；RPC／流由 Web 负责
      → Node IPC：启动注入、就绪、致命错误、关闭
""".strip(),
    )

    add_heading(doc, "3. 配置档案与组合包", 1)
    add_para(
        doc,
        "运行中的 dsh 是一棵在启动时按序叠加的插件树。"
        "配置档案（profile）存放在 Harness 主目录，列出叠放的组合包（bundle）、树外插件与用户 cordis.patch.yml。"
        "随附模板：web、headless、sdk、sdk-preset、sdk-minimal、acp。",
    )
    add_bullets(
        doc,
        [
            "dsh-base：web／headless／sdk／acp 的共享第一层（模型、工具、持久化、沙箱、设置、凭据、遥测）",
            "dsh-web-app：浏览器应用",
            "dsh-headless：无服务器的一次性运行器",
            "dsh-sdk-app：SDK 的 JSON-RPC 服务器",
            "dsh-acp-app：仅自动化的 ACP 服务器",
            "dsh-sdk-minimal：刻意例外，完整显式 SDK 树且不应用 dsh-base",
        ],
    )
    add_para(doc, "查看本机启动配置树：")
    add_code(doc, "dsh --profile web --dump-config")

    add_heading(doc, "4. 核心包一览", 1)
    add_table(
        doc,
        ["包", "职责", "上下文键"],
        [
            ["core/session 等", "会话事件、仅追加日志、会话数据接缝", "ctx.sessions / ctx.sessionData"],
            ["core/system-prompt", "提示词片段与工具模式组装", "ctx.systemPrompt"],
            ["core/tools", "作用域工具注册表与执行流水线", "ctx.tools"],
            ["core/agent", "智能体接口、注册表、agent/* 事件", "ctx.agents"],
            ["core/agent-loop", "默认驱动器（智能体循环）", "ctx.agentLoop"],
            ["core/scope", "按智能体划分作用域的注册原语", "库，无键"],
            ["llm/llm", "消息／流词汇与适配器接缝", "ctx.llm"],
        ],
    )

    add_heading(doc, "5. 事件与轮次流程", 1)
    add_para(doc, "事件分三域：")
    add_bullets(
        doc,
        [
            "会话事件：追加到日志并经 session/event 广播的持久事实（需跨重载保留时使用）",
            "智能体事件 agent/*：携带活跃智能体，用于观察或拦截进行中工作",
            "能力事件：向文件系统／工具／遥测等接缝附加策略与适配器，无需导入循环",
        ],
    )
    add_para(doc, "一个步骤（step）= 一次模型请求 + 其调用的工具；一个轮次（turn）= 零个或多个步骤。")
    add_code(
        doc,
        """
turn/start（轮次开始）
  领取下一步输入 + 一条排队消息
  快照模型选择；捕获 ToolStep；组装片段与工具模式
  → agent/pre-step；投影运行时上下文
       拒绝 | 接纳 enter(messages, …)
  step/start
  agent/request → prepareCall（准备调用）
  提交 system/message；追加 user/message
  派生并冻结模型历史
  流式调用 → llm/stream → agent/assistant-stream
  tool/call* → tools/pre-execute → execute → post-execute → tool/result*
  step/end
  （若仍欠请求或有新输入 → 下一步）
  → agent/turn-stopping
turn/end（轮次结束）
""".strip(),
    )
    add_para(
        doc,
        "瀑布式事件（waterfall：agent/pre-step、agent/request、llm/stream、tools/*）的监听器必须调用 next() 委托；"
        "否则会短路整条链。agent/turn-stopping 为串行事件，无 next()。",
    )

    add_heading(doc, "6. 能力接缝", 1)
    add_para(
        doc,
        "能力接缝（capability seam）是可替换能力，包含三角色：服务定义（Service Definition，持有 ctx.<key>）、"
        "服务提供方（Service Provider）、消费方（Consumer，常为面向模型的工具）。"
        "单一角色不是接缝；新增能力须三者一并设计。替换一个提供方即可改变整条产品路径"
        "（例如把文件系统与子进程指向远端沙箱，Bash／PTY／LSP 一并迁移）。",
    )

    add_heading(doc, "7. 会话日志原则", 1)
    add_bullets(
        doc,
        [
            "会话日志是模型所见上下文的来源；deriveMessages() 从中投影模型历史",
            "模型可见即已记录：每个模型请求必须能从日志重建；新增模型可见输入需要会话事件",
            "已提交世代路径永不重命名、替换或删除；相邻迁移包只负责一步版本升级",
        ],
    )

    add_heading(doc, "8. 扩展行为归属", 1)
    add_table(
        doc,
        ["目标", "机制"],
        [
            ["添加模型提供方", "在 ctx.llm 注册适配器"],
            ["添加面向模型的能力", "在 ctx.tools 注册；模式加入提示词组装"],
            ["添加 shell 执行", "注册 ctx.shell 后端（本地经 ctx.subprocess）"],
            ["限制子进程", "使用 ctx.sandbox 后端"],
            ["拦截请求／工具／轮次", "使用 agent/* 或 tools/* 事件"],
            ["添加 UI／编辑器集成", "驱动 ctx.agents 并从 session/event 渲染"],
            ["按智能体限定注册", "使用该智能体的 agent.ctx"],
        ],
    )
    add_para(doc, "Cordis 插件机制、事件模式与 Loader 细节见同目录《04-Cordis插件框架.docx》。")
    save(doc, OUT / "01-整体架构.docx")


def write_deploy():
    toc = [
        "1. 环境要求",
        "2. 从源码安装",
        "3. 环境变量与密钥",
        "4. 构建命令",
        "5. 启动方式一览",
        "6. Web 与桌面开发命令",
        "7. 通过 npm 直接运行",
        "8. 配置档案与补丁",
        "9. 生产／内网部署要点",
        "10. 常用检查命令",
        "11. 安全注意",
    ]
    doc = new_doc("DeepSeek Harness 部署与启动", "环境 · 构建 · profile 启动 · 开发命令", toc)

    add_heading(doc, "1. 环境要求", 1)
    add_bullets(
        doc,
        [
            "Node.js：^24.22.3 或 ≥26.13.1（需启用 TypeScript 类型剥离）",
            "pnpm：仓库固定 pnpm@11.28.5；建议 corepack enable",
            "Git ≥ 2.26",
            "可选：DEEPSEEK_API_KEY，用于 Web／headless／ACP 演示与真实接口端到端测试",
        ],
    )

    add_heading(doc, "2. 从源码安装", 1)
    add_code(
        doc,
        """git clone https://github.com/deepseek-ai/deepseek-harness.git
cd deepseek-harness
pnpm install
pnpm run build
pnpm dsh web""".strip(),
    )
    add_para(doc, "新克隆后可用 pnpm run typecheck 验证搭建完成（成功退出即表示就绪）。")

    add_heading(doc, "3. 环境变量与密钥", 1)
    add_code(
        doc,
        """DEEPSEEK_API_KEY=sk-...
DEEPSEEK_BASE_URL=https://...   # 可选，默认为公开接口""".strip(),
    )
    add_para(
        doc,
        "真实适配器与需密钥演示从环境变量或仓库根目录被 gitignore 的 .env 读取。"
        "切勿提交真实凭据。未设置密钥时，真实接口端到端套件会自动跳过。",
    )

    add_heading(doc, "4. 构建命令", 1)
    add_table(
        doc,
        ["命令", "用途"],
        [
            ["pnpm run build:artifacts", "产出运行产物（tsc + tsdown + Web 等）"],
            ["pnpm run build:check", "在已有产物上检查聚合测试／脚本类型"],
            ["pnpm run build", "产物 + 检查（并发调度）"],
            ["pnpm run typecheck", "仅类型检查（含 Typert 元数据生成）"],
            ["pnpm run clean", "清理构建输出与安全残留"],
        ],
    )
    add_para(doc, "日常迭代优先 build:artifacts；宣称完成前应在最新产物后跑 build:check，或直接 build。")

    add_heading(doc, "5. 启动方式一览", 1)
    add_para(doc, "受支持的 Node 应用必须通过具名 dsh 配置档案启动：")
    add_table(
        doc,
        ["配置档案", "说明", "示例"],
        [
            ["web", "Web 图形界面（默认 http://127.0.0.1:3080）", "pnpm dsh web"],
            ["headless", "无服务器一次性任务运行器", 'pnpm dsh --profile headless "任务"'],
            ["sdk", "软件开发工具包 JSON-RPC 服务器", "由 TS／Python SDK 拉起"],
            ["sdk-preset", "带热更新的 SDK 预设", "dsh --profile sdk-preset"],
            ["sdk-minimal", "独立极简 SDK 组合包", "dsh --profile sdk-minimal"],
            ["acp", "仅自动化的智能体客户端协议服务器", "dsh --profile acp"],
            ["desktop", "桌面应用保留档案（$DSH_HOME/profiles/desktop）", "pnpm run start:desktop"],
        ],
    )
    add_para(doc, "可编程工具调用（PTC）模式演示：")
    add_code(doc, 'pnpm run demo:ptc -- "summarize this workspace"')

    add_heading(doc, "6. Web 与桌面开发命令", 1)
    add_table(
        doc,
        ["命令", "行为"],
        [
            ["pnpm run start:web", "用已构建产物通过源码启动器提供 Web（同 pnpm dsh web）"],
            ["pnpm run dev:web", "先 build:artifacts，再启动，并在源码修改时重建客户端包"],
            ["pnpm run start:desktop", "启动已构建桌面产物"],
            ["pnpm run dev:desktop", "先构建再启动桌面"],
            ["make web / dev-web / desktop / …", "与上面对应的 Make 目标；ARGS='--no-open' 转发参数"],
        ],
    )
    add_para(doc, "Web 示例：pnpm run dev:web --no-open --port 3081；--skip-build 可复用现有产物树。")

    add_heading(doc, "7. 通过 npm 直接运行", 1)
    add_code(doc, "npx @deepseek-ai/dsh web")
    add_para(doc, "默认打开本机浏览器；SSH 场景只打印宿主机 URL。传入 --no-open 可仅运行服务器。")

    add_heading(doc, "8. 配置档案与补丁", 1)
    add_bullets(
        doc,
        [
            "层叠顺序：有序组合包 → profile 的 cordis.patch.yml → home 补丁 → --patch 叠加层",
            "补丁按 id 定位条目并替换整个 config，或插入新条目",
            "自定义插件组合 = 配置档案 + 有序补丁文件，而不是另一个可执行文件",
            "持久外部插件通过 dsh plugin 安装",
        ],
    )
    add_code(doc, "pnpm dsh web --patch path/to/overlay.yml")

    add_heading(doc, "9. 生产／内网部署要点", 1)
    add_bullets(
        doc,
        [
            "选定固定 Node／pnpm 版本与一次 build 产物；用 start:web／桌面安装包而非长期依赖 dev 监听",
            "密钥放入部署环境变量或 $DSH_HOME/.env，不要打进镜像层明文",
            "按场景选 profile：人对话用 web／desktop；批处理用 headless；集成用 sdk／acp",
            "沙箱策略与权限预设按安全基线配置（只读／工作区可写）；危险全开仅限隔离环境",
            "需要自定义模型基址时设置 DEEPSEEK_BASE_URL；企业代理走 util 出站策略相关配置",
            "桌面分发走签名安装包；细节见 05-桌面应用.docx 与 apps/desktop 文档",
            "插件与补丁运维见 07-插件与配置运维.docx",
        ],
    )

    add_heading(doc, "10. 常用检查命令", 1)
    add_table(
        doc,
        ["命令", "用途"],
        [
            ["pnpm run test", "单元测试"],
            ["pnpm run test:coverage", "CI 覆盖率门禁（packages 源码逐文件 100%）"],
            ["pnpm run test:e2e", "真实接口测试（无密钥则自跳过）"],
            ["pnpm run test:snapshot", "无密钥录制会话回放"],
            ["pnpm run lint", "静态检查"],
            ["pnpm run hygiene", "包入口与依赖卫生检查"],
            ["pnpm run doc-sync", "文档门禁"],
        ],
    )

    add_heading(doc, "11. 安全注意", 1)
    add_bullets(
        doc,
        [
            "智能体可执行命令与访问文件；请在可信环境运行并阅读 SAFETY.zh.md",
            "堆快照与致命错误报告可能含密钥与会话内容，仅保存在可信机器，勿贴到公开 Issue",
            "切勿提交 .env、凭据文件或签名密钥",
        ],
    )
    save(doc, OUT / "02-部署与启动.docx")


def write_repo_map():
    toc = [
        "1. 仓库顶层目录",
        "2. packages 包分组功能地图",
        "3. 应用与其它目录",
        "4. 包命名与约定要点",
    ]
    doc = new_doc("DeepSeek Harness 仓库目录与功能点", "顶层布局 · 包分组 · 约定", toc)

    add_heading(doc, "1. 仓库顶层目录", 1)
    add_table(
        doc,
        ["目录／文件", "功能"],
        [
            ["packages/", "按能力分组的 @deepseek-ai/dsh-* 工作区包"],
            ["apps/", "Web、Desktop、CLI 等可交付应用"],
            ["native/", "原生插件（node-addon-system）源码"],
            ["python/", "Python 软件开发工具包与运行时"],
            ["vendor/", "钉扎的 Cordis 等供应商源码"],
            ["docs/", "官方双语文档（Markdown）"],
            ["custom_docs/", "本自定义中文 Word 文档目录"],
            ["scripts/", "门禁、生成器与校验"],
            ["website/", "VitePress 文档站投影"],
            ["benchmarks/", "性能门禁"],
            ["snapshots/", "录制会话快照（会话驱动用例）"],
            [".agents/", "智能体工作流与决策笔记"],
            ["AGENTS.md", "面向编码智能体的仓库守则"],
        ],
    )

    add_heading(doc, "2. packages 包分组功能地图", 1)
    add_table(
        doc,
        ["分组", "中文职责"],
        [
            ["core/", "产品 API 主干：会话、提示词、工具、智能体与循环"],
            ["llm/", "大语言模型服务与提供方适配器"],
            ["session/ + session-query/", "持久会话与检索／导出"],
            ["shell/ subprocess/ sandbox/ terminal/ ssh/", "命令执行、子进程、沙箱、终端、远端"],
            ["fs/ skill/ lsp/ document/", "文件、技能、语言服务器、Office"],
            ["subagent/ team/ jobs/ workflow/", "委派、团队、后台任务、工作流"],
            ["goal/ schedule/ todo/ plan/ preset/ guard/", "目标、定时、待办、计划、预设、守卫"],
            ["interaction/ credentials/ account/ settings/", "人机协作、凭据、账号、设置"],
            ["host/ client/ api/ typert/ boot/ bundle/", "Web 宿主／客户端、远程层、启动与组合包"],
            ["sdk/ acp/ mcp/ extensions/ connector/", "SDK、自动化协议、MCP、扩展、第三方连接"],
            ["web/ browser-use/ computer-use/", "网页工具、浏览器操作、桌面操作"],
            ["compaction/ context/ telemetry/", "上下文压缩、请求上下文、遥测"],
            ["attachment/ spill/ deliverables/ storage/ workspace/", "附件、外溢、交付物、存储、工作区"],
            ["experimental/", "评估中能力（无产品支持承诺）"],
            ["test-support/ util/", "测试基础设施与零依赖工具"],
        ],
    )

    add_heading(doc, "3. 应用与其它目录", 1)
    add_bullets(
        doc,
        [
            "apps/web：Web 前端资源与浏览器测试",
            "apps/desktop：Electron 桌面壳与打包／签名相关",
            "apps/desktop-host：桌面私有宿主",
            "apps/cli：命令行相关应用面",
            "website：对外文档网站构建",
        ],
    )

    add_heading(doc, "4. 包命名与约定要点", 1)
    add_bullets(
        doc,
        [
            "包名：@deepseek-ai/dsh-<name>；一律 ESM（\"type\": \"module\"）",
            "注册是副作用：贡献经 ctx.effect()／ctx.on()；register() 返回释放器",
            "类型化事件用声明合并；会话事件默认必读，除非信封标 ignorable",
            "闭包联合以 assertNever 收尾；瀑布式监听器必须 next()",
            "跨边界不透明 id 使用品牌类型 Branded<B>",
            "公开 API 预稳定：破坏性变更需更新全部消费方并写升级指南",
        ],
    )
    save(doc, OUT / "03-仓库目录与功能点.docx")


# 模块补充：架构示意与典型流程（按文件名）
MODULE_EXTRAS = {
    "01-核心主干-core.docx": {
        "diagram": """
智能体 Agent（ctx.agents）
        │ 创建／恢复／分叉
        ▼
智能体循环 Agent Loop（ctx.agentLoop）
  轮次 turn → 步骤 step → 模型请求 + 工具
        │
   ┌────┼────────────┐
   ▼    ▼            ▼
会话日志  系统提示词   工具流水线
Session  systemPrompt  tools.execute
""".strip(),
        "flows": [
            "扩展插件依赖 dsh-agent（智能体约定），不要直接依赖可替换的 agent-loop 实现",
            "session 定义类型；session-store 提供 ctx.sessions 并持有仅追加日志",
            "工具呈现（presentation）可按智能体／预设选择，不影响执行语义",
            "部署默认模型由 agent-default-model 在会话尚未自选时写入",
        ],
    },
    "02-大语言模型-llm.docx": {
        "diagram": """
消费方（智能体循环）
        │ prepareCall / 流式请求
        ▼
ctx.llm（统一消息与流词汇）
        │
   ┌────┴──────────────┐
   ▼                   ▼
DeepSeek 适配器      pi-ai 等多提供方
+ 密钥／账号认证      + 重试 llm-retry
""".strip(),
        "flows": [
            "新增提供方：实现适配器并注册到 ctx.llm，把提供方线格式译为统一词汇",
            "密钥优先环境变量，其次本地凭据库／账号体系；勿写入会话日志明文",
            "流式分片经 llm/stream 瀑布事件，可被策略包装或短路",
        ],
    },
    "03-会话持久化-session.docx": {
        "diagram": """
写打开 open(write)
  → 校验当前逻辑事件
  → 编码并排他发布 session.vN.jsonl[.zstd]
  → 源世代文件保持不变

读打开／stat／list
  → 扫描目录，选数值最高规范世代
  → 必要时走相邻迁移链 Decode 到当前逻辑格式
""".strip(),
        "flows": [
            "模型可见 ⟺ 已记录：任何进模型的输入都要能从日志重建",
            "投影接缝折叠已提交事件，供 Web／导出等客户端视图",
            "session-query 与压缩（compaction）独立：检索看到的是与模型一致的历史投影",
        ],
    },
    "04-执行与沙箱-shell-sandbox.docx": {
        "diagram": """
面向模型的 bash／pwsh／terminal 工具
        │
        ▼
ctx.shell / ctx.terminals
        │ 包装 argv（沙箱策略）
        ▼
ctx.sandbox → ctx.subprocess → 本地或 SSH 提供方
""".strip(),
        "flows": [
            "每个组合恰好挂载一个 shell 执行器实现（本地或沙箱）",
            "文件效果策略：只读／工作区可写／完全访问",
            "SSH 家族把 fs／subprocess／sandbox 指到同一远端主机，Harness 留在本地",
        ],
    },
    "05-文件系统与技能-fs-skill.docx": {
        "diagram": """
tool-fs / tool-skill / tool-lsp / tool-document
        │
        ▼
ctx.fs · skill 目录 · LSP 接缝 · Office Kit
        │
   本地后端／沙箱后端／stdio 语言服务器
""".strip(),
        "flows": [
            "编辑前读取等观察策略由 fs-observation-policy 提供",
            "技能按需加载，避免把全部指令塞进系统提示词",
            "超大工具结果可 spill 外溢，返回定位与取回指引",
        ],
    },
    "06-智能体协作-subagent-team.docx": {
        "diagram": """
根会话 Root Session
  ├─ 子智能体（进程内新建／分叉／外部 ACP 等）
  ├─ Team 任务板（可选）
  ├─ jobs 后台任务
  ├─ goal 同会话目标 + Round 驱动
  └─ schedule 定时投递
""".strip(),
        "flows": [
            "子智能体激活拥有运行时树成员关系；血缘是数据，不是作用域继承",
            "Team 开启后共享任务归属；普通 subagent 工具仍负责消息与中断",
            "计划模式（plan）引导先设计后执行，不替代沙箱／审批限制",
        ],
    },
    "07-人机交互-interaction.docx": {
        "diagram": """
人类
  ├─ 斜杠命令 ctx.commands（不经模型）
  ├─ 批准／权限预设（沙箱 + 审批）
  ├─ ask-user 提问
  └─ 反馈／设置／账号登录
         │
         ▼
会话与凭据库（反馈不到达模型）
""".strip(),
        "flows": [
            "人类命令与面向模型的工具是两条平面，勿混用词汇",
            "凭据用名字引用；authorization 在需要时向人询问",
            "自动化可用 ACP 避开交互 UI，但仍需处理权限提示",
        ],
    },
    "08-Web界面-host-client.docx": {
        "diagram": """
浏览器 Client（packages/client）
  ↕ 类型化 Remote / 流 / 事件
Host Webserver（packages/host + api）
  ↕ Cordis 插件树
组合包 bundle：base + web-app
  ← app-boot 解析 profile 与补丁
""".strip(),
        "flows": [
            "Host／Client 分属两个 TypeScript 聚合工程，避免 Context 声明合并冲突",
            "业务方法用 @Remote 暴露；Typert 生成 Host-for-Client 声明",
            "HMR：base 默认可配置热更新；headless／sdk／acp 通常关闭",
        ],
    },
    "09-SDK与自动化-sdk-acp.docx": {
        "diagram": """
外部进程（TS／Python SDK 或 ACP 客户端）
        │ stdio · 换行分帧 JSON-RPC／ACP
        ▼
dsh --profile sdk | acp | sdk-minimal
        │
        ▼
完整或精简 Harness 运行时 + MCP／连接器（可选）
""".strip(),
        "flows": [
            "SDK 不创建开发者工程，只驱动已有 dsh 运行时",
            "Python 与 TypeScript 共用同一协议；须显式指定 Harness 主目录",
            "实验包可安装但无产品支持承诺；接入前看 experimental 状态说明",
        ],
    },
    "10-应用与原生-apps-native.docx": {
        "diagram": """
apps/web          → 浏览器 GUI 资源
apps/desktop      → Electron 壳 + 内置 runtime
apps/desktop-host → 桌面私有 Host
apps/cli          → dsh 命令行入口
python/           → SDK + 内置 dsh 运行时 wheel
native/           → 平台原生插件
vendor/           → 钉扎 Cordis 源码
""".strip(),
        "flows": [
            "桌面与 npm CLI 共享产品数据，包与锁文件独立",
            "vendor 更新必须走同步流程并重跑测试／构建",
            "website 是官方文档投影，custom_docs 是内部中文 Word 文档",
        ],
    },
}


def write_module(mod: dict):
    toc = [
        "1. 模块定位",
        "2. 路径与上下文",
        "3. 模块架构示意",
        "4. 包与职责",
        "5. 主要功能点",
        "6. 典型流程与约定",
        "7. 使用与扩展提示",
        "8. 相关文档",
    ]
    doc = new_doc(mod["title"], f"{mod['zh_name']} · 模块说明", toc)

    add_heading(doc, "1. 模块定位", 1)
    add_para(doc, mod["role"])

    add_heading(doc, "2. 路径与上下文", 1)
    add_table(
        doc,
        ["项", "内容"],
        [
            ["仓库路径", mod["path"]],
            ["中文名称", mod["zh_name"]],
            ["典型上下文键", mod["ctx"]],
        ],
    )

    extra = MODULE_EXTRAS.get(mod["file"], {})
    add_heading(doc, "3. 模块架构示意", 1)
    if extra.get("diagram"):
        add_code(doc, extra["diagram"])
    else:
        add_para(doc, "见仓库 packages 下对应分组 README.zh.md。")

    add_heading(doc, "4. 包与职责", 1)
    add_table(doc, ["包／子包", "职责（中文）"], list(mod["packages"]))

    add_heading(doc, "5. 主要功能点", 1)
    add_bullets(doc, mod["features"])

    add_heading(doc, "6. 典型流程与约定", 1)
    add_bullets(doc, extra.get("flows") or ["按配置档案挂载本模块相关组合包后即可使用。"])

    add_heading(doc, "7. 使用与扩展提示", 1)
    add_para(doc, mod["notes"])
    add_bullets(
        doc,
        [
            "优先通过配置档案与补丁组合能力，避免改智能体循环本身",
            "扩展插件依赖服务定义，不依赖具体提供方",
            "涉及模型可见输入时，必须写入会话事件以便日志重建",
            "公开行为变更时同步更新该组 README.zh.md 与相关快照／测试",
        ],
    )

    add_heading(doc, "8. 相关文档", 1)
    add_bullets(
        doc,
        [
            "仓库官方：docs/architecture.zh.md、packages/<组>/README.zh.md",
            "自定义：../01-整体架构.docx、../02-部署与启动.docx、../04-Cordis插件框架.docx",
            "术语：../00-文档总览与索引.docx",
        ],
    )
    save(doc, MODULES / mod["file"])


def write_cordis():
    toc = [
        "1. Cordis 是什么",
        "2. 五个核心概念",
        "3. 事件分发模式",
        "4. 瀑布式事件语义",
        "5. Loader 与配置",
        "6. 实践规则",
        "7. 与 dsh 的关系",
    ]
    doc = new_doc("Cordis 插件框架入门", "DeepSeek Harness 底层框架要点（中文）", toc)

    add_heading(doc, "1. Cordis 是什么", 1)
    add_para(
        doc,
        "Cordis 是 DeepSeek Harness 以 vendor（供应商钉扎源码）方式引入的插件框架。"
        "产品每一部分都是插件：模型适配器、工具注册表、会话日志、智能体循环均可配置替换。"
        "不存在特权内核；扩展方式是把插件挂到共享上下文旁边。",
    )

    add_heading(doc, "2. 五个核心概念", 1)
    add_bullets(
        doc,
        [
            "插件：实现 Service 的对象（函数插件或 Service 子类），生命周期由 Cordis 挂到当前上下文",
            "上下文 Context：服务容器；服务占据稳定的 ctx.<key>，他方按 key 查找而非导入具体实现",
            "inject 依赖：声明所需服务，就绪后才启动；加载顺序由依赖表达",
            "类型化事件：经声明合并注册事件名，再用 emit／waterfall／parallel／serial／bail 分发",
            "注册是可逆副作用：经 ctx.effect()／ctx.on() 安装，卸载与热更新时撤销",
        ],
    )

    add_heading(doc, "3. 事件分发模式", 1)
    add_table(
        doc,
        ["模式", "是否等待", "顺序", "返回值"],
        [
            ["emit（发射）", "否", "按注册顺序观察", "无"],
            ["waterfall（瀑布）", "否", "按注册顺序包装", "有（可短路）"],
            ["parallel（并行）", "是", "全部并行", "无"],
            ["serial（串行）", "是", "按注册顺序", "有"],
            ["bail（早停）", "否", "直到首个 bail 值", "有"],
        ],
    )

    add_heading(doc, "4. 瀑布式事件语义", 1)
    add_para(
        doc,
        "ctx.waterfall 是环绕中间件：监听器收到 (...args, next)。调用 next() 执行下游；"
        "不调用 next() 直接返回则短路。策略监听器可短路；仅观察的监听器必须委托。"
        "Harness 中 agent/pre-step、agent/request、llm/stream、tools/* 等属于此类。",
    )

    add_heading(doc, "5. Loader 与配置", 1)
    add_bullets(
        doc,
        [
            "cordis.yml 组装插件树；!!js（不是 !js）可在插件 config 与条目 disabled 下使用表达式",
            "其余元数据保持字面值；按环境选择插件时用 overlay（叠加层）",
            "profile 层叠：组合包 → profile 补丁 → home 补丁 → --patch",
        ],
    )

    add_heading(doc, "6. 实践规则", 1)
    add_bullets(
        doc,
        [
            "工具流水线事件属于 ctx.tools；模型流属于 ctx.llm；实时协调属于 ctx.agents",
            "拦截与策略优先用事件；直接能力调用优先用服务方法",
            "每个注册都要有释放器（disposer）；有序拆除时把相关工作放进同一 effect",
        ],
    )

    add_heading(doc, "7. 与 dsh 的关系", 1)
    add_code(
        doc,
        """
dsh CLI / Desktop / SDK
        │
        ▼
app-boot：加载 .env、解析 profile、叠补丁、启动 Loader
        │
        ▼
Cordis 插件树（一切皆插件）
        │
        ▼
共享 Context：sessions / tools / llm / agents / …
""".strip(),
    )
    save(doc, OUT / "04-Cordis插件框架.docx")


def write_desktop():
    toc = [
        "1. 桌面应用定位",
        "2. 启动与进程结构",
        "3. 开发与启动命令",
        "4. 窗口、托盘与退出",
        "5. 内置 CLI 与运行时",
        "6. 认证与端口",
        "7. 打包与更新要点",
        "8. 相关路径",
    ]
    doc = new_doc("桌面应用说明与部署", "Electron Desktop · 启动结构 · 运维要点", toc)

    add_heading(doc, "1. 桌面应用定位", 1)
    add_para(
        doc,
        "Desktop 是完整 dsh Web 应用外的 Electron 壳：在原生窗口中运行 Harness 工作区。"
        "它在签名资源中携带精确匹配的生产运行时，并拥有保留配置档案 $DSH_HOME/profiles/desktop。"
        "与 npm CLI 共享产品数据，但包、启用选择与锁文件相互独立。",
    )

    add_heading(doc, "2. 启动与进程结构", 1)
    add_code(
        doc,
        """
Electron 主进程
  → RunAsNode 子进程启动 Desktop Host
  → 共享 CLI profile runner + 完整 Web 应用
  → 窗口加载 dsh-app://app/ 打包 Web 入口
  → 等待 Host 启动注入后，在同一文档激活客户端插件
  → HTTP／WebSocket 转到已认证 Host；Node IPC 承载就绪与关闭
""".strip(),
    )

    add_heading(doc, "3. 开发与启动命令", 1)
    add_table(
        doc,
        ["命令", "说明"],
        [
            ["pnpm run build:artifacts", "准备含 Desktop 相关产物"],
            ["pnpm run start:desktop", "启动已构建桌面产物"],
            ["pnpm run dev:desktop", "先构建再启动"],
            ["make desktop / make dev-desktop", "Make 等价目标"],
        ],
    )

    add_heading(doc, "4. 窗口、托盘与退出", 1)
    add_bullets(
        doc,
        [
            "关闭主窗口通常隐藏而非退出：页面与 Host 继续，任务不中断",
            "Windows 常驻托盘；首次隐藏前需确认；macOS 经 Dock／再次启动恢复",
            "真正退出前 Host 查询运行中任务与已挂定时提醒；有则弹出确认",
        ],
    )

    add_heading(doc, "5. 内置 CLI 与运行时", 1)
    add_bullets(
        doc,
        [
            "「管理 dsh 命令…」可安装／修复／移除终端中的 dsh（复用 Desktop 运行时）",
            "macOS 默认链到 /usr/local/bin/dsh；Windows 写入当前用户 PATH",
            "内置 pnpm 位于 resources/runtime/...，包操作不要求系统 PATH 已有 pnpm",
        ],
    )

    add_heading(doc, "6. 认证与端口", 1)
    add_bullets(
        doc,
        [
            "每次启动 Host 生成随机凭据，经私有 IPC 交付；渲染进程只收启动数据",
            "默认监听系统分配端口，避免与 Web 的 3080 冲突；可用 patch 覆盖",
            "绑定 127.0.0.1；原生 Host 请求显式带 Desktop 凭据头",
        ],
    )

    add_heading(doc, "7. 打包与更新要点", 1)
    add_bullets(
        doc,
        [
            "打包／签名细节见 apps/desktop 与 windows-signing 文档",
            "安装更新会短暂处理本地埋点后锁定 API 并停止 Host",
            "卸载或更新前请结束仍在使用 Desktop 运行时的 CLI 命令",
        ],
    )

    add_heading(doc, "8. 相关路径", 1)
    add_bullets(
        doc,
        [
            "apps/desktop/ — 壳、菜单、打包",
            "apps/desktop-host/ — 私有 Host",
            "packages/bundle/web-app 等 — 实际 Web 能力组合",
            "自定义总览：02-部署与启动.docx",
        ],
    )
    save(doc, OUT / "05-桌面应用.docx")


def write_python_sdk():
    toc = [
        "1. 概述",
        "2. 包构成",
        "3. 启动约定",
        "4. 与 TypeScript SDK 的关系",
        "5. 典型用法要点",
        "6. 贡献者构建",
        "7. 相关文档",
    ]
    doc = new_doc("Python 软件开发工具包", "子进程驱动 Harness · JSON-RPC · 内置运行时", toc)

    add_heading(doc, "1. 概述", 1)
    add_para(
        doc,
        "Python SDK（软件开发工具包）通过子进程以 stdio、按行分隔的 JSON-RPC（JSON 远程过程调用）"
        "驱动 DeepSeek Harness。默认启动匹配的内置 dsh --profile sdk；也可选择 sdk-minimal 等档案。",
    )

    add_heading(doc, "2. 包构成", 1)
    add_table(
        doc,
        ["目录", "分发名", "职责"],
        [
            ["python/sdk", "deepseek-harness-sdk", "高层轮次 API 与低层 JSON-RPC 客户端"],
            ["python/sdk-runtime", "deepseek-harness-runtime-bin", "内置 dsh CLI 与原生伴随文件"],
        ],
    )

    add_heading(doc, "3. 启动约定", 1)
    add_bullets(
        doc,
        [
            "每次启动必须显式选择 Harness 主目录；Python 不会静默读取 ~/.dsh",
            "可通过参数选择其它 dsh 可执行文件或配置档案",
            "持久外部插件仍通过 dsh plugin 安装进所选 profile",
            "同一运行时也可打包 dsh web 前端产物供 CLI 单独使用",
        ],
    )

    add_heading(doc, "4. 与 TypeScript SDK 的关系", 1)
    add_para(
        doc,
        "packages/sdk 下的 protocol／client／server 与 Python 使用同一种协议。"
        "TypeScript 客户端同样用具名 profile 与有序补丁启动 dsh；两侧都不创建开发者工程。",
    )

    add_heading(doc, "5. 典型用法要点", 1)
    add_bullets(
        doc,
        [
            "打开会话、发送提示词、观察会话事件与智能体状态",
            "需要极简能力集时选 sdk-minimal（不叠 dsh-base）",
            "密钥与模型配置遵循与 CLI 相同的环境／凭据约定",
        ],
    )

    add_heading(doc, "6. 贡献者构建", 1)
    add_para(doc, "运行时产物构建、包验证与源码模式见 python/development.zh.md。仓库根目录另有 CI Python 工作流。")

    add_heading(doc, "7. 相关文档", 1)
    add_bullets(
        doc,
        [
            "python/README.zh.md、python/sdk/README.zh.md",
            "packages/sdk/README.zh.md、packages/bundle/sdk-app",
            "modules/09-SDK与自动化-sdk-acp.docx",
        ],
    )
    save(doc, OUT / "06-Python-SDK.docx")


def write_plugin_ops():
    toc = [
        "1. 插件与组合包",
        "2. 查看启动树",
        "3. 安装与管理",
        "4. 补丁与叠加层",
        "5. 热更新说明",
        "6. 常见故障",
    ]
    doc = new_doc("插件与配置档案运维", "plugin · bundle · patch · 排障", toc)

    add_heading(doc, "1. 插件与组合包", 1)
    add_para(
        doc,
        "组合包（bundle）是可安装的 patch 层；配置档案（profile）列出要叠放的组合包并保存用户补丁。"
        "树外插件通过插件管理器装进当前 profile。",
    )
    add_table(
        doc,
        ["组合包", "用途"],
        [
            ["dsh-base", "多数产品档案的共享核心"],
            ["dsh-web-app", "浏览器应用层"],
            ["dsh-headless", "一次性命令行任务"],
            ["dsh-sdk-app", "SDK JSON-RPC 服务"],
            ["dsh-acp-app", "ACP 自动化服务"],
            ["dsh-sdk-minimal", "独立极简 SDK 树"],
        ],
    )

    add_heading(doc, "2. 查看启动树", 1)
    add_code(doc, "dsh --profile web --dump-config")
    add_para(doc, "打印结果中的任一配置行都可用自己的补丁按 id 替换。")

    add_heading(doc, "3. 安装与管理", 1)
    add_bullets(
        doc,
        [
            "dsh plugin —— 管理当前 profile 的插件／组合包（与 Web 插件管理器同源操作）",
            "plugin-market 读取用户配置的插件索引，供发现页与工具使用",
            "Desktop 内置 CLI 管理其已初始化插件，与 npm 全局安装相互独立",
        ],
    )

    add_heading(doc, "4. 补丁与叠加层", 1)
    add_code(doc, "pnpm dsh web --patch ./my-overlay.yml")
    add_bullets(
        doc,
        [
            "层叠顺序：组合包 → profile cordis.patch.yml → home 补丁 → 命令行 --patch",
            "补丁替换整行 config 或插入新行；找不到 id 时记录警告且不应用该条",
            "误配置应尽早失败：自洽问题在加载时报错，勿静默跳过缺失引用",
        ],
    )

    add_heading(doc, "5. 热更新说明", 1)
    add_bullets(
        doc,
        [
            "base 默认可启用仅监视配置的 HMR（热更新）",
            "headless／sdk／acp 默认关闭；sdk-preset 可恢复；sdk-minimal 不含",
            "profile 补丁可覆盖这些默认",
        ],
    )

    add_heading(doc, "6. 常见故障", 1)
    add_table(
        doc,
        ["现象", "排查"],
        [
            ["启动失败信息指向某插件", "查 dump-config 中该行 config 与 inject 依赖是否就绪"],
            ["补丁未生效", "确认 id 拼写、层叠顺序、是否被后层覆盖"],
            ["无密钥导致模型调用失败", "检查 DEEPSEEK_API_KEY 或账号登录／凭据库"],
            ["端口占用（Web）", "换 --port，或确认 Desktop 使用系统分配端口"],
        ],
    )
    save(doc, OUT / "07-插件与配置运维.docx")


def write_readme_md():
    top = [
        ("00-文档总览与索引.docx", "索引、术语速查、维护约定"),
        ("01-整体架构.docx", "架构图、轮次、能力接缝"),
        ("02-部署与启动.docx", "安装、构建、profile 启动"),
        ("03-仓库目录与功能点.docx", "顶层目录与包分组地图"),
        ("04-Cordis插件框架.docx", "Cordis 核心概念与事件语义"),
        ("05-桌面应用.docx", "Electron 桌面结构与运维"),
        ("06-Python-SDK.docx", "Python SDK 与内置运行时"),
        ("07-插件与配置运维.docx", "plugin／bundle／patch／排障"),
    ]
    lines = [
        "# custom_docs — 自定义中文文档",
        "",
        "本目录存放团队自定义的**全中文 Word 文档**，与官方 `docs/` 分离。后续文档请都写在这里。",
        "",
        "## 如何查看目录",
        "",
        "用 Microsoft Word 或 WPS 打开任意 `.docx` 后，选中文首「目录」→ 右键 → **更新域**，即可生成带页码的目录。文首另有「快速目录」列表，不更新域也能浏览章节。",
        "",
        "## 文档列表",
        "",
        "| 文件 | 说明 |",
        "|---|---|",
    ]
    for name, desc in top:
        lines.append(f"| [{name}](./{name}) | {desc} |")
    lines += [
        "",
        "### 模块文档（modules/）",
        "",
        "| 文件 | 模块 |",
        "|---|---|",
    ]
    for m in MODULE_GROUPS:
        lines.append(f"| [modules/{m['file']}](./modules/{m['file']}) | {m['zh_name']} |")
    lines += [
        "",
        "## 推荐阅读顺序",
        "",
        "1. `00` 总览与术语 → `01` 架构 → `04` Cordis",
        "2. `02` 部署启动 → `07` 插件运维（按需 `05` 桌面 / `06` Python）",
        "3. `03` 目录地图 → `modules/*` 对应模块",
        "",
        "## 重新生成",
        "",
        "```sh",
        "python3 custom_docs/scripts/generate_docs.py",
        "```",
        "",
        "注意：重新生成会覆盖同名 Word 文件。若有手工增补，请先备份。",
        "",
    ]
    (OUT / "README.md").write_text("\n".join(lines), encoding="utf-8")
    print("wrote README.md")


def main():
    MODULES.mkdir(parents=True, exist_ok=True)
    write_overview()
    write_architecture()
    write_deploy()
    write_repo_map()
    write_cordis()
    write_desktop()
    write_python_sdk()
    write_plugin_ops()
    for mod in MODULE_GROUPS:
        write_module(mod)
    write_readme_md()
    print("done.")


if __name__ == "__main__":
    main()
