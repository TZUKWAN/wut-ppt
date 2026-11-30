# 武汉理工大学行政汇报 PPT 图标使用规范与语义映射库

> 本文件是 wut-ppt 技能图标使用的**唯一权威依据**。引擎（PPT Master v6.7.3）内置 12,027 个图标、5 个库，导出时自动把 `<use data-icon>` 展开为**原生 DrawingML 矢量形状**（可编辑、可换色、不糊）。技能旧设计稿中"不使用图标库"的默认约定自本规范生效起**以本文件为准**。
>
> 本表所有图标名均已逐一在引擎库中核实存在（2026-11 校验）。

---

## 一、图标库选型（每个 Deck 锁定一个主库）

| 库 | 风格 | 数量 | 行政适用性 |
|---|---|---|---|
| `tabler-outline`（**默认主库**） | 线性描边 | 5,138 | 覆盖最全（目标/算力/AI/师生/增长等核心语义仅此库齐备），配 `stroke-width=3` 粗描边解决投影发虚问题，**首选** |
| `tabler-filled` | 圆润面性 | 1,055 | 备选：缺 target/server/robot/route/trending-up 等高频对象，仅当 deck 明确要圆润厚重风时用 |
| `chunk-filled` | 粗块剪影 | 641 | 重量级封面/KPI 可用，正文不用 |
| `phosphor-duotone` | 双色分层 | 1,518 | 风格难统一，不用 |
| `simple-icons` | 真实品牌 Logo | 3,675 | **例外库**：仅在需要真实品牌标识时用（OpenCSG、DeepSeek、GitHub 等），不占主库配额 |

**硬规则**：一个 Deck 只锁定一个主库；同页绝不混用两个风格库（`simple-icons` 除外）。主库与描边宽度写入 `spec_lock.md`：
```text
## icons
- library: tabler-outline
- stroke_width: 3
```

## 二、图标只允许出现在 5 个点缀位（克制是行政美德）

| 位置 | 尺寸 | 用法 |
|---|---|---|
| 面板/卡片标题左侧 | 28–32px | 板块语义识别锚点 |
| KPI 数字卡 | 36–48px | 强化数据记忆点 |
| 列表项前缀（替代"·"） | 18–22px | 条目化节奏感 |
| 流程节点 | 36–48px | 流程语义分段 |
| 归属/标签小徽章 | 16–20px | 场景归类提示 |

**禁止**：图标墙、图标当背景装饰、与板块语义无关的图标、正文段落中间插图、图标替代数据图表。

**硬性上限**：每页图标 ≤ 8 个；每页图标颜色 ≤ 2 种；全稿图标风格统一（同库同描边宽度）。

## 三、颜色铁律

`fill` 只允许使用技能调色板（与 `check_deck.py` 一致）：

- 主蓝 `#00469A` / 深蓝 `#003371` / 层次蓝 `#2E6DC4` —— 标题图标、KPI 图标默认色
- 金黄 `#FBC540` / 深金 `#9A7300` —— 强调、荣誉、成果类图标
- 白 `#FFFFFF` —— 深色面板内图标
- 灰 `#595959` —— 辅助说明类图标

`<use data-icon>` 上**必须写 `fill="#HEX"`**，禁 `stroke`、禁 `fill="none"`；主库 `tabler-outline` 统一写 `stroke-width="3"`（投影场景必须 3，屏幕近看可用 2，全稿只取一个值）。

## 四、语义 → 图标对象映射表（照表取用，禁止现搜现猜）

> 引擎图标按"可画出的物体"命名，不按抽象概念命名——"创新"搜不到，要取 `bulb`/`rocket`。以下对象名已全部在 `tabler-outline` 主库中核实存在；**全稿同一语义固定用同一图标**。

| 行政语义 | 首选对象 | 备选对象 |
|---|---|---|
| 安全合规 / 风险防控 | `shield-check` | `shield-half`、`shield` |
| 数据不出校 / 保密 | `lock` | `shield-lock` |
| 算力 / GPU / 服务器 | `server-2` | `cpu`、`database` |
| 数据资源 / 数据库 | `database` | `cloud-data-connection`、`server-bolt` |
| 运维保障 | `settings` | `tool`、`adjustments` |
| 监控 / 态势感知 | `radar-2` | `eye`、`device-cctv`、`zoom-scan` |
| 目标 / 对标 | `target` | `target-arrow` |
| 成果 / 荣誉 / 成效 | `trophy` | `award`、`medal`、`rosette-discount-check` |
| 创新 / 创意 | `bulb` | `rocket` |
| 生态 / 社区 / 师生 | `users-group` | `users` |
| 教学 / 课程 / 育人 | `book-2` | `school`、`certificate` |
| 实训 / 工作坊 / 培训 | `presentation` | `chalkboard` |
| 预算 / 经费 / 资金 | `coin` | `coin-yuan`、`cash-banknote`、`wallet` |
| 审计 / 账本 / 穿透计量 | `calculator` | `file-invoice`、`report-money`、`file-analytics` |
| 流程 / 推进 / 路径 | `route` | `timeline` |
| 闭环 / 循环 / 飞轮 | `refresh` | `rotate` |
| 计划 / 排期 / 里程碑 | `calendar-time` | `calendar-event`、`calendar` |
| 时间 / 常态化 | `clock` | `history` |
| 任务 / 清单 / 核验 | `list-check` | `clipboard-check`、`checkbox` |
| 考核 / 责任制 / 督导 | `clipboard-list` | `zoom-check` |
| 文档 / 交付物 / 源码 | `file-description` | `files`、`file-code` |
| 智能体 / AI / 大模型 | `robot` | `brain`、`message-chatbot` |
| 工作台 / IDE / 开发 | `code` | `terminal-2` |
| 组件 / 插件 / 能力市场 | `puzzle` | `package`、`components` |
| 网关 / API / 路由 | `api` | `plug-connected`、`switch-horizontal` |
| 分享 / 复用 / 一键克隆 | `share-3` | `copy`、`git-fork` |
| 增长 / 提升 / 增效 | `trending-up` | `chart-bar`、`chart-line` |
| 漏斗 / 筛选 / 达标路径 | `chart-funnel` | `chart-dots` |
| 协同 / 联动 / 一体化 | `link` | `affiliate` |
| 层级 / 分层架构 | `stack-2` | `stack-3`、`sitemap`、`hierarchy-3` |
| 政策 / 文件依据 | `file-text` | `gavel`、`building-bank` |
| 党委 / 组织领导 | `flag-3` | `flag-star` |
| 组织 / 院系 / 架构 | `sitemap` | `hierarchy-3` |
| 预警 / 提示 / 注意 | `alert-triangle` | `bell`、`alert-circle` |
| 国际化 / 开源 / 全球 | `world` | `globe`、`brand-github` |
| 手册 / 指南 / 标准 | `book` | `notebook` |
| 试点 / 实验 / 沙箱 | `flask-2` | `test-pipe-2` |
| 运行 / 健康度 / 指标 | `gauge` | `dashboard` |
| 数据看板 / 驾驶舱 | `layout-dashboard` | `dashboard` |
| 能量 / 动力 / 加速 | `bolt` | `engine` |
| 身份 / 实名 / 认证 | `id` | `id-badge-2` |
| 方向 / 指引 / 导航 | `compass` | `directions` |
| 通信 / 消息 / 通知 | `message-2` | `bell-ringing` |
| 星标 / 重点 / 亮点 | `star` | `sparkles` |
| 生命体征 / 活力 | `heartbeat` | `medical-cross` |

**取词硬规则**：
1. 上表对象已核实存在，直接用；确需表外对象时，先在主库内核实：
   ```bash
   rg --files .engine/ppt-master/templates/icons/tabler-outline -g '*shield*'
   ```
2. 表外对象核实不存在 → 在同主库内换最近备选，**绝不允许为此换库**；
3. 连续两个语义都取不到 → 放弃图标，用语义明确的色块/编号代替，禁止硬凑无关图标；
4. 真实品牌（OpenCSG、DeepSeek、华为等）→ `simple-icons/<brand>`，如 `simple-icons/github`。

## 五、SVG 引用语法（唯一合法写法）

```xml
<use data-icon="tabler-outline/shield-check" x="100" y="200" width="32" height="32" fill="#00469A" stroke-width="3"/>
```

- `data-icon` = `<主库>/<对象名>`（全小写，区分大小写，必须已同步进项目 `icons/`）；
- `x/y` 为左上角坐标；`width/height` 16–64px（1280 宽画布）；
- 尺寸按画布等比：标题图标 28–32、KPI 36–48、列表前缀 18–22、流程节点 36–48；
- 浅色面板内用深色图标（`#00469A`/`#003371`），深色面板内用白/金图标（`#FFFFFF`/`#FBC540`），保证对比度。

## 六、项目级工作流（规划 → 同步 → 引用 → 检查）

1. **规划**：写 design_spec 时为每页列出图标清单（位置＋语义＋对象名＋尺寸），写入该页 `#### Slide NN` 块的 `- **Icons**: ...` 字段；
2. **同步**：把选定图标拷进项目 `icons/`（缺失即报错，提前拦截）：
   ```bash
   python scripts/wut_svg.py icons 项目目录 tabler-outline/shield-check tabler-outline/trophy
   ```
3. **引用**：SVG 里写 `<use data-icon>` 占位符，导出时引擎自动展开为原生形状；
4. **检查**：`wut_svg.py check` 自动执行图标质检（每页数量、混库、尺寸、调色板色值、描边宽度）。

## 七、质检红线（check 自动拦截）

| 规则 | 级别 |
|---|---|
| 单页图标 > 8 个 | 错误（拦截导出） |
| 同页混用两个风格库（除 simple-icons） | 错误 |
| 图标 `fill` 在调色板外 | 警告 |
| 图标尺寸 <16px 或 >64px | 警告 |
| 全稿出现 ≥2 个主库 | 警告 |
| `tabler-outline` 未写 `stroke-width` 或值 ∉ {1.5, 2, 3} | 警告 |
| 引用了未同步进项目 icons/ 的图标 | 导出阶段引擎直接报错 |
