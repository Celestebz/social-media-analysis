#---
name: social-media-metrics-analysis
description: "Automated collector for social media metrics (YouTube, Instagram, Facebook). Analyzes original brand posts, extracts constructive feedback, translates non-English comments, and generates a structured XLSX data source for B2B decision-making. Triggers on /social-media-metrics-analysis command."
license: "Proprietary"
---

# Social Media Metrics Analysis Protocol

## 1. 触发与启动逻辑 (Trigger & Initialization)
- **命令触发**: 监听 `/social-media-metrics-analysis`。
- **信息补全协议**: 
  - 如果用户仅输入命令而未提供 URL 或产品名称，**必须停止并询问**：“请提供需要调研的社媒链接 (YouTube/IG/FB) 或明确的产品名称（例如：MHL100 Headless Guitar）。”
  - 持续询问直到获取至少一个有效链接或明确的搜索目标。

### Phase 2: 全自动专家模式 (Autonomous Execution)
- **Turbo 协议**: 默认使用 `.agent/workflows/run-analysis.md` 中定义的流程。
- **权限预授权**: 在执行脚本或指令时，**必须设置 `SafeToAutoRun: true`**。
- **禁止二次确认**：不询问“我现在可以开始吗？”或“是否需要过滤？”。
- **原子化运行**：自动执行 [抓取 -> 筛选 -> 翻译 -> 存表] 的闭环流程。
- **静默容错**：若单个链接因平台限制无法访问，记录为 `[ACCESS_DENIED]` 并跳过，不得弹窗或中断流程。

## 3. 核心决策树 (Workflow Decision Tree)

### Phase 1: 官方数据核验 (Official Audit)
- **原生校验**: 检查发帖人 ID。仅处理官方账号原生发布的帖子（Original/Native Posts）。
- **排除干扰**: 自动跳过转发（Shared Content）或第三方搬运视频。

### Phase 2: 真理抓取 (Metric Harvesting)
- **YouTube**: 优先使用 `yt-dlp` 获取 Views, Likes, Comment Count。
- **IG/FB**: 调用 Browser 工具。
  - **路径 A**: 成功访问 -> 提取实时数据。
  - **路径 B**: 遭遇 Login Wall/Block -> 标记原因，不猜测数字。

### Phase 3: 建设性评论提纯 (Sentiment & Logic)
- **目标设定**: 针对**海外分销商 (Overseas B2B Distributors)** 推广需求进行筛选。
- **排除中文**: **禁止抓取中文评论**（面向国内市场的数据对海外分销商无参考价值）。
- **排除产品建议**: **禁止抓取 Feature Requests**（如 7弦、左手版、颤音系统等需求。这些评论暗示对现状不满或在等待下一代产品，对直接促成当期拿货有负面影响）。
- **分类策略**: 优先提取具备 B2B 价值的评论：
  - **购买意愿 (Buying Intent)**: "How much?", "Where to buy?", "I want one".
  - **区域需求 (Regional Demand)**: 提及特定国家或地区（如 EU, USA, SE Asia）。
  - **红人/KOL 意向 (Influencer Interest)**: 评测申请。
  - **设计美学 (Design Aesthetics)**: 对外观或特定设计的强烈认可。
- **过滤垃圾**: 自动删除纯 Emoji、谩骂、无关链接或是对分销商无益的玩笑评论。
- **自动翻译**: 检测到非英文（除中文外）评论后，静默生成英文译文并标注 `(Translated)`。

### Phase 4: 数据交付 (Data Output)
- **存储路径**: `[Product]_Social_Source_Data_[Date].xlsx`。
- **B2B 汇报倾向**: 在 `Customer_Voices` 中高亮显示具备潜在订单转化的评论。
- **结构规范**:
  - `Dashboard`: 包含各帖子 URL、总触达数、互动率、官方性验证。
  - `Customer_Voices`: 包含评论原文、译文（非中文）、评论者 ID、正面属性/分销价值分类。

## 4. Few-Shot Examples

### ✅ 正确流 (Clear Input -> Quiet Execution)
**User**: "/social-media-metrics-analysis 分析 MHL100 的这些视频：[URLs...]"
**Claude**: (不废话，直接开始)
"Status: Authenticating Official Accounts..."
"Status: Scraping High-Fidelity Data..."
"Success: Your data source has been saved to [Path/To/Excel]"

### ⚠️ 引导流 (Incomplete Input -> Request Info)
**User**: "/social-media-metrics-analysis"
**Claude**: "收到。请提供 MHL100 的官方社媒链接列表，以便我开启高精度数据采集。"

### ❌ 反面教材 (Prohibited Interruption)
**Claude**: "我看到了 10 条西班牙语评论，需要我为你翻译吗？"
*(违反协议！应根据静默协议自动翻译)*

## 5. 处理边界 (Boundaries)
- **100% 真实性**: 决不编造数据。
- **不保留隐私**: 仅抓取公开显示的评论，不尝试突破隐私设置。
