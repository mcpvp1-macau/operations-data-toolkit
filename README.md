# 运营数据工具合集

开发者：Jimmy Shen From Macau

这是一个本地工具合集，入口为：

```text
index.html
```

整合包内包含三个互相独立的工具：

| 工具 | 目录 | 入口 |
|---|---|---|
| 内容周报 CSV 生成器 | `content-weekly/` | `content-weekly/index.html` |
| 粉丝日报 CSV 生成器 | `followers-daily/` | `followers-daily/index.html` |
| 抖音作品数据转换工具 | `operations-data/` | `operations-data/index.html` |

三个工具分别在自己的子目录中运行，不共享页面状态，不互相读取输入数据。

## 1. 内容周报 CSV 生成器

### 用途

上传全量运营数据表，选择发布时间范围，导出客户内容周报 CSV。

### 使用方式

1. 打开 `content-weekly/index.html`。
2. 上传全量运营数据表。
3. 确认年份、Campaign、开始日期、结束日期。
4. 默认 `ReportDate` 为结束日期 + 8 天，可手动修改。
5. 点击“导出 CSV”。

### 导出文件名

```text
Social_Data_Template_Content_OfficialAccount_Weekly_DOUYIN_YYYYMMDD.csv
```

`YYYYMMDD` 来自页面上的 `ReportDate`。

### 表头

严格保持客户样例 26 列：

```text
Owner,Channel,Link,LandingPage,Model,AID,Campaign,Content,LaunchDate,ReportDate,ViewsPer24Hours,ViewsPer48Hours,ViewsPer7Days,ViewsBeforePromotion,ViewsAfterPromotion,EngagementsPer24Hours,EngagementsPer48Hours,EngagementsPer7Days,EngagementsBeforePromotion,EngagementsAfterPromotion,ImpressionsPer24Hours,ImpressionsPer48Hours,ImpressionsPer7Days,ImpressionsBeforePromotion,ImpressionsAfterPromotion,WeiboVideoViews
```

### 字段映射

| 客户字段 | 来源/规则 |
|---|---|
| `Owner` | 固定 `MB` |
| `Channel` | 固定 `Douyin` |
| `Link` | 当前全量表无来源，留空 |
| `LandingPage` | 无来源，留空 |
| `Model` | 样例为空，留空 |
| `AID` | 无来源，留空 |
| `Campaign` | 页面输入值，默认 `2026品牌日常传播` |
| `Content` | 全量表 `发布内容`，删除换行并压成单行 |
| `LaunchDate` | 全量表 `发布时间` 转 Excel serial date |
| `ReportDate` | 页面 `ReportDate` 转 Excel serial date |
| `ViewsPer24Hours` | 全量表 `24h:播放量` |
| `ViewsPer48Hours` | 全量表 `48h:播放量` |
| `ViewsPer7Days` | 全量表 `7天:播放量` |
| `EngagementsPer24Hours` | 全量表 `24h:互动总量` |
| `EngagementsPer48Hours` | 全量表 `48h:互动总量` |
| `EngagementsPer7Days` | 全量表 `7天:互动总量` |
| 推广前后、曝光、微博播放相关字段 | 无来源或样例为空，留空 |

### 样例复核

样例周报 `2026-05-04` 至 `2026-05-10`：

- 非空导出行数：6 条。
- `ReportDate`：`2026-05-18 = 46160`。
- 文件名：`Social_Data_Template_Content_OfficialAccount_Weekly_DOUYIN_20260518.csv`。
- 表头顺序与样例一致。

样例中的部分指标数值与当前全量表不是同一快照，工具按字段语义从当前导入表取值。

## 2. 粉丝日报 CSV 生成器

### 用途

手动填写粉丝日期和粉丝数，导出客户粉丝日报 CSV。支持一条或多条。

### 使用方式

1. 打开 `followers-daily/index.html`。
2. 填写粉丝日期和粉丝数。
3. 点击“添加”。
4. 需要多条时重复添加。
5. 点击“导出日报”。
6. “重置”只清空粉丝日报页面。

### 表头

```text
Owner,Channel,ReportDate,Followers
```

### 字段映射

| 客户字段 | 来源/规则 |
|---|---|
| `Owner` | 固定 `MB` |
| `Channel` | 固定 `Douyin` |
| `ReportDate` | 手填粉丝日期转 Excel serial date |
| `Followers` | 手填粉丝数 |

### 导出文件名

```text
Social_Data_Template_Followers_OfficialAccount_Daily_DOUYIN_YYYYMMDD.csv
```

`YYYYMMDD` 取“最大粉丝日期 + 1 天”。

示例：

- 粉丝日期：`2026-05-19`
- 行内 `ReportDate`：`46161`
- 文件名日期：`2026-05-20`
- 文件名：`Social_Data_Template_Followers_OfficialAccount_Daily_DOUYIN_20260520.csv`

周一提交周五到周日数据时，添加周五、周六、周日三条；文件名日期取周日 + 1，即周一。

## 3. 抖音作品数据转换工具

### 用途

将抖音后台导出的单条作品原始 Excel 数据，转换为最终统计表中 `K-AJ` 区间的数据。工具在本地浏览器运行，不上传文件到服务器。

支持上传：

- 单个作品的一组 Excel 文件。
- 多个作品文件夹，一次批量处理。

工具会自动识别文件内容，不依赖文件名。

### 输入文件要求

每个作品至少需要以下累计每小时趋势表：

- `播放量-累计-每小时趋势数据`
- `点赞量-累计-每小时趋势数据`
- `评论量-累计-每小时趋势数据`
- `分享量-累计-每小时趋势数据`
- `收藏量-累计-每小时趋势数据`
- `涨粉量-累计-每小时趋势数据`

视频作品还需要：

- `完播率-累计-每小时趋势数据`

如果上传的是 `新增-每小时`、`新增-每天`、`累计-每天` 或其他非累计每小时数据，工具会提示原始数据有误。为便于人工补录，仍允许复制或导出，缺失或有误字段保持为空。

### 发布时间识别

工具默认使用各趋势表第一条数据的小时作为发布时间小时。

例如趋势表第一行时间是：

```text
2026-05-01 10:00
```

则发布时间小时为：

```text
2026-05-01 10:00
```

页面上可以手动修改“发布时间小时”。修改后，所有 `24h`、`48h`、`7天` 字段会按新的时间重新计算。

### 计算逻辑

- `24h`：发布时间小时 + 24 小时。
- `48h`：发布时间小时 + 48 小时。
- `7天`：发布时间小时 + 168 小时。

工具要求趋势表中必须存在对应小时的数据。如果缺少目标小时，会报错。

播放、点赞、评论、分享、收藏、增粉类指标均直接取目标小时的累计值。

完播率只对视频作品输出；如果没有 `完播率-累计-每小时趋势数据`，完播率列留空。

### 公式列

以下字段属于最终表中的公式列，工具页面会预览，但导出时不作为手填值输出：

```text
24h:互动总量 = 24h:点赞量 + 24h:评论量 + 24h:分享量 + 24h:收藏量
48h:互动总量 = 48h:点赞量 + 48h:评论量 + 48h:分享量 + 48h:收藏量
7天:互动总量 = 7天:点赞量 + 7天:评论量 + 7天:分享量 + 7天:收藏量
7天互动率 = 7天:互动总量 / 7天:播放量
```

对应列：

- `P`：24h:互动总量
- `X`：48h:互动总量
- `AF`：7天:互动总量
- `AJ`：7天互动率

### 输出列说明

工具对应最终表 `K-AJ`：

| 列 | 字段 | 来源 |
|---|---|---|
| K | 24h:播放量 | 播放量累计趋势 |
| L | 24h:点赞量 | 点赞量累计趋势 |
| M | 24h:评论量 | 评论量累计趋势 |
| N | 24h:分享量 | 分享量累计趋势 |
| O | 24h:收藏量 | 收藏量累计趋势 |
| P | 24h:互动总量 | 公式列，导出留空 |
| Q | 24h:完播率 | 完播率累计趋势，视频才有 |
| R | 24h:增粉 | 涨粉量累计趋势 |
| S | 48h:播放量 | 播放量累计趋势 |
| T | 48h:点赞量 | 点赞量累计趋势 |
| U | 48h:评论量 | 评论量累计趋势 |
| V | 48h:分享量 | 分享量累计趋势 |
| W | 48h:收藏量 | 收藏量累计趋势 |
| X | 48h:互动总量 | 公式列，导出留空 |
| Y | 48h:完播率 | 完播率累计趋势，视频才有 |
| Z | 48h:增粉 | 涨粉量累计趋势 |
| AA | 7天:播放量 | 播放量累计趋势 |
| AB | 7天:点赞量 | 点赞量累计趋势 |
| AC | 7天:评论量 | 评论量累计趋势 |
| AD | 7天:分享量 | 分享量累计趋势 |
| AE | 7天:收藏量 | 收藏量累计趋势 |
| AF | 7天:互动总量 | 公式列，导出留空 |
| AG | 7天:完播率 | 完播率累计趋势，视频才有 |
| AH | 7天:增粉 | 涨粉量累计趋势 |
| AI | 7天:作品预约组件留资量 | 暂无来源，留空 |
| AJ | 7天互动率 | 公式列，导出留空 |

## 4. 维护说明

### 整合方式

本整合包只做简单入口整合：

- `content-weekly/` 来自原 `index/`，仅隐藏粉丝日报区域。
- `followers-daily/` 来自原 `index/`，仅隐藏内容周报区域。
- `operations-data/` 来自 `运营数据工具/index_副本/`。

原始目录未被修改。

### 内容周报/粉丝日报维护入口

两个 CSV 工具的核心逻辑在各自目录的 `app.js`：

- `TEMPLATE_HEADERS`：内容周报表头。
- `DAILY_HEADERS`：粉丝日报表头。
- `REQUIRED_SOURCE_HEADERS`：内容周报全量表必须具备的字段。
- `buildClientRow(source)`：内容周报每行导出规则。
- `buildDailyRow(source)`：粉丝日报每行导出规则。

### 运营数据转换工具维护入口

当前整合包使用已打包的 `operations-data/index.html`。其原说明中提到源码结构：

```text
src/converter.ts
src/App.tsx
src/main.tsx
src/styles.css
scripts/build-standalone.mjs
```

如后续要改计算逻辑，应回到运营数据工具源码修改并重新打包，再替换 `operations-data/`。

### 验证清单

交付前建议检查：

1. 打开 `index.html`，三个入口均可点击。
2. 内容周报入口只显示内容周报工具。
3. 粉丝日报入口只显示粉丝日报工具。
4. 抖音作品数据转换入口可正常打开。
5. `node --check content-weekly/app.js` 通过。
6. `node --check followers-daily/app.js` 通过。
7. 内容周报样例范围 `2026-05-04` 至 `2026-05-10` 可导出 6 条。
8. 粉丝日报 `2026-05-19 / 5594625` 可生成 `...20260520.csv`。
