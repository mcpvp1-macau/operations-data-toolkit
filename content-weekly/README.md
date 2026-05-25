# 官方账号 CSV 生成器

本工具是一个纯前端本地页面，入口是 `index.html`。目前包含两个相互独立的导出功能：

- 内容周报：上传全量运营数据，按发布时间范围导出客户周报 CSV。
- 粉丝日报：手动录入粉丝日期和粉丝数，导出客户粉丝日报 CSV。

所有 CSV 都会带 UTF-8 BOM，方便 Excel 直接打开中文。

## 文件结构

- `index.html`：页面结构。
- `styles.css`：页面样式。
- `app.js`：解析、映射、筛选、导出逻辑。
- `vendor/xlsx.full.min.js`：本地 SheetJS 解析库，用于读取 `.xlsx/.xls/.csv`。

## 内容周报

### 使用方式

1. 在“上传全量运营数据”处选择运营数据表。
2. 确认年份。全量表里的发布时间通常只有月日，年份会优先从文件名推断，也可以手动修改。
3. 选择开始日期、结束日期。
4. 默认 `ReportDate` 为结束日期 + 8 天，也可以取消勾选后手动修改。
5. 点击“导出 CSV”。

### 导出文件名

格式：

```text
Social_Data_Template_Content_OfficialAccount_Weekly_DOUYIN_YYYYMMDD.csv
```

`YYYYMMDD` 来自页面上的 `ReportDate`。

例如样例周报文件名：

```text
Social_Data_Template_Content_OfficialAccount_Weekly_DOUYIN_20260518.csv
```

对应 `ReportDate = 2026-05-18 = Excel serial 46160`。

### 周报表头

表头严格保持客户样例 26 列：

```text
Owner,Channel,Link,LandingPage,Model,AID,Campaign,Content,LaunchDate,ReportDate,ViewsPer24Hours,ViewsPer48Hours,ViewsPer7Days,ViewsBeforePromotion,ViewsAfterPromotion,EngagementsPer24Hours,EngagementsPer48Hours,EngagementsPer7Days,EngagementsBeforePromotion,EngagementsAfterPromotion,ImpressionsPer24Hours,ImpressionsPer48Hours,ImpressionsPer7Days,ImpressionsBeforePromotion,ImpressionsAfterPromotion,WeiboVideoViews
```

### 周报字段映射

| 客户字段 | 来源/规则 |
|---|---|
| `Owner` | 固定 `MB` |
| `Channel` | 固定 `Douyin` |
| `Link` | 当前全量表无来源，按业务确认留空 |
| `LandingPage` | 无来源，留空 |
| `Model` | 样例为空；当前无 Model 文件，留空 |
| `AID` | 无来源，留空 |
| `Campaign` | 页面输入值，默认 `2026品牌日常传播` |
| `Content` | 全量表 `发布内容`，删除换行并压成单行 |
| `LaunchDate` | 全量表 `发布时间` 转 Excel serial date |
| `ReportDate` | 页面 `ReportDate` 转 Excel serial date |
| `ViewsPer24Hours` | 全量表 `24h:播放量` |
| `ViewsPer48Hours` | 全量表 `48h:播放量` |
| `ViewsPer7Days` | 全量表 `7天:播放量` |
| `ViewsBeforePromotion` | 无加热开始实时播放量来源，留空 |
| `ViewsAfterPromotion` | 无加热结束实时播放量来源，留空 |
| `EngagementsPer24Hours` | 全量表 `24h:互动总量` |
| `EngagementsPer48Hours` | 全量表 `48h:互动总量` |
| `EngagementsPer7Days` | 全量表 `7天:互动总量` |
| `EngagementsBeforePromotion` | 无加热开始实时互动量来源，留空 |
| `EngagementsAfterPromotion` | 无加热结束实时互动量来源，留空 |
| `ImpressionsPer24Hours` | 样例为空且全量表无曝光来源，留空 |
| `ImpressionsPer48Hours` | 样例为空且全量表无曝光来源，留空 |
| `ImpressionsPer7Days` | 样例为空且全量表无曝光来源，留空 |
| `ImpressionsBeforePromotion` | 无来源，留空 |
| `ImpressionsAfterPromotion` | 无来源，留空 |
| `WeiboVideoViews` | 抖音周报不填，留空 |

### 周报样例复核结论

使用样例逻辑，`2026-05-04` 至 `2026-05-10` 的周报范围对应：

- 导出行数：6 条，与样例非空行数一致。
- `LaunchDate`：`2026-05-04 = 46146`、`2026-05-05 = 46147`、`2026-05-06 = 46148`、`2026-05-08 = 46150`、`2026-05-10 = 46152`。
- `ReportDate`：`2026-05-18 = 46160`，与样例一致。
- 文件名：`Social_Data_Template_Content_OfficialAccount_Weekly_DOUYIN_20260518.csv`，与样例一致。
- 表头顺序：与样例完全一致。
- 固定字段：`Owner=MB`、`Channel=Douyin`、`Campaign=2026品牌日常传播`，与样例一致。

注意：样例周报中的部分播放量、互动量与当前上传的全量表不是同一数据快照。工具按字段语义从“当前导入的全量表”取值，因此数值以导入表为准；映射逻辑、表头、日期序列号和文件名逻辑与样例保持一致。

## 粉丝日报

### 使用方式

1. 在“粉丝日报 CSV 生成器”里填写粉丝日期和粉丝数。
2. 点击“添加”。
3. 可重复添加多条。周一提交周五到周日数据时，添加三条即可。
4. 点击“导出日报”。
5. “重置”只清空粉丝日报区域，不影响内容周报。

### 日报表头

表头严格保持客户样例 4 列：

```text
Owner,Channel,ReportDate,Followers
```

### 日报字段映射

| 客户字段 | 来源/规则 |
|---|---|
| `Owner` | 固定 `MB` |
| `Channel` | 固定 `Douyin` |
| `ReportDate` | 手填粉丝日期转 Excel serial date |
| `Followers` | 手填粉丝数 |

### 日报文件名

格式：

```text
Social_Data_Template_Followers_OfficialAccount_Daily_DOUYIN_YYYYMMDD.csv
```

`YYYYMMDD` 不是行内 `ReportDate`，而是“最大粉丝日期 + 1 天”。

示例：

- 手填粉丝日期 `2026-05-19`
- 行内 `ReportDate = 46161`
- 文件名日期 `2026-05-20`
- 导出文件名：

```text
Social_Data_Template_Followers_OfficialAccount_Daily_DOUYIN_20260520.csv
```

周一提交周五到周日三天数据时：

- 添加周五、周六、周日三条粉丝日期。
- 文件名日期取周日 + 1，也就是周一。
- CSV 内每行的 `ReportDate` 仍然分别是各自粉丝日期。

## 维护说明

### 日期处理

- Excel serial date 使用 1899-12-30 为基准。
- 内容周报的 `LaunchDate` 来自全量表发布时间。
- 内容周报的 `ReportDate` 来自页面输入。
- 粉丝日报的 `ReportDate` 来自手填粉丝日期。
- 粉丝日报文件名日期来自最大粉丝日期 + 1。

### 修改字段映射

字段常量在 `app.js` 顶部：

- `TEMPLATE_HEADERS`：内容周报表头。
- `DAILY_HEADERS`：粉丝日报表头。
- `REQUIRED_SOURCE_HEADERS`：内容周报全量表必须具备的字段。
- `MAPPING_NOTES`：页面中展示的周报字段映射说明。

实际映射函数：

- `buildClientRow(source)`：内容周报每行的导出规则。
- `buildDailyRow(source)`：粉丝日报每行的导出规则。

### 添加新日报/周报类型

建议新增独立的 state、表头常量、构建函数和导出函数，不要复用已有导出状态，避免两个功能互相污染。

### 验证清单

改动后建议至少检查：

1. `node --check index/app.js` 语法通过。
2. 打开 `index.html` 无控制台错误。
3. 内容周报样例范围 `2026-05-04` 至 `2026-05-10` 可导出 6 条。
4. 内容周报文件名为 `Social_Data_Template_Content_OfficialAccount_Weekly_DOUYIN_20260518.csv`。
5. 粉丝日期 `2026-05-19`、粉丝数 `5594625` 可导出日报。
6. 粉丝日报文件名为 `Social_Data_Template_Followers_OfficialAccount_Daily_DOUYIN_20260520.csv`。
7. 粉丝日报重置不会清空内容周报区域。
