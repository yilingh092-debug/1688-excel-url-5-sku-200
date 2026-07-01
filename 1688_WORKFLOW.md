# 1688 以图搜 SKU 匹配流程复用说明

本文档用于复用本次 1688 以图搜、价格筛选、Excel 输出流程。以后遇到相同结构的 Excel 文件时，Codex 应优先读取本文档并按这里的规则继续执行，不需要用户重新说明流程。

## 本次使用的 Skill / 能力

- `spreadsheets:Spreadsheets`：读取、重建、格式化 `.xlsx` 文件，嵌入主图，删除/保留指定列，导出最终 Excel。
- `github:github`：用于检查当前目录是否为 Git 仓库、判断是否能提交并上传到 GitHub。
- 本地脚本能力：使用 Python / Node.js 执行 1688 以图搜、文本兜底搜索、价格/运费抓取、最低价选择、最终表格清理。

## 输入文件要求

默认输入文件为一份商品 Excel，工作表名为 `Data`，至少需要包含以下列：

- `排名`
- `主图`
- `详情页地址`
- `售价`
- `重量`
- `SKU`
- `标题`
- `类目`

其中 `主图` 必须是可下载的原始图片 URL；本次明确要求使用原始 Excel 主图 URL 下载图片，再进行 1688 以图搜。

## 本次完成的结果

最终文件保存到桌面：

`/Users/katiahuang/Desktop/Seerfar-Product20260628_200_1688_matches.xlsx`

最终表格保留 200 条 SKU、200 张主图，当前保留列为：

1. `排名`
2. `主图`
3. `详情页地址`
4. `售价`
5. `重量`
6. `SKU`
7. `1688链接1`
8. `匹配依据`
9. `抓取状态`
10. `货号`

已按用户后续要求删除这些列：

- 空白的 `1688链接2-5`
- 空白的 `相似度2-5`
- `AA / 筛选依据`
- `原始标题`
- `原始类目`
- `1688搜索词`
- `相似度1`
- `运费`
- `1688价格`
- `1688总价`
- `低于售价70%`

## 处理逻辑

### 1. 主图下载

从原始 Excel 的 `主图` 列读取图片 URL，下载到：

`work/1688_match/batch_images/`

图片命名规则：

`rank{排名}_sku{SKU}.jpg`

如果图片是 WebP 等格式，转换为 JPEG 后再用于搜索。

### 2. 1688 以图搜

脚本：

`work/1688_match/run_image_search_batch.py`

核心逻辑：

- 读取原始 Excel 的 SKU、标题、类目、详情页、主图。
- 下载主图。
- 调用 1688 以图搜接口。
- 每个 SKU 最多保留 5 个候选链接。
- 使用类目/标题关键词过滤候选结果。
- 写入：
  - `work/1688_match/image_search_matches.json`
  - `work/1688_match/matches.json`

### 3. 文本搜索兜底

脚本：

`work/1688_match/run_text_search_fallback.mjs`

使用场景：

- 以图搜没有达标结果。
- 1688 返回候选不足。
- 图片搜索被拦截或结果为空。

核心逻辑：

- 根据原始标题和类目生成中文关键词。
- 调用 1688 mtop 搜索接口。
- 每个 SKU 最多保留 5 个文本搜索候选链接。
- 将结果补写到 `matches.json`。

### 4. 生成含 5 个候选链接的初版 Excel

脚本：

`work/1688_match/build_1688_workbook.mjs`

核心逻辑：

- 读取商品 Excel 和 `matches.json`。
- 生成每个 SKU 的 1688 候选链接。
- 嵌入主图。
- 格式化表格。
- 输出初版 Excel。

### 5. 查询候选链接价格和商家运费

脚本：

`work/1688_match/select_lowest_1688_offer.mjs`

核心逻辑：

- 读取每个 SKU 的 5 个 1688 候选链接。
- 提取 offerId。
- 优先调用：

`mtop.1688.wosc.queryOfferSkuSelectorModel`

- 如果可解析，则读取：
  - 商品价格
  - 商家运费
  - 总价 = 商品价格 + 商家运费
- 写入：

`work/1688_match/offer_prices.json`

本次遇到的限制：

- 1688 部分详情页触发 `rgv587` / `cloud_ip_bl` / `punish` 风控。
- 因此并非所有链接都能抓到价格和运费。

### 6. 选择最低总价链接

脚本：

`work/1688_match/apply_lowest_offer_to_workbook.mjs`

选择规则：

- 对每个 SKU 的最多 5 个候选链接，计算：

`总价 = 1688出售价格 + 商家运费`

- 选择总价最低的链接。
- 删除其他 4 个链接。
- 如果没有任何候选能解析价格，则保留原第 1 个链接。

货号规则：

- 如果抓到价格和运费：

`H--运费+1688链接价格=(运费+1688链接价格)`

示例：

`H--6.00+59.99=(65.99)`

- 如果未抓到价格：

`H--价格未抓到`

低价判断规则：

`1688总价 < 售价 * 70%`

满足则标记 `是`，否则标记 `否`。后续用户要求删除该标记列，所以最终版不保留此列。

### 7. 最终清理列并保存桌面文件

脚本：

`work/1688_match/clean_workbook_columns.mjs`

核心逻辑：

- 从桌面已有结果文件读取数据。
- 按最终需要保留的列重建工作簿。
- 重新从本地缓存图片嵌入主图，避免删除列后图片错位。
- 覆盖保存到桌面。

最终保留列：

`排名, 主图, 详情页地址, 售价, 重量, SKU, 1688链接1, 匹配依据, 抓取状态, 货号`

## 后续相同文件的执行顺序

新设备或新目录使用时，先准备：

- Node.js
- Python 3
- Codex 的 spreadsheet/artifact-tool 运行环境
- 可访问 1688 的网络环境
- 原始商品 Excel
- 1688 以图搜 crawler 依赖，路径需要在脚本里更新或放到同样位置

推荐执行顺序：

```bash
python3 work/1688_match/run_image_search_batch.py --limit 5
python3 work/1688_match/run_image_search_batch.py --limit 200
node work/1688_match/run_text_search_fallback.mjs
node work/1688_match/build_1688_workbook.mjs
node work/1688_match/select_lowest_1688_offer.mjs
node work/1688_match/apply_lowest_offer_to_workbook.mjs
node work/1688_match/clean_workbook_columns.mjs
```

如果已经完成搜索和最低价筛选，只需要重新整理列：

```bash
node work/1688_match/clean_workbook_columns.mjs
```

## 给未来 Codex 的固定执行要求

当用户提供同结构 Excel 并要求继续做 1688 查找时，直接按以下要求执行：

1. 使用原始 Excel 的 `主图` URL 下载图片，不使用截图或复制图片。
2. 先试跑前 5 个 SKU，确认图片下载、1688 搜索、表格输出都正常。
3. 通过后全量处理 200 条。
4. 每个 SKU 先取最多 5 个 1688 候选链接。
5. 查询每个候选链接的价格和商家运费。
6. 用 `价格 + 商家运费` 选择最低总价链接。
7. 删除其他候选链接。
8. 货号按 `H--运费+1688链接价格=(运费+1688链接价格)` 生成。
9. 若抓不到价格，则保留原第 1 个链接，货号填 `H--价格未抓到`。
10. 最终文件保存到桌面。
11. 最终版只保留用户确认后的列，主图必须保留。

## 可移植性说明

本目录里的脚本目前包含部分本机绝对路径，例如：

- `/Users/katiahuang/Downloads/Seerfar-Product20260628_200.xlsx`
- `/Users/katiahuang/Desktop/Seerfar-Product20260628_200_1688_matches.xlsx`
- `/Users/katiahuang/Documents/Codex/2026-06-29/1/work/github-tools/1688_image_search_crawler`

在其他设备使用时，需要把这些路径改成新设备的实际路径，或保持同样目录结构。最稳妥方式是把本项目上传到 GitHub 后，在其他设备 clone 仓库，并按本文档更新输入 Excel 路径和输出桌面路径。

## GitHub 上传状态

当前目录最初不是 Git 仓库。本次已创建本文档；如果当前机器存在 GitHub 远程仓库和登录凭据，可直接提交并推送。若没有远程仓库，需要先指定或创建 GitHub 仓库，再执行上传。
