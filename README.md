# BrandBridge（港橋智店）· 參賽項目工作區

> 「智賦香江」AI智能體應用大賽 · 開放賽道（學生組）｜截止 2027-01-03（團隊目標 1.2 提交）
> 項目：跨境品牌入港落地智能體（香港合規預審＋文化轉譯＋一鍵建站）
> 項目根目錄：`D:\desktop\lingnan\Overture\`

## 成員A（Ally）交付物狀態

| # | 交付物 | 位置 | 狀態 |
|---|---|---|---|
| 1 | 香港食飲合規規則表（12條×9欄） | `research/compliance/香港食飲合規規則表_v1.xlsx` ＋ `code/rule_engine_data/香港食飲合規規則表_v1.json` | ✅ v1.0 已完成（2026-12-24） |
| 2 | 港式轉譯語料庫（40組×8欄） | `research/corpus/港式轉譯語料庫_v1.xlsx`（數據源 `.csv`） | ✅ v1.0 已完成，待隊友補充至50組 |
| 3 | 10樣本壓力測試實測數據表 | `research/outputs/10樣本壓力測試_記錄模板.csv`（已建模板） | 🔄 12.25–12.26 填寫 |

## 目錄結構

```text
Overture/                        # D:\desktop\lingnan\Overture
├── sources/
│   ├── raw/                    # 原始材料（計劃書MD、參賽手冊PDF，只讀）
│   └── processed/              # 手冊全文提取（UTF-8文本）
├── research/
│   ├── compliance/             # 規則表Excel + 核對筆記（來源與原文依據）
│   ├── corpus/                 # 轉譯語料庫（xlsx + csv數據源）
│   └── outputs/                # 10樣本壓力測試記錄與統計
├── code/
│   ├── rule_engine_data/       # 給成員B接規則引擎的JSON（含引擎參數）
│   └── scripts/                # 生成Excel等輔助腳本
└── artifacts/                  # 大文件產物（不入庫）
```

## 給隊友的接口說明

- **成員B**：直接讀 `code/rule_engine_data/香港食飲合規規則表_v1.json`——每條規則含 `engine` 欄位（聲稱關鍵詞、閾值、運算符、觸發動作、致敏物詞庫），其餘中文欄位用於攔截彈窗展示（法條編號、原文依據、處理建議）。
- **成員C**：PPT素材見 `research/compliance/規則核對筆記.md` 第四節（海關執法統計、消委會投訴數據、CFS真實案例、2026年TDO諮詢動態）。

## 時間軸（12天衝刺，當前Day 3）

- Day 2（12.23）規則＋語料定稿 → **實際12.24完成（延後1天）**
- Day 3–5（12.24–12.26）10樣本壓力測試 → **剩餘主要工作**
- Day 6–7（12.27–12.28）配合B跑核心鏈路驗證規則表真實攔截效果
