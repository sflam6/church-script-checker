# 教會文稿審閱檢查工具（Church Script Checker）

專為使用 **LibreOffice Writer** 審閱教會劇本／文稿而設的檢查工具，支援 `.docx` 與 `.odt` 格式，提供：

1. **《和合本修訂版》（RCUV）經文核對**
   - 支援香港聖經公會線上聖經（`https://rcuv.hkbs.org.hk/`）查詢與本地快取（預設 `RCUV1` 神版，亦可切換 `--bible RCUV2` 上帝版）。
   - 自動辨識中／數字章節引用（如 `約 3:16`、`約三16`、`詩廿三1-3`、`約翰福音三章十六節`、`創1:1`），並與對應經文逐字比對。
   - 預設採 `assist` 模式（`--verse-mode assist`）：抓得到引文就自動比對標錯，抓不到明確引文格式時也會在批註附上 RCUV 原文供人工核對；可用 `--verse-mode strict` 改為只標錯。
2. **粵語用字／正字檢查（預設追蹤修訂＋保留批註）**
   - 針對香港粵語文稿常見錯別字（如 `佢地→佢哋`、`既→嘅`、`系→係`、`係/喺`、`左→咗`、`野→嘢`、`甘→咁`、`果→嗰`、`呢d→呢啲`、`傾計→傾偈`、`中意→鍾意` 等），允許書面語與口語混用。
   - 產出批註檔時預設會直接以**追蹤修訂（Track Changes）**套用建議改字，同時保留原本批註；若某處不適合修改，在 LibreOffice Writer／MS Word 按「拒絕變更」即可還原（亦可用 `--no-fix-cantonese` 關閉自動改字）。
   - 規則集中於 [cantonese_rules.json](data/cantonese_rules.json)，可隨時增刪自訂。
3. **中文全形標點檢查與自動修正**
   - 檢查中文句子內混用的半形標點（`, . ? ! : ; ( ) ""`）、多餘前置空格及未配對引號／括號，並自動略過經文節數冒號（`3:16`）、時間（`10:30`）與網址。
   - 加上 `--fix-punctuation` 可在輸出檔自動轉為全形標點。
4. **LibreOffice Writer 批註與追蹤修訂輸出**
   - 保留原檔排版與既有批註，另存為 `*-chked.docx` 或 `*-chked.odt`（`.docx` 會將批註精準框選到出錯字詞區段）。
   - 使用 `--fix-punctuation` 時，所有自動修正的全形標點皆以**追蹤修訂（Track Changes）**標示（刪除舊半形、插入新全形），在 LibreOffice Writer 中一目了然且可一鍵接受或拒絕。

## 使用方式

```bash
# 圖形介面版（Windows Word 同工專用：支援 .docx、固定 RCUV1 神版、自適應 4K 縮放，預設輸出 *-chked.docx；需安裝 customtkinter）
python3 gui.py

# 檢查單一檔案（輸出 劇本-approved.docx，帶 LibreOffice 批註）
python3 script_check.py 劇本.docx

# 同時自動修正全形標點，並為其餘問題加上批註
python3 script_check.py 劇本.docx --fix-punctuation

# 檢查 .odt 並使用上帝版（RCUV2）
python3 script_check.py 劇本.odt --bible RCUV2

# 批次檢查整個資料夾並輸出 Markdown 報告
python3 script_check.py ./scripts_folder --report ./report.md

# 離線模式（僅使用已快取經文）
python3 script_check.py 劇本.docx --offline
```

## 測試

```bash
python3 -m unittest discover -s tests -v
```
