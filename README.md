# 端到端 UAT 管理平台（Phase 1 MVP — Python 版）

以純 Python（**FastAPI + `openpyxl` + 內建 `sqlite3`**）搭配零編譯前端打造，無需 Node.js 或 `node_modules`。聚焦第一階段核心痛點：**無損匯入現有 UAT Excel（支援多列步驟與縱向合併儲存格）→ 網頁集中執行測試與上載證據 → 無損匯出更新後的 `.xlsx` / `.xlsm`**。

---

## 本機執行方法

> 環境需求：Python 3.10+（本機已驗證於 Python 3.11.9，且所需套件已安裝完成）。

### 1. 公司電腦（僅有 Portable Python）快速啟動
不需安裝系統版 Python 或設定環境變數 `PATH`：
1. 下載或 clone 本專案資料夾。
2. 直接**雙擊 `start_uat.bat`**：
   - 首次啟動（或搬移了 Portable Python 位置）會自動彈出 **Portable Python 路徑選擇視窗**。
   - 點擊 **Browse...** 選擇你公司電腦上的 Portable `python.exe`（或從自動偵測清單快速選取）。
   - 點擊 **Test Python** 檢查版本與套件；若有缺少，可直接按 **Install Packages (pip)** 安裝。
   - 點擊 **Save & Launch**，路徑會儲存至本機 `python_location.json`（已列入 `.gitignore`），隨即自動啟動並開啟瀏覽器 **http://localhost:3100**。
3. 啟動後可在網頁頂部切換到 **「🐍 Python 路徑設定」** 頁面，隨時查看環境狀態、瀏覽更新 Portable Python 位置、補裝套件或設定本機 `dataDir`；亦可隨時雙擊 **`configure_python.bat`** 在啟動前更換路徑。

### 2. 命令列手動安裝與啟動（一般環境）
```powershell
git clone https://github.com/hugoSimon-glitch/uat-platform.git
cd uat-platform
py -m pip install -r requirements.txt
py app.py
```

（macOS / Linux 請將 `py` 改為 `python3`。）

啟動後於瀏覽器開啟：**http://localhost:3100**

### 3. 自動化驗證腳本（可選）
```powershell
py poc/test_lossless_excel.py   # Excel 無損多列＋合併格最小實驗 (PoC)
py tests/test_e2e.py            # 完整 API＋靜態資源＋併發衝突＋證據＋無損匯出驗證
```

---

## 核心功能（Phase 1）
1. **智慧無損 Excel 匯入**：自動偵測工作表、標題列與欄位對應，並即時預覽「多列步驟分組」（支援縱向合併儲存格、空白 Case ID 延續列與單列個案）；原檔二進位保存為母版。
2. **測試執行工作台**：支援關鍵字搜尋、狀態與模組篩選、逐步驟記錄實際結果與步驟狀態、`Ctrl+S` 快速存檔，並以樂觀鎖版本號（`409 VERSION_CONFLICT`）防止多人同時修改互相覆蓋。
3. **集中式證據管理**：支援拖放、選檔及 **`Ctrl+V` 直接貼上剪貼簿截圖**（PNG/JPG/WebP/GIF/PDF/TXT/LOG/CSV/JSON，單檔上限 15 MB），可關聯至特定步驟、行內編輯說明與燈箱放大檢視。
4. **無損匯出 `.xlsx` / `.xlsm`**：透過 `openpyxl` 載入原始母版並只精準回寫結果與證據清單，完整保留 Summary 公式頁（含開啟時自動重算 `fullCalcOnLoad`）、合併儲存格、表頭樣式、凍結窗格、下拉選單、未映射業務自訂欄，並支援 `.xlsm` 巨集保留（`keep_vba=True`）。

---

## 已知限制與未驗證項目
- **舊版 `.xls` 格式**：不支援 Excel 97-2003 二進位 `.xls`，匯入前請先另存為 `.xlsx`。
- **進階 Excel 物件**：`openpyxl` 對極複雜的 Pivot Table、內嵌圖表或 ActiveX 控制項可能有相容性邊界；`.xlsm` 雖啟用 `keep_vba=True`，建議正式交付前於桌面版 Excel 抽檢巨集。
- **原檔無 Evidence 欄時**：若原表未建立證據欄位且未對應，無損匯出不會擅自新增欄位以免破壞原表公式參考。
- **Google Drive 路徑提示**：若多人同時使用或資料量增大，可透過環境變數 `UAT_DATA_DIR` 將 SQLite 與檔案目錄指到本機 NTFS 磁碟（例如 `$env:UAT_DATA_DIR="C:\uat-data"; py app.py`）。
- **第二、三階段預留功能**：需求覆蓋率（RTM）、缺陷追蹤、帳號權限與合規簽核報告將於後續階段實作。
