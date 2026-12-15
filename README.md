# 學力檢測名冊檢核工具 (`saaa-roster-validator`)

[![CI](https://github.com/SAAA-ntcu/saaa-roster-validator/actions/workflows/ci.yml/badge.svg)](https://github.com/SAAA-ntcu/saaa-roster-validator/actions/workflows/ci.yml)
[![Deploy GitHub Pages](https://github.com/SAAA-ntcu/saaa-roster-validator/actions/workflows/pages.yml/badge.svg)](https://github.com/SAAA-ntcu/saaa-roster-validator/actions/workflows/pages.yml)
[![Release Cross-Platform](https://github.com/SAAA-ntcu/saaa-roster-validator/actions/workflows/release.yml/badge.svg)](https://github.com/SAAA-ntcu/saaa-roster-validator/actions/workflows/release.yml)

專為學力檢測作業設計的跨平台離線檢核工具（Electron + React + TypeScript + Tailwind CSS），支援 **Windows / macOS / Linux 桌面版**與 **純瀏覽器離線網頁版**，用於檢核**受測學生名冊**與**校管理者 Email 列表**，並提供**跨檔核對**、**依年級分割**與**多校檔案合併**。

> **100% 本機離線運算**：無論是桌面版或 GitHub Pages 網頁版，所有名冊資料與學生個人資料皆僅在您的裝置記憶體／背景執行緒內處理，**絕不會將任何檔案或個資上傳至網路伺服器**。

## 立即使用

| 使用方式 | 適用平台 / 格式 | 連結 |
| :--- | :--- | :--- |
| **🌐 網頁免安裝離線版** | 任何瀏覽器（Chrome / Edge / Safari / Firefox）免下載即用 | [**開啟 GitHub Pages 網頁版**](https://saaa-ntcu.github.io/saaa-roster-validator/) |
| **🪟 Windows 桌面版** | 免安裝可攜版 `win-portable.exe`（x64） | [**前往 Releases 下載**](https://github.com/SAAA-ntcu/saaa-roster-validator/releases/latest) |
| **🍎 macOS 桌面版** | Apple Silicon (`mac-arm64.dmg`) / Intel (`mac-x64.dmg`) | [**前往 Releases 下載**](https://github.com/SAAA-ntcu/saaa-roster-validator/releases/latest) |
| **🐧 Linux 桌面版** | 免安裝 `linux-x86_64.AppImage` | [**前往 Releases 下載**](https://github.com/SAAA-ntcu/saaa-roster-validator/releases/latest) |

> **首次開啟系統安全性提示（未購買商用簽章憑證之說明）**
> - **Windows**：若出現 Windows Defender SmartScreen「已保護您的電腦」，請點選 **「其他資訊」→「仍要執行」**。
> - **macOS**：若顯示「無法驗證開發者」，請前往 **「系統設定 → 隱私權與安全性 → 仍要打開」**，或於拖入「應用程式」後在終端機執行一次 `xattr -cr "/Applications/學力檢測名冊檢核工具.app"`。
> - **Linux**：下載後執行 `chmod +x saaa-roster-validator-*.AppImage` 即可直接啟動。
> - 可於每次 Releases 頁面比對 `SHA256SUMS.txt` 確認檔案完整性。

## 核心功能模式

1. **學生名冊檢核**：獨立檢核受測學生名冊（A–U 欄），支援單檔或多校批次掃描。
2. **校管理者 Email 檢核**：獨立檢核管理者名單（A–E 欄＋公務網域與學校名稱檢核），支援多校批次處理。
3. **名冊 ↔ Email 跨檔核對**：同時核對學生名冊與校管理者 Email（支援同檔雙工作表或分開兩份檔案），確認涵蓋度與學校對應一致性。
4. **依年級分割**：將混年級檔案（單檔或多檔）依年級（3–8 年級）切割輸出，保留結構並可自動排除隱藏列。
5. **多校檔案合併**：將多校分開的名冊檔案合併為依年級分檔或單一合併彙整檔，支援加註來源檔名與可選的校管理者 Email 去重合併。

## 四層檢核機制

- **Layer 0｜檔案結構與隱藏列**：檢查必要欄位標題、`.xls` 舊格式提示、空白工作表，並偵測 Excel 隱藏列（`row.hidden`）避免漏檢或誤匯入。
- **Layer 1｜格式與欄位清洗**：偵測前後空白、全形空白、隱形控制字元與換行符號；檢核性別、年級與身分標記代碼；自動識別小寫、全形或中文測驗科目（`C 國文`、`E 英文`、`M 數學`、`S 自然`、`Q 問卷`）並提供一鍵轉大寫修正。
- **Layer 2｜本地與領域規則查核**：
  - **臺灣縣市與鄉鎮區**：內建完整 22 縣市、368 鄉鎮市區對照（自動正規化 `台` / `臺`）。
  - **身分證與居留證校驗碼**：支援本國國民身分證、新版外來人口統一證號（`8`/`9`）與舊版居留證（`A`–`D`）之模 10 檢查碼及性別比對，並對護照樣式證號標記提醒。
  - **公務信箱網域與拼字**：收錄全臺 22 縣市教育網路／公務信箱網域（如 `st.tc.edu.tw`、`tc.edu.tw`、`apps.ntpc.edu.tw` 等），支援跨縣市誤填偵測與常見拼字錯誤（如 `.edu` 漏 `.tw`、`.edu.te`）。
  - **教育部學校代碼與名稱**：檢核學校代碼前導零遺失、學校名稱基本關鍵字（`國小`、`國民小學`、`國中`、`國民中學`、`附小`、`附中` 等），並可選載入教育部學校代碼表進行交叉比對。
- **Layer 3｜跨列、跨科與跨校邏輯**：檢查同校／同班座號重複與跨班延續、分校註記一致性、同學生跨科基本資料不一致與缺科、同科同證號重複、同班同姓名、在家教育學生（`U=1`）人工覆核提醒，以及資優（`O=1`）與特殊生（`P=1/2/3`）衝突偵測。

## 一鍵修正與匯出功能

- **一鍵修正中心**：支援學校代碼／座號前導零補回、測驗科目轉大寫、移除隱藏字元，以及「一鍵改選資優並刪除特殊生」。
- **標色退件匯出**：直接透過高效能 OpenXML 寫入器輸出 `.xlsx`，自動在錯誤／警告儲存格標色（紅／黃底），附加狀態說明欄並於首頁建立 `檢核總覽` 工作表。
- **檔案鎖定保護（桌面版）**：若目標檔案正被 Excel 開啟（`EBUSY`），提供友善中文提示或於批次／資料夾匯出時自動重新命名避免中斷。

## 開發與建置指令

```bash
# 安裝套件
npm install

# 啟動桌面版開發模式（Vite + Electron）
npm run dev

# 啟動純網頁版預覽（僅渲染層）
npx vite

# 型別檢查與單元測試
npm run typecheck
npm test

# 建置 Electron 與 Web 產物
npm run build

# 打包各平台桌面安裝檔
npm run dist:win     # Windows 可攜版 .exe
npm run dist:mac     # macOS Apple Silicon + Intel .dmg
npm run dist:linux   # Linux x64 .AppImage
```
