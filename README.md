# PowerPoint 增益集

給 PowerPoint 2016 以上（Windows，32／64 位元）使用的報告工具。安裝後會自動載入，開任何簡報都能用。

**[下載最新版 ZIP](https://github.com/LienHC/PowerPoint-Add-in/releases/latest/download/PowerPoint-Add-in.zip)**

## 功能

按鈕在「常用」分頁最右邊的「報告工具」，滑鼠移到圖示上會顯示說明。

| 功能 | 用法 |
|---|---|
| 取代圖片 | 複製新圖片 → 選取舊圖 → 按下。沿用舊圖的位置、大小、圖層、旋轉和動畫。在圖片上按右鍵也有 |
| 整份批次換圖 | 選一個資料夾，整份簡報的圖依檔名（不管副檔名）換成新版，位置、圖層、動畫和裁切都沿用。用「批次匯入圖片」放進來的圖會自動記住檔名；舊簡報第一次先用「記住圖片檔名」對應 |
| 調暗／恢復圖片 | 把選取的圖片調暗，沒選就整頁一起調暗。換上的新圖是正常亮度，還暗著的就是沒換到的。再按一次恢復 |
| 批次匯入圖片 | 一次選多張，依檔名順序排成格狀（一頁最多 12 張）或一頁一張 |
| 統一大小並對齊 | 選取多張圖片，以第一張選取的大小為準排整齊 |
| 統一裁切 | 裁好一張，和其他圖一起選取後按下，其他圖照同樣比例裁切 |
| 複製／貼上位置與大小 | 讓不同頁的圖放在完全相同的位置 |
| 藍底白字、紅底白字 | 套用到選取的文字框、圖形或表格儲存格，文字置中，上下留白相同 |
| 藍、黑、紅色外框 | 幫選取的圖片加上 3 點粗的外框，可以一次選多張，再按一次移除。之後取代圖片時外框會沿用 |
| 自動整理頁數 | 整份簡報的頁碼照實際順序重編，位置和樣式以第一個有頁碼的頁面為準，手動輸入的頁碼也會換掉。封面不加頁碼 |
| 全部字型統一 | 整份簡報的中文、英數各統一成一種字型，預設用最常出現的；先選取一個文字框就以它的字型為準。大小、顏色和特殊符號不變 |
| 交件前檢查 | 列出哪幾頁有還暗著的圖、空白文字框、超出頁面的物件、隱藏的投影片或註解。只檢查，不修改 |

圖片比例不同時一律不變形，會等比例縮放並置中。支援 EMF、WMF、PNG、JPG、BMP、GIF、TIF，不支援 SVG。

## 安裝

下載 ZIP 並完整解壓縮，安裝前請先關閉 PowerPoint。三種方式擇一，都不需要系統管理員權限。

**1. 執行檔**：執行 `PowerPoint-Add-in-Setup.exe`。再執行一次可以更新或移除。

**2. 批次檔**：執行 `install.bat`（要和 `PowerPoint-Add-in.ppam` 在同一個資料夾）。移除用 `uninstall.bat`。

**3. 手動安裝**（電腦會擋執行檔時使用）
1. 檔案如果是下載來的，先在 `PowerPoint-Add-in.ppam` 上按右鍵 →「內容」→ 勾選「解除封鎖」→「確定」。
2. 在檔案總管的網址列輸入 `%APPDATA%\Microsoft\AddIns`，把 `.ppam` 複製進去。
3. 開啟 PowerPoint，到「檔案 → 選項 → 增益集」，下方「管理」選「PowerPoint 增益集」，按「執行」。
4. 按「新增」，選剛才的檔案。出現巨集提示時選擇啟用，確認清單裡已打勾，再按「關閉」。

公司政策完全停用巨集的電腦，三種方式都無法使用。

## 製作

需要 Windows 和 PowerPoint，並在製作的電腦上暫時開啟「信任存取 VBA 專案物件模型」（製作完請關閉）。

```powershell
powershell -ExecutionPolicy Bypass -File build\make-icons.ps1
powershell -ExecutionPolicy Bypass -File build\build.ps1
powershell -ExecutionPolicy Bypass -File build\build-setup.ps1
powershell -ExecutionPolicy Bypass -File build\package.ps1
```

- `src/`：VBA 原始碼、功能區定義和圖示
- `installer/`：安裝程式、批次檔和安裝說明
- `dist/`：製作出來的檔案（不進版本控制，放在 Release）
