# Chrome 線上應用程式商店上架資料

適用版本：1.8.4。上傳檔案：`dist/Highlight-Keeper-1.8.4.zip`。

簡短說明取自 `_locales/zh_TW/messages.json` 與 `_locales/en/messages.json` 的 `description`，後台無法直接修改。上傳檔要包含 `_locales` 資料夾，後台才會出現「英文」與「中文（台灣）」兩種語言，再切換語言分別填寫說明、截圖與影片。其他語言的使用者會看到英文。

## 詳細說明（繁體中文）

```text
讀到有感覺的句子？劃下來，想法直接寫在旁邊。
下次打開同一篇文章，它們都還在原位等你。

🖍️ 選字就能劃線，用顏色分類
💬 心得變成頁邊小卡，連回原文
📌 便條隨手貼，可以拖曳、釘選、收合
🤖 AI 幫你抓脈絡、名詞和重點（選用）
🔍 一次搜尋所有文章、劃線和標籤
🌙 支援深色模式

🔒 免註冊，筆記預設只存在你的瀏覽器。
只有使用翻譯、AI、分享連結或 GitHub 備份時，才會傳送相關資料。

⌨️ 選好文字，按 Ctrl+Shift+H（Mac 用 Command）就能開始！
```

## 詳細說明（英文）

```text
Found a line worth keeping? Highlight it and jot your thoughts right beside it.
Come back later, and it's all still there.

🖍️ Select text to highlight it, sorted by color
💬 See your notes as cards in the margin, linked to the text
📌 Add sticky notes you can drag, pin and collapse
🤖 Let AI pull out the context, terms and key points (optional)
🔍 Search every article, highlight and tag at once
🌙 Dark mode included

🔒 No account needed. Notes stay in your browser by default.
Data is sent only when you use translation, AI, share links or GitHub backup.

⌨️ Select some text, press Ctrl+Shift+H (Command on Mac), and you're off!
```

## 螢幕截圖

商店最多放 5 張，依下列順序上傳。都是 1280×800，沒有透明通道。

1. `docs/images/margin-notes.png`：頁邊註記
2. `docs/images/reading-desk.png`：閱讀工作桌
3. `docs/images/ai-guide.png`：AI 導讀
4. `docs/images/library.png`：收藏總覽
5. `docs/images/tags.png`：標籤整理

英文版使用 `docs/images/en/` 裡的同名檔案。

- 通用資產與英文頁：英文版
- 繁體中文頁的在地化資產：中文版

`hover-note.png` 與第 1 張的內容相近，因此不放。

## 宣傳圖塊

所有語言共用，用 `node scripts/promo.mjs` 重新產生。

- 小型（440×280）：`docs/images/promo/small-440x280.png`
- 跑馬燈（1400×560）：`docs/images/promo/marquee-1400x560.png`

## 介紹影片

- 中文：`docs/video/highlight-keeper-zh.mp4`
- 英文：`docs/video/highlight-keeper-en.mp4`

商店只接受 YouTube 網址。先把影片上傳到 YouTube，再把網址填入對應語言的「宣傳影片」。

## 隱私權分頁

隱私權政策網址：`https://github.com/Chrouos/Highlight_Keeper/blob/main/PRIVACY.md`

### 單一用途

```text
在網頁上劃線並撰寫筆記，協助使用者閱讀、整理與回顧文章。
```

### 權限理由

| 權限 | 理由 |
| --- | --- |
| `storage` | 在本機儲存劃線、筆記、標籤與設定。 |
| `unlimitedStorage` | 使用者可能長期累積大量文章的劃線與筆記，會超過一般的本機容量限制。 |
| `activeTab` | 使用者點擊擴充功能圖示或使用快捷鍵時，在目前分頁開啟閱讀工作桌與劃線功能。 |
| `scripting` | 安裝或更新前已開啟的網頁還沒有標註功能。側邊欄連線時，用它載入擴充功能內附的程式與樣式，不執行遠端程式碼。 |
| `clipboardRead` | 使用者按下「套用回覆」且輸入框是空的時，讀取剪貼簿中的 AI 回覆。 |
| `clipboardWrite` | 使用者按下複製按鈕時，將 Prompt、筆記或分享連結寫入剪貼簿。 |
| `sidePanel` | 在側邊欄顯示本頁劃線、AI 導讀、筆記、收藏與設定。 |
| `alarms` | 使用者開啟自動同步後，依設定的間隔執行 GitHub 備份。預設關閉。 |
| 主機權限 `<all_urls>` | 使用者可能在任何網站閱讀，因此需要在各網站顯示劃線工具，並在重新造訪時還原標註。使用者可以用網站名單停用特定網站。 |

### 遠端程式碼

否。所有程式碼都在上傳的套件內。

### 資料使用

以下是依程式行為整理的建議，送審前請由開發者確認：

- 網站內容：標註文字與頁面全文，用於筆記、翻譯與 AI 功能。
- 網頁紀錄：只儲存有標註或筆記的頁面網址與標題。
- 驗證資訊：使用者自行填入的 GitHub Token 與 API Key，存在本機，只用於連線對應的服務。

資料不會出售，也不會用於與單一用途無關的目的或信用評估。
