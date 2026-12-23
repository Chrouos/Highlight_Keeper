# Chrome 線上應用程式商店上架資料

適用版本：1.8.4。上傳檔案：`dist/Highlight-Keeper-1.8.4.zip`。

簡短說明取自 `_locales/zh_TW/messages.json` 與 `_locales/en/messages.json` 的 `description`，後台無法直接修改。上傳檔要包含 `_locales` 資料夾，後台才會出現「英文」與「中文（台灣）」兩種語言，再切換語言分別填寫說明、截圖與影片。其他語言的使用者會看到英文。

## 詳細說明（繁體中文）

```text
Highlight Keeper 讓你直接在網頁上劃線、寫心得。下次打開同一篇文章，劃線和想法都還在原本的位置。

【在原文旁邊寫筆記】
• 選取文字就能劃線，並用顏色分類
• 滑過劃線，心得會出現在文字旁
• 心得以卡片顯示在頁邊，並用連線指向原文
• 不想被打擾時，可以一次收起所有註記

【閱讀工作桌】
• 新增自由便條，記下對整篇文章的想法
• 釘選、拖曳、收合卡片
• 從「本頁劃線」搜尋並跳回原文
• 刪除後可以復原

【AI 導讀（選用）】
• 複製整理好的 Prompt，貼到 ChatGPT 或 Gemini 網頁版，再把回覆貼回來
• 在側邊欄查看論述脈絡、閱讀地圖、名詞解釋與重點
• 也可以填入自己的 OpenAI 或 Gemini API Key 直接使用

【收藏與標籤】
• 搜尋所有文章的標題、網址、劃線、心得與標籤
• 找出重複的標籤，合併、改名或刪除後可以復原
• 支援深色模式

【備份與同步】
• 匯出與匯入 JSON 備份
• 可選擇同步到自己的 GitHub 儲存庫，預設關閉

【隱私】
• 不需要註冊帳號
• 筆記預設只存在你的瀏覽器
• 只有在你使用翻譯、AI、分享連結或 GitHub 備份時，才會傳送相關資料
• 可以在特定網站停用標註

【快捷鍵】（Mac 請用 Command）
• Ctrl+Shift+H：劃線
• Ctrl+Shift+K：開啟閱讀工作桌
• Ctrl+Shift+Y：開啟側邊欄

需要 Chrome 123 以上版本。更新後，請重新整理已開啟的網頁。
```

## 詳細說明（英文）

```text
Highlight Keeper lets you highlight any web page and write your thoughts right there. Open the same article again, and your highlights and notes are still where you left them.

WRITE NOTES BESIDE THE TEXT
• Select text to highlight it, and sort highlights by color
• Hover over a highlight to see your note next to it
• See notes as cards in the margin, linked to the original passage
• Hide every note at once when you just want to read

READING DESK
• Add free notes for thoughts about the whole article
• Pin, drag and collapse cards
• Search the page's highlights and jump back to the passage
• Undo a deletion

AI GUIDE (OPTIONAL)
• Copy a ready-made prompt into ChatGPT or Gemini, then paste the reply back
• Read the article's context, reading map, terms and key points in the side panel
• Or use your own OpenAI or Gemini API key

LIBRARY AND TAGS
• Search titles, URLs, highlights, notes and tags across every saved article
• Find duplicate tags, then merge, rename or delete them, with undo
• Dark mode included

BACKUP AND SYNC
• Export and import JSON backups
• Sync to your own GitHub repository if you want to. It is off by default

PRIVACY
• No account needed
• Notes are stored only in your browser by default
• Data is sent only when you use translation, AI, share links or GitHub backup
• Turn highlighting off for specific sites

SHORTCUTS (use Command on a Mac)
• Ctrl+Shift+H: highlight
• Ctrl+Shift+K: open the reading desk
• Ctrl+Shift+Y: open the side panel

The interface is available in English and Traditional Chinese. Requires Chrome 123 or later. After an update, refresh any pages you already have open.
```

## 螢幕截圖

商店最多放 5 張，依下列順序上傳。都是 1280×800，沒有透明通道。

1. `docs/images/margin-notes.png`：頁邊註記
2. `docs/images/reading-desk.png`：閱讀工作桌
3. `docs/images/ai-guide.png`：AI 導讀
4. `docs/images/library.png`：收藏總覽
5. `docs/images/tags.png`：標籤整理

英文版使用 `docs/images/en/` 裡的同名檔案。

`hover-note.png` 與第 1 張的內容相近，因此不放。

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
