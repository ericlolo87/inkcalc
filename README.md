# InkCalc

離線原生中文試算表。**不連線、不訂閱、不追蹤**，檔案留在你自己的電腦。
Linux（deb/AppImage）與 Windows 10 22H2+，同一份程式碼。

## 一鍵安裝（Linux x86_64）

    curl -fsSL https://raw.githubusercontent.com/ericlolo87/inkcalc/main/install.sh | bash

## 功能

- 61 函式引擎：統計/邏輯/數學/文字/查詢/條件統計，跨表、循環偵測、自動重算
- Excel 鍵盤：Enter/Shift+Enter/Tab/Shift+Tab/方向鍵/Shift+方向鍵扩選/F2
- 格式：粗體/斜體/對齊/字級/文字色/格色/小數+/−/幣值/合併/欄寬/列高/深色
- 凍結窗格、條件格式（5 型）、六型圖表（長條/折線/圓餅/堆疊/面積/散佈）
- 插入圖片、搜尋、排序/篩選/資料驗證、自動填滿＋填滿柄拖曳
- 復原/重做、自動儲存、命名範圍、保護儲存格、列印、複製/貼上
- 匯入 XLSX/CSV；匯出 XLSX/CSV；專屬 .inkc（可 AES-256-GCM 上鎖/解鎖）
- 朗讀儲存格、更新檢測提醒＋一鍵下載

## 品質

    npm test   # 28 項自動測試

CI 同時建置 Linux+Windows，測試沒過不發布。

## 已知限制

- XLSX 匯出為值（不含公式/樣式進階）；匯入支援值/inlineStr/sharedStrings
- 圖表為即時 SVG，未嵌入 XLSX

## Ink 家族

InkWord／InkCalc／InkSlide／InkCut／Inkns2mouse／ink 瀏覽器（ forthcoming）。見 promo.html。
