PDFQuickSign NextGen — Windows 原生 WebView2 完整原始程式
============================================================

【一鍵啟動（開發／地端直接執行）】
1. 解壓縮本資料夾至本機（例如 D:\PDFQuickSign_NextGen）。
2. 雙擊執行 START_WINDOWS.bat。
   - 首次啟動會自動建立 .venv、安裝 requirements-windows.txt，
     並用 Windows 內建 .NET 4.x csc.exe 自動編譯 signing\PDFQuickSign.CertificateCms.exe。
   - 啟動後自動以 Windows 原生 Edge WebView2 視窗開啟。

【打包成 Windows 獨立可攜 EXE】
- 雙擊執行 Pack_Windows_Portable.bat，會自動以 PyInstaller 封裝含 web_ui、
  繁中/英文 OCR 語言包 (assets\tessdata) 與憑證簽章元件的獨立 EXE。

【核心功能】
- 簽署工作區：拖放 PDF、左/右轉 90°、縮放、拖曳與縮放 PNG 簽名/圓章/日期章/原子章/打勾打叉、壓平存檔。
- Windows 企業簽章：CA 數位簽章 (Adobe /Sig)、個人憑證檢查與 AD CS 申請、傳統 Outlook 附件匯入。
- 內建 OCR：離線 Tesseract (chi_tra+eng) ＋ 填入外部 AI API 後動態選擇 MinerU / PaddleOCR。
- 簽章盤點：唯讀掃描資料夾內 PDF/Office 簽章狀態。
- Mermaid Studio：原生 iframe 內嵌原版網站，支援剪貼簿/圖片/postMessage 一鍵送回簽署分頁。
