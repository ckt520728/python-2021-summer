# 教學檔案處理工具包

結論：這個資料夾提供教學檔案處理常用的 Python 套件清單與驗證工具，適合處理 Word、Excel、PowerPoint、PDF、圖片、QR code、Markdown 轉換與 OCR 前處理。

## 成功標準

1. 可以用 `requirements.txt` 安裝核心 Python 套件。
2. `setup_teaching_file_toolkit.py verify` 顯示全部核心 Python 套件匯入成功。
3. `setup_teaching_file_toolkit.py check-system` 能列出 Tesseract、Poppler、ffmpeg、Office 是否已在 PATH。

## 建議安裝方式

在此 repo 根目錄建立虛擬環境：

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install --upgrade pip
.\.venv\Scripts\python.exe Learning-Materials\Teaching-File-Toolkit\setup_teaching_file_toolkit.py install
```

驗證：

```powershell
.\.venv\Scripts\python.exe Learning-Materials\Teaching-File-Toolkit\setup_teaching_file_toolkit.py verify
.\.venv\Scripts\python.exe Learning-Materials\Teaching-File-Toolkit\setup_teaching_file_toolkit.py check-system
```

## 核心套件

- Word：`python-docx`、`docxcompose`、`docx2pdf`
- Excel：`openpyxl`、`xlsxwriter`、`pandas`
- PowerPoint：`python-pptx`
- PDF：`pypdf`、`PyMuPDF`、`pdfplumber`、`pdf2image`、`reportlab`、`fpdf2`
- 圖片與圖表：`pillow`、`matplotlib`
- 其他：`qrcode`、`markitdown`、`ocrmypdf`
- Windows Office 自動化：`pywin32`

## 選用影音套件

影音、字幕、旁白或 YouTube 處理才需要安裝：

```powershell
.\.venv\Scripts\python.exe -m pip install -r Learning-Materials\Teaching-File-Toolkit\optional-media-requirements.txt
```

## 系統相依

這些不是 pip 套件，需另外安裝：

- Tesseract OCR：`ocrmypdf` 做掃描 PDF OCR 時需要。
- Poppler：`pdf2image` 轉圖時需要。
- ffmpeg：`openai-whisper` 或影音處理時需要。
- Microsoft Word / PowerPoint：`docx2pdf` 與 Office COM 轉 PDF 時需要。

Windows 可用的常見安裝方式：

```powershell
winget install UB-Mannheim.TesseractOCR
winget install Gyan.FFmpeg
```

Poppler 可用 Chocolatey 安裝，或下載 Windows 版 Poppler 後加入 PATH。
