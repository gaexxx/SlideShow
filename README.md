# SlideShow

A browser-based slideshow for TVs and wall displays. It rotates PDFs, images, websites and Excel files on one full-screen page, split into 1, 2 or 4 spaces.

It is plain HTML, CSS and JavaScript: no server, no build step, no dependencies.

## Features

- **Scenes:** create several scenes that play in order, each with its own duration and layout.
- **Layouts:** 1 space, 2 side by side, 2 stacked, or 4 spaces.
- **Rotation:** each space cycles through up to 5 items at its own interval.
- **Smooth scene changes:** the screen fades to black while the next scene loads.
- **Excel support:** on Windows, workbooks are converted to PDF automatically whenever they are saved.
- **Live updates:** changes saved in the management page appear on a display open in the same browser.

## Requirements

- A browser.
- For Excel files only: Windows with Microsoft Excel installed on the PC that drives the TV.

## Getting started

1. Download or clone this repository and keep all the files in the same folder.
2. Open `Schermo.html` in a browser and press **F11** for full screen.
3. Click **Aggiungi / Modifica** (Add / Edit) in the bottom-right corner.
4. Choose a layout, fill in the items to show, then click **Salva e applica** (Save and apply).

You can also edit the scenes in `Gestione.html`. Open it in the same browser and profile as the display, because settings are stored in that browser.

## Adding content

Paste one item per field. Empty fields are ignored.

| Content | What to paste | Example |
| --- | --- | --- |
| PDF or image | File path | `"C:\Users\Name\Desktop\poster.pdf"` |
| Website | Full address | `https://www.example.com` |
| Excel workbook | File path | `"C:\Users\Name\Desktop\Shifts.xlsx"` |
| Single Excel sheet | File path, then the sheet name | `"C:\Users\Name\Desktop\Shifts.xlsx" \| December` |

To copy a file path in Windows, right-click the file and choose **Copy as path**. The quotation marks can stay.

Default timings are 15 seconds per item and 60 seconds per scene. The minimum is 3 seconds. If there is only one scene, it stays on screen.

Keyboard shortcuts while editing:

- **Enter** or **Ctrl+S**: save
- **Esc**: close the panel on the display page without saving

## Excel to PDF conversion

Browsers cannot display Excel files directly, so a background script exports them to PDF.

1. Keep the `ExcelPDF` folder next to `Schermo.html`.
2. Double-click `ExcelPDF/Installa.bat` once. It creates a Windows scheduled task that starts at logon.
3. Paste the workbook path into a field and save.
4. The first time, the browser asks for a folder. Select `ExcelPDF` and allow editing.

The script checks for saved changes every 5 seconds. The updated PDF appears the next time that item comes up in the rotation. Workbooks given as web links are converted every 10 minutes instead.

| File in `ExcelPDF` | Purpose |
| --- | --- |
| `Installa.bat` | Turns on automatic conversion |
| `Converti-ora.bat` | Converts every listed workbook immediately |
| `Disinstalla.bat` | Turns off automatic conversion |
| `excel-da-convertire.txt` | Optional list of workbooks to convert, edited by hand |
| `ISTRUZIONI.txt` | Detailed instructions in Italian |

The script also generates the `PDF` folder and the `registro.txt` log. The browser writes `excel-dai-video.txt`, the list of workbooks used in the scenes.
