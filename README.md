# Excel VBA: Recursive File Hyperlinker

This Excel macro automatically creates clickable hyperlinks for a list of file names in a column. It searches through a "Head Folder" and all its subfolders to find matching files. 

### Key Features
- **Extension Agnostic**: Matches "Document1" to "Document1.pdf", "Document1.jpg", or "Document1.xlsx".
- **Recursive Search**: Scans the main folder and every single subfolder inside it.
- **Fast Execution**: Uses a Dictionary object to map files in memory, making it efficient even for large directories.
- **Case Insensitive**: Matches "FILE_A" to "file_a.jpg" automatically.

---

## 🛠 How to Install

1. Open your Excel workbook.
2. Press `Alt + F11` to open the VBA Editor.
3. In the menu, go to **Insert** > **Module**.
4. Copy and paste the code from the [Macro Code](#the-macro-code) section below into the window.
5. Press `Alt + Q` to close the editor and return to Excel.
6. Save your file as an **Excel Macro-Enabled Workbook (.xlsm)**.

---

## 🚀 How to Use

1. Press `Alt + F8`, select **LinkFilesToColumn**, and click **Run**.
2. **Select Range**: When prompted, highlight the cells or the entire column containing your file names (e.g., Column A).
3. **Select Folder**: A browser window will open. Select the "Head Folder" where your files are stored.
4. **Done**: The macro will scan all subfolders and turn your text into clickable links. A summary message will appear when finished.
