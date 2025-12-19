# Excel-Macros
A collection of specialized VBA tools for Excel automation and data management.

---

## 🔗 LinkFilesToColumn.bas
This tool automatically turns file names in a column into clickable hyperlinks. It performs a **recursive search**, meaning it will find files hidden deep within subfolders and match them regardless of their file extension (PDF, JPEG, etc.).

### 🚀 Features
- **Smart Search**: Matches names like `Inv_101` to `Inv_101.pdf` or `Inv_101.jpg`.
- **Deep Scan**: Searches the head folder and all sub-directories automatically.
- **Fast**: Uses a dictionary map to handle thousands of files in seconds.

### 🛠 Setup & Usage
1. Open Excel and press `Alt + F11`.
2. Go to **Insert > Module** and paste the [provided macro code](https://github.com/Strekeos/Excel-Macros/blob/main/LinkFilesToColumn.bas).
3. Press `Alt + F8` and run **LinkFilesToColumn**.
4. **Select Range**: Highlight the cells containing the file names.
5. **Select Folder**: Choose the "Head Folder" containing your files.

### ⚠️ Notes
- **Duplicates**: If two files have the same name in different folders, the first one found will be linked.
- **Platform**: This macro uses the `FileSystemObject` and is designed for **Windows**.

---
