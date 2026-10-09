# Word to PDF Converter

A desktop application that batch-converts Word documents (`.doc` and `.docx`) to PDF across one or more folders. It provides a modern graphical interface, a live progress bar with time estimation, and an interface available in English and French.

## Features

- Convert several folders in a single run, with optional recursive scanning of subfolders.
- Add folders by pasting a path, using the file browser, or dragging and dropping them into the window.
- Save PDFs next to the original documents, or in a separate output folder that mirrors the source folder structure.
- Choose whether existing PDFs are skipped or overwritten.
- Progress bar with the current file, percentage, and estimated remaining time.
- Cancel a running conversion at any time.
- Retry only the files that failed, without reprocessing the rest.
- Choose the conversion engine: Automatic, Microsoft Word, or LibreOffice.
- Light, dark, and system themes.
- Interface language (English or French) selected at startup.
- Folders and options are remembered between sessions.
- Temporary Word lock files (`~$*.docx`) are ignored automatically.

## Requirements

- Python 3.8 or newer
- At least one conversion engine:
  - Microsoft Word (Windows or macOS), used through `docx2pdf`
  - LibreOffice (Windows, macOS, or Linux), used in headless mode

On Linux, `docx2pdf` cannot be used because it requires Microsoft Word. Install LibreOffice and select the LibreOffice engine (or leave the engine on Automatic). Tkinter may also need to be installed separately, for example `sudo apt install python3-tk` on Debian or Ubuntu.

## Installation

```bash
git clone https://github.com/jnandritsilavo/wordtopdf.git
cd wordtopdf
pip install -r requirements.txt
```

The `requirements.txt` file installs:

| Package | Purpose |
| --- | --- |
| `docx2pdf` | Conversion through Microsoft Word |
| `customtkinter` | Modern interface and theming |
| `tkinterdnd2` | Drag and drop of folders (optional) |

If `tkinterdnd2` is not installed, the application still works but drag and drop is disabled.

## Usage

Start the application:

```bash
python word_to_pdf_converter.py
```

A small window first asks which language to use (English or French). The last language used is preselected. To skip this prompt, pass the language on the command line:

```bash
python word_to_pdf_converter.py --lang en
python word_to_pdf_converter.py --lang fr
```

Then:

1. Add one or more source folders.
2. Adjust the options if needed.
3. Click **Start conversion**.

### Options

| Option | Description |
| --- | --- |
| Include subfolders | Scan source folders recursively. Enabled by default. |
| Overwrite existing PDFs | Replace PDFs that already exist. When disabled, those files are skipped. |
| Engine | Automatic tries Word first and falls back to LibreOffice. Word and LibreOffice force a single engine. |
| Separate output folder | Save PDFs in a dedicated folder instead of next to the source documents. |

### Output structure

When a separate output folder is used, each source folder keeps its own subdirectory and the original tree is reproduced inside it:

```
Source folder:                Output folder:
Project/                      Output/
  contract.docx                 Project/
  reports/                        contract.pdf
    q1.docx                       reports/
                                    q1.pdf
```

Without a separate output folder, each PDF is created next to its Word document with the same name.

### Cancelling and retrying

The Cancel button stops the conversion after the file currently being processed has finished, because Word cannot be interrupted in the middle of a conversion. If some files fail, the **Retry failed files** button reprocesses only those files.

### Name conflicts

If `report.doc` and `report.docx` are in the same folder, both would produce `report.pdf`. The first one is converted and the second one is reported as a name conflict instead of silently replacing it.

## Settings

Settings are stored in a JSON file in your home directory:

- Windows: `C:\Users\<name>\.word_to_pdf_converter.json`
- macOS and Linux: `~/.word_to_pdf_converter.json`

Delete this file to reset the application to its defaults.

## Building a standalone executable

You can package the application with PyInstaller so it can be launched without a Python installation:

```bash
pip install pyinstaller
pyinstaller --noconfirm --onefile --windowed \
  --collect-all customtkinter --collect-all tkinterdnd2 \
  word_to_pdf_converter.py
```

The executable is created in the `dist` folder. Note that the target machine still needs Microsoft Word or LibreOffice installed.

## Troubleshooting

**Every file fails with a Word error.**
Make sure Microsoft Word is installed and that no dialog window (activation, recovery, license) is open in Word. Documents protected by a password cannot be converted.

**"LibreOffice not found".**
Install LibreOffice, or add the folder containing `soffice` to your `PATH`. Common installation locations on Windows and macOS are detected automatically.

**Drag and drop does nothing.**
Install the optional dependency with `pip install tkinterdnd2` and restart the application. Drop folders, not individual files.

**The interface does not start on Linux.**
Install Tkinter for your distribution (for example `python3-tk`).

## Limitations

- Files are converted one at a time.
- Cancelling takes effect after the current file.
- Conversion quality depends on the selected engine. Word generally gives the most faithful result for Word documents.

## Contributing

Issues and pull requests are welcome. Please describe the problem or the change clearly and, for bugs, include your operating system, Python version, and the conversion engine used.

## License

Add the license of your choice here (for example MIT) and include the corresponding `LICENSE` file in the repository.
