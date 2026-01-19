# AutoFigure - Word Document Figure Updater

A Python tool that automatically updates all figures in a Word document with new versions from a specified folder, while preserving the original document as a backup.

Uses the free and open-source **python-docx** library - no license fees or restrictions!

## Features

- Updates all images/figures in Word documents with new versions
- Automatically creates timestamped backups before making changes
- Intelligently matches figures by filename (with or without extension)
- Preserves image dimensions and formatting
- Searches images in document body, tables, headers, and footers
- Supports multiple image formats (PNG, JPG, JPEG, BMP, GIF, TIFF, EMF, WMF)
- Provides detailed summary of updates performed
- **100% free and open source** - no license fees!

## Requirements

- Python 3.7 or higher
- python-docx (free and open source)
- Pillow (for image handling)

## Installation

1. Clone or download this repository
2. Install dependencies:

```bash
pip install -r requirements.txt
```

That's it! python-docx is completely free and open source with no restrictions.

## Usage

### Basic Usage

```bash
python update_figures.py <document.docx> <figures_folder>
```

### Specify Output Folder

```bash
python update_figures.py <document.docx> <figures_folder> -o <output_folder>
```

### Examples

Update a document with figures from the `new_figures` folder:
```bash
python update_figures.py my_document.docx ./new_figures
```

Specify custom output location:
```bash
python update_figures.py my_document.docx ./new_figures -o ./updated_docs
```

## How It Works

1. **Creates a backup** with timestamp (e.g., `document_backup_20260119_143022.docx`)
2. **Loads the Word document** using python-docx
3. **Scans the document** for all images in:
   - Document body paragraphs
   - Tables and cells
   - Headers and footers
4. **Matches images** with files in the figures folder by:
   - Image name or alt text
   - Original source filename
   - Filename with or without extension (case-insensitive)
5. **Updates matching images** by replacing the binary data
6. **Saves the updated document** (e.g., `document_updated.docx`)
7. **Prints a summary** of all operations

## Figure Matching

The tool tries multiple strategies to match images in the document with files in your figures folder:

1. Matches by the shape's title or alternative text
2. Matches by the original source filename
3. Matches with or without file extension

**Tip:** For best results, ensure your images in the Word document have meaningful titles or alt text that match the filenames in your figures folder.

## File Structure

```
autofigure/
├── update_figures.py      # Main script
├── requirements.txt       # Python dependencies
└── README.md             # This file
```

## Output

The script creates two files:

1. **Backup file**: `<original_name>_backup_<timestamp>.docx`
   - Exact copy of your original document
   - Timestamped to prevent overwrites

2. **Updated file**: `<original_name>_updated.docx`
   - Document with all figures updated
   - Original formatting preserved

## Example Output

```
Loading document: my_report.docx
Found 5 image files in ./new_figures
Saving backup to: ./my_report_backup_20240119_143022.docx

Processing 8 shapes in document...
  Updating: figure1 -> figure1.png
  Updating: figure2 -> figure2.png
  Warning: No matching figure found for 'chart_old'
  Updating: diagram -> diagram.jpg

Saving updated document to: ./my_report_updated.docx

============================================================
UPDATE SUMMARY
============================================================
Total images found in document: 5
Images updated: 3
Images not found in folder: 2
Errors encountered: 0
============================================================

Success!
  Backup: ./my_report_backup_20240119_143022.docx
  Updated: ./my_report_updated.docx
```

## Supported Image Formats

- PNG (.png)
- JPEG (.jpg, .jpeg)
- BMP (.bmp)
- GIF (.gif)
- TIFF (.tiff, .tif)
- EMF (.emf)
- WMF (.wmf)

## Troubleshooting

### "No matching figure found" warnings

This means the image in the document couldn't be matched with any file in your figures folder. Possible solutions:

1. Check the image's alt text or title in Word (right-click image → Edit Alt Text / Format Shape)
2. Ensure the filename in your figures folder matches exactly
3. The tool also tries to match by source filename, so check the original filename

### Import errors

If you get import errors, make sure you've installed the dependencies:

```bash
pip install python-docx Pillow
```

## Command-Line Options

```
usage: update_figures.py [-h] [-o OUTPUT] document figures_folder

positional arguments:
  document              Path to the Word document
  figures_folder        Path to folder containing new figures

optional arguments:
  -h, --help            show this help message and exit
  -o OUTPUT, --output OUTPUT
                        Output folder (default: same as input document)
```

## License

This tool uses python-docx and Pillow, both of which are free and open source. You can use this tool for any purpose, including commercial use, with no restrictions.

- python-docx: MIT License
- Pillow: PIL Software License

## Contributing

Feel free to submit issues, fork the repository, and create pull requests for any improvements.
