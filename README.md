# PowerPoint to Black & White PDF Converter

This tool automatically converts PowerPoint files (.ppt/.pptx) to black and white PDFs.

## Features

- ✅ Converts all PowerPoint files in the Downloads/submissions folder
- ✅ Extracts text content from slides
- ✅ Creates clean, black and white PDFs
- ✅ Preserves slide structure and numbering
- ✅ Handles both .ppt and .pptx formats
- ✅ Automatic batch processing

## Quick Start

### Option 1: Run the automated script
```bash
./install_and_run.sh
```

### Option 2: Manual installation and run
```bash
# Install required packages
pip3 install -r requirements.txt

# Run the converter
python3 ppt_to_bw_pdf_converter.py
```

## Files Created

- `ppt_to_bw_pdf_converter.py` - Main conversion script
- `requirements.txt` - Python package dependencies
- `install_and_run.sh` - Automated installation and execution script
- `*_bw.pdf` - Black and white PDF files (one for each PowerPoint file)

## How It Works

1. **Scans** the Downloads/submissions folder for PowerPoint files
2. **Extracts** text content from each slide
3. **Creates** a new PDF with:
   - Slide numbers
   - All text content in black and white
   - Clean, readable formatting
4. **Saves** each PDF with "_bw" suffix

## Requirements

- Python 3.6 or higher
- macOS (tested on macOS 14.6.0)

## Dependencies

- `python-pptx` - For reading PowerPoint files
- `reportlab` - For creating PDFs
- `Pillow` - For image processing

## Output

The script will create black and white PDFs with the same filename as the original PowerPoint file, but with "_bw.pdf" added to the name.

Example:
- `presentation.pptx` → `presentation_bw.pdf`

## Troubleshooting

If you encounter any issues:

1. Make sure Python 3 is installed: `python3 --version`
2. Install dependencies: `pip3 install -r requirements.txt`
3. Check that the Downloads/submissions folder exists and contains PowerPoint files
4. Run the script with verbose output to see detailed logs

## Notes

- The script processes all PowerPoint files in the folder automatically
- Original files are not modified
- Images and complex formatting are simplified to text-only content
- The output PDFs are optimized for printing and readability
