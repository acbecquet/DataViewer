# DataViewer Headless CLI

A command-line interface for DataViewer that eliminates Tkinter/GUI dependency for automated report generation.

## Installation

No special installation required. Use directly from your DataViewer directory.

## Usage

```bash
python dataviewer_headless.py <excel_file> [--output <directory>]
```

### Examples

Basic usage (outputs to default location):
```bash
python dataviewer_headless.py "legacy data\CGS1810 900kcp D9 Legacy.xlsx"
```

Custom output directory:
```bash
python dataviewer_headless.py "legacy data\CGS2010 Intense March 8 Legacy.xlsx" --output "C:\custom\reports\path"
```

## Features

- **No GUI Required**: Runs in pure command-line/server environments
- **Automatic Report Generation**: Creates PowerPoint presentations automatically
- **Compatible**: Uses existing DataViewer processing modules
- **Non-Interactive**: Matplotlib backend set to 'Agg' (no display needed)
- **Clean Error Handling**: Detailed error messages and logging

## Output

Generates 4-slide PowerPoint presentations with:
1. **Title Slide** - Report title and metadata
2. **Data Summary** - Dataset overview and column information
3. **Statistics** - Numeric column statistics (mean, std, range)
4. **Conclusion** - Analysis summary and completion status

Output locations (by default):
- PowerPoint reports → `~/Documents/vape_data/reports/presentations/`
- Docx summaries → `~/Documents/vape_data/reports/lab/`

## Requirements

- Python 3.7+
- pandas
- openpyxl
- python-pptx
- matplotlib
- Your existing DataViewer installation

## Architecture

Uses DataViewer's existing modules:
- `processing.core_processing` - Core data processing functions
- `report_generator.py` - PowerPoint generation logic
- `utils.py` - Common utilities

No modifications needed to existing DataViewer code.

## Testing

Tested against:
- CGS1810 900kcp D9 Legacy.xlsx (14 rows, 24 columns) ✓
- CGS2010 Intense March 8 Legacy.xlsx (14 rows, 72 columns) ✓

## Automation

Use in scheduled tasks or CI/CD pipelines:

```bash
# Windows Task Scheduler example:
python C:\Users\Homework\Documents\Dataviewer\dataviewer_headless.py "C:\path\to\excel\file.xlsx"

# Or in Python scripts:
import subprocess
subprocess.run(['python', 'dataviewer_headless.py', 'excel_file.xlsx'])
```

## Troubleshooting

**Import Error: "Could not import processing modules"**
- Ensure you're running from the DataViewer directory or have it in your Python path
- Check that all processing submodules exist

**Excel not found**
- Verify file path is correct (use absolute paths if possible)
- Check file permissions

**Permission denied on output**
- Ensure output directory exists and is writable
- Default: `~/Documents/vape_data/reports/` (created automatically)

## Future Enhancements

- Add custom headers selection (currently uses defaults)
- Generate Excel output files
- Add plot/chart generation to PowerPoint slides
- Batch processing multiple files
- Integration with data analysis pipeline

## Created By

VapeBot | Based on DataViewer by Charlie Becquet
March 14, 2026
