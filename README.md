# ArchiCAD Doc Tool

## Overview
The ArchiCAD Doc Tool is a Python application designed to facilitate the generation of Word documents based on XML project information. It provides a user-friendly interface for selecting XML files, templates, and generating documents with placeholders replaced by actual data.

## Features
- Select XML files to extract project information.
- Choose from predefined Word templates for document generation.
- Generate documents in Word format and optionally convert them to PDF.
- Export placeholders from XML for easy reference.

## Installation

### Prerequisites
Make sure you have Python installed on your system. You can download it from [python.org](https://www.python.org/downloads/).

### Dependencies
Install the required dependencies using pip. You can do this by running the following command in your terminal:

```
pip install -r requirements.txt
```

The `requirements.txt` file includes:
- `python-docx`
- `docx2pdf` (for PDF conversion, requires Microsoft Word)

## Usage
1. Run the application by executing the main script:
   ```
   python src/ARCHICAD_TOOL_toggle.py
   ```
2. Use the "Select XML File" button to choose your XML project file.
3. Click on the "CERERI" button to select any Word template and generate documents (or use the automatic template matching when templates live in the same folder as the script).
4. Follow the prompts to save the generated Word document and optionally convert it to PDF.

## Contributing
Contributions are welcome! Please feel free to submit a pull request or open an issue for any enhancements or bug fixes.

## License
This project is licensed under the MIT License. See the LICENSE file for details.