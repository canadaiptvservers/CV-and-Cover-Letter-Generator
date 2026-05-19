# Python CV and Cover Letter Generator

A set of Python scripts to automatically generate modern and sleek Word (DOCX) resumes and cover letters. This project uses `python-docx` to programmatically build perfectly formatted, styled templates.

## Features
- Generates French & English CVs.
- Generates Cover Letters matching the CV design.
- Uses custom colors, beautiful fonts (Calibri), and narrow margins.
- Extensible code - easily swap in your own details and jobs!

## Requirements
- Python 3.x
- `python-docx`

## Installation
1. Clone the repository
2. Install requirements:
```bash
pip install -r requirements.txt
```

## Usage
Run the desired script to generate a DOCX file in the same directory:
```bash
python generate_cv.py
python generate_english.py
python generate_letter.py
```

## Customization
Simply open the `generate_*.py` files and edit the constants and function calls with your own details, employment history, and education.

## License
MIT License
