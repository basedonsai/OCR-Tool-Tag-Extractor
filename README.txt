 ============================================================================
 OCR Tool - User Guide
 ============================================================================

 WHAT THIS TOOL DOES
 -------------------
 This tool extracts equipment tags, IDs, and names from scanned documents
 (PDFs and images) and saves them to an Excel file.

 FIRST TIME SETUP
 ----------------
 1. Install Python 3.8+ from: https://www.python.org/downloads/
    - IMPORTANT: Check "Add Python to PATH" during installation

 2. Install Tesseract OCR from:
    https://github.com/UB-Mannheim/tesseract/wiki
    - IMPORTANT: Check "Add to PATH" during installation

 3. Double-click "run_ocr.bat" to start the tool

 HOW TO USE
 ----------
 1. Place your PDF or image files in the "input" folder
    - Supported formats: .pdf, .jpg, .jpeg, .png, .tif, .tiff, .bmp

 2. Double-click "run_ocr.bat" to start the tool

 3. The tool will automatically:
    - Install required Python packages (first time only)
    - Check for Tesseract OCR
    - Process all files in the input folder
    - Generate Excel output

 4. Check the output folder for:
    - extracted_YYYYMMDD_HHMMSS.xlsx - Excel file with extracted tags
    - *_ocr.txt - Raw OCR text for debugging

 CUSTOMIZING CONFIGURATION
 -------------------------
 To add custom patterns or modify equipment keywords:

 1. Open extraction_config.xml in a text editor
 2. Add your custom patterns under <Patterns>
 3. Add equipment keywords under <EquipmentKeywords>
 4. Add reject lines under <RejectLines>
 5. Save the file and run the tool again

 Example pattern:
 <Pattern>
   <Name>MY_TAG</Name>
   <Type>TAG</Type>
   <Regex><![CDATA[\bMY-[0-9]{4,}\b]]></Regex>
 </Pattern>

 TROUBLESHOOTING
 ---------------
 - "Python not found": Install Python and add to PATH
 - "No module named pytesseract": Run install_dependencies.bat
 - "Tesseract not found": Install Tesseract and add to PATH
 - No files extracted: Check input folder contains valid files
 - Wrong results: Adjust confidence threshold or patterns

 FILE STRUCTURE
 --------------
 OCR_Tool/
 ├── run_ocr.bat              # Double-click this to run
 ├── ocr_convert.py           # Main Python script
 ├── extraction_config.xml    # Configuration file (edit this)
 ├── README.txt              # This file
 ├── input/                  # Place your files here
 └── output/                 # Results go here

 DEPENDENCIES INSTALLED
 -----------------------
 - pillow: Image processing
 - pytesseract: Tesseract OCR wrapper
 - pdf2image: PDF to image conversion
 - openpyxl: Excel file generation

 FOR MORE INFORMATION
 --------------------
 See extraction_config.xml for default patterns and keywords.
 See ocr_convert.py for implementation details.

 ============================================================================
