# PowerPoint Image Extractor

A simple web app that extracts images from specific positions in PowerPoint files and creates corresponding Word documents.

## 🌐 Web App (Recommended)

The easiest way to use this tool is through the Streamlit web app:

### Local Development
```bash
pip install -r requirements.txt
streamlit run app.py
```

### Deploy to Render
1. Fork this repository
2. Connect to Render
3. The `render.yaml` file will handle the deployment automatically

## 📊 What it does

- Upload PowerPoint files through a web interface
- Extracts images located at position (0", 0") from the top-left corner
- Filters for images with dimensions 6.31" × 4.0" (width × height)
- Creates Word documents with extracted images in slide order
- Download individual files or all files as a ZIP

## 🖥️ Command Line Usage

You can also use the original command-line script:

1. Place your PowerPoint files in the same directory as the script
2. Run the script:

```bash
python3 extract_images.py
```

3. The script will create Word documents named `[Original_Name]_extracted_images.docx`

## Output

The script successfully processed your 7 PowerPoint files and extracted:

- **GEOP_Session_1.pptx**: 58 images → `GEOP_Session_1_extracted_images.docx`
- **GEOP_Session_2.pptx**: 46 images → `GEOP_Session_2_extracted_images.docx`
- **GEOP_Session_3.pptx**: 52 images → `GEOP_Session_3_extracted_images.docx`
- **GEOP_Session_4.pptx**: 34 images → `GEOP_Session_4_extracted_images.docx`
- **GEOP_Session_5.pptx**: 34 images → `GEOP_Session_5_extracted_images.docx`
- **GEOP_Session_6.pptx**: 32 images → `GEOP_Session_6_extracted_images.docx`
- **GEOP_Session_7.pptx**: 17 images → `GEOP_Session_7_extracted_images.docx`

## Technical Details

- The script uses `python-pptx` to read PowerPoint files
- Images are identified by exact position (0", 0") and size (6.31" × 4.0")
- A small tolerance (0.001") is allowed for position/size matching
- Word documents are created using `python-docx`
- Images maintain their original quality and dimensions in the Word documents

## Notes

- Temporary PowerPoint files (starting with `~$`) are automatically ignored
- If no matching images are found in a file, no Word document is created for that file
- The script provides detailed progress information during execution
