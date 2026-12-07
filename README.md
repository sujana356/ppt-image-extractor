# PowerPoint Image Extractor

## Run locally
1. Install Python 3.10+.
2. In this folder run:
   ```bash
   python -m venv .venv
   source .venv/bin/activate
   pip install -r requirements.txt
   streamlit run app.py
   ```
3. Open the local URL shown by Streamlit and upload a `.pptx`.

## Features
- Extracts embedded slide pictures (not full slide screenshots).
- Uses slide text as the default caption; captions can be edited.
- Exports exact 2048 × 1046 JPG files.
- "Fit" preserves the whole photo with padding; "Crop" fills the frame and may trim edges.
- Writes the caption into the JPG ImageDescription metadata and includes `captions.csv` in the ZIP.
- Skips near-full-slide pictures by default because these are commonly recurring branded slide backgrounds. Enable the sidebar option to include them.
