import io
import re
import zipfile
from pathlib import Path

import streamlit as st
from PIL import Image, ImageOps, ImageDraw
from pptx import Presentation

st.set_page_config(page_title="PPT Image Extractor", page_icon="🖼️", layout="wide")
st.title("PowerPoint Image Extractor")
st.caption("Extract slide photos, create 2048 × 1046 JPGs, and generate captions from slide text.")

TARGET = (2048, 1046)

def clean_name(value):
    value = re.sub(r"[^\w\-]+", "_", value.strip(), flags=re.UNICODE)
    return re.sub(r"_+", "_", value).strip("_").lower()[:70] or "slide_image"

def fit_image(image, mode, background):
    image = ImageOps.exif_transpose(image).convert("RGB")
    if mode == "Crop to fill":
        return ImageOps.fit(image, TARGET, method=Image.Resampling.LANCZOS, centering=(0.5, 0.5))
    # Preserve the complete source image and pad to the requested dimensions.
    contained = ImageOps.contain(image, TARGET, method=Image.Resampling.LANCZOS)
    canvas = Image.new("RGB", TARGET, background)
    canvas.paste(contained, ((TARGET[0] - contained.width)//2, (TARGET[1] - contained.height)//2))
    return canvas

def extract_items(ppt_bytes, include_large):
    prs = Presentation(io.BytesIO(ppt_bytes))
    items = []
    for slide_no, slide in enumerate(prs.slides, start=1):
        texts = [shape.text.strip() for shape in slide.shapes
                 if shape.has_text_frame and shape.text.strip()]
        caption = " | ".join(t for t in texts if not re.fullmatch(r"\d+", t))
        for shape in slide.shapes:
            if shape.shape_type != 13:  # PICTURE
                continue
            area_ratio = (shape.width * shape.height) / (prs.slide_width * prs.slide_height)
            # Most decks use a near-full-slide picture as a recurring branded header/background.
            if not include_large and (area_ratio > 0.65 or shape.width > prs.slide_width * 0.95):
                continue
            try:
                raw = shape.image.blob
                image = Image.open(io.BytesIO(raw))
                items.append({
                    "slide": slide_no,
                    "caption": caption or f"Slide {slide_no}",
                    "image": image.copy(),
                    "source_name": shape.name,
                })
            except Exception:
                continue
    return items

uploaded = st.file_uploader("Upload a PowerPoint file", type=["pptx"])
with st.sidebar:
    st.header("Output settings")
    resize_mode = st.radio("Image fitting", ["Fit (preserve full image)", "Crop to fill"],
                           help="Fit adds padding where needed. Crop fills the canvas but may trim edges.")
    pad_color = st.color_picker("Padding colour", "#FFFFFF")
    include_large = st.checkbox("Include full-slide/background images", value=False,
                                help="Usually leave off to skip recurring slide branding and background artwork.")
    st.caption("Output: JPG • 2048 × 1046 px")

if uploaded:
    ppt_bytes = uploaded.getvalue()
    try:
        items = extract_items(ppt_bytes, include_large)
    except Exception as exc:
        st.error(f"Could not read this PowerPoint: {exc}")
        st.stop()

    if not items:
        st.warning("No extractable pictures found. Try enabling full-slide/background images.")
        st.stop()

    st.success(f"Found {len(items)} image(s) across the presentation.")
    st.info("Captions are taken from the text on each slide. You can edit each caption before exporting.")

    edited = []
    cols = st.columns(2)
    for idx, item in enumerate(items):
        with cols[idx % 2]:
            st.subheader(f"Slide {item['slide']} · Image {idx + 1}")
            preview = fit_image(item["image"], resize_mode,
                                tuple(int(pad_color.lstrip("#")[i:i+2], 16) for i in (0, 2, 4)))
            st.image(preview, use_container_width=True)
            caption = st.text_input("Image caption", value=item["caption"], key=f"caption_{idx}")
            suggested = f"slide_{item['slide']:02d}_{clean_name(caption.replace('|', ' '))}_{idx+1:02d}.jpg"
            filename = st.text_input("JPG filename", value=suggested, key=f"filename_{idx}")
            edited.append((item, caption, clean_name(Path(filename).stem) + ".jpg", preview))

    if st.button("Create JPGs and download ZIP", type="primary", use_container_width=True):
        zip_buffer = io.BytesIO()
        csv_rows = ["filename,slide,caption,width,height"]
        used = set()
        with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as archive:
            for item, caption, filename, image in edited:
                stem = Path(filename).stem
                candidate = filename
                n = 2
                while candidate.lower() in used:
                    candidate = f"{stem}_{n}.jpg"
                    n += 1
                used.add(candidate.lower())
                exif = Image.Exif()
                exif[270] = caption[:2000]  # ImageDescription
                out = io.BytesIO()
                image.save(out, format="JPEG", quality=95, optimize=True, exif=exif)
                archive.writestr(candidate, out.getvalue())
                safe_caption = '"' + caption.replace('"', '""') + '"'
                csv_rows.append(f'"{candidate}",{item["slide"]},{safe_caption},2048,1046')
            archive.writestr("captions.csv", "\n".join(csv_rows).encode("utf-8-sig"))
        st.download_button("Download extracted JPGs (ZIP)", data=zip_buffer.getvalue(),
                           file_name=f"{Path(uploaded.name).stem}_jpg_images.zip",
                           mime="application/zip", use_container_width=True)
        st.success("Your JPG files and captions.csv are ready.")

st.divider()
st.caption("The app extracts embedded picture objects, not screenshots of entire slides. Captions come from slide text; verify and edit them before exporting.")
