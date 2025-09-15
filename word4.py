import os
import pandas as pd
from docx import Document
import pathlib
import subprocess

def convert_to_png(image_path, output_folder):
    """
    Convert EMF/WMF to PNG using LibreOffice.
    If already PNG/JPG, just return the same path.
    """
    ext = pathlib.Path(image_path).suffix.lower()
    if ext in [".emf", ".wmf"]:
        try:
            subprocess.run([
                "soffice", "--headless", "--convert-to", "png",
                "--outdir", str(output_folder), str(image_path)
            ], check=True)
            base = pathlib.Path(image_path).stem
            png_path = output_folder / f"{base}.png"
            if png_path.exists():
                os.remove(image_path)  # remove original EMF
                return str(png_path)
        except Exception as e:
            print(f"⚠️ Conversion failed for {image_path}: {e}")
    return str(image_path)


def extract_first_table_image(docx_path, output_folder, keyword="Identified Energy Conservation Measures"):
    """
    Find the heading paragraph, then extract the FIRST image that appears after it.
    Convert EMF/WMF to PNG if needed.
    """
    doc = Document(docx_path)
    building_name = pathlib.Path(docx_path).stem
    output_folder = pathlib.Path(output_folder)
    output_folder.mkdir(parents=True, exist_ok=True)

    found_section = False
    image_paths = []

    for block in doc.element.body.iter():
        if block.tag.endswith("p"):  # paragraph
            texts = [t.text for t in block.iter() if t.tag.endswith("t") and t.text]
            text = "".join(texts).strip()
            if keyword.lower() in text.lower():
                print(f"🔎 Found keyword in {building_name}: \"{text}\"")
                found_section = True
        elif found_section and block.tag.endswith("drawing"):
            blips = block.findall(".//{http://schemas.openxmlformats.org/drawingml/2006/main}blip")
            if blips:
                rId = blips[0].get(
                    "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
                )
                part = doc.part.related_parts[rId]
                image_data = part.blob
                ext = pathlib.Path(part.partname).suffix or ".emf"

                img_filename = f"{building_name}_ECM_Table{ext}"
                img_path = output_folder / img_filename
                with open(img_path, "wb") as f:
                    f.write(image_data)

                # ✅ Convert if EMF/WMF
                final_path = convert_to_png(img_path, output_folder)

                print(f"✅ Extracted ECM table for {building_name}: {final_path}")
                image_paths.append(final_path)
                break  # only first image

    return image_paths


def process_folder_to_excel(folder_path, output_folder="extracted_ecm_tables", output_file="ecm_tables.xlsx"):
    rows = []
    folder = pathlib.Path(folder_path)
    out_folder = pathlib.Path(output_folder)
    out_folder.mkdir(parents=True, exist_ok=True)

    for file in os.listdir(folder):
        if file.startswith("~$"):
            continue
        if file.lower().endswith(".docx"):
            docx_path = folder / file
            building_name = pathlib.Path(file).stem

            imgs = extract_first_table_image(docx_path, out_folder)

            if imgs:
                for img in imgs:
                    rows.append([building_name, img])
            else:
                print(f"⚠️ No ECM table found in {file}")

    if rows:
        df = pd.DataFrame(rows, columns=["Building", "Image Path"])
        df.to_excel(output_file, index=False, engine="openpyxl")
        print(f"\n📂 Done! Excel saved to {os.path.abspath(output_file)}")
        print(f"🖼️ Images saved in: {os.path.abspath(out_folder)}")
    else:
        print("⚠️ No ECM tables found in any document.")


if __name__ == "__main__":
    process_folder_to_excel("/Users/rendabelradian/Documents/LL87-reports")
