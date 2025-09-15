import os
import pandas as pd
from docx import Document
import pathlib

def extract_first_table_image(docx_path, output_folder, keyword="Identified Energy Conservation Measures"):
    """
    Find the heading paragraph, then extract the FIRST image that appears after it.
    """
    doc = Document(docx_path)
    building_name = pathlib.Path(docx_path).stem
    output_folder = pathlib.Path(output_folder)
    output_folder.mkdir(parents=True, exist_ok=True)

    found_section = False
    image_paths = []

    # Walk through the document XML in order
    for block in doc.element.body.iter():
        if block.tag.endswith("p"):  # paragraph
            texts = [t.text for t in block.iter() if t.tag.endswith("t") and t.text]
            text = "".join(texts)
            if keyword.lower() in text.lower():
                found_section = True
        elif found_section and block.tag.endswith("drawing"):  # picture/drawing
            # Find <a:blip> elements directly by namespace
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

                image_paths.append(str(img_path))
                break  # ✅ only take the first image

    return image_paths


def process_folder_to_excel(folder_path, output_folder="extracted_ecm_tables", output_file="ecm_tables.xlsx"):
    """
    Process all Word docs in a folder:
    - Look for 'Identified Energy Conservation Measures'
    - Extract only the FIRST image that follows
    - Save Excel mapping Building -> Image Path
    """
    rows = []
    folder = pathlib.Path(folder_path)
    out_folder = pathlib.Path(output_folder)
    out_folder.mkdir(parents=True, exist_ok=True)

    for file in os.listdir(folder):
        if file.startswith("~$"):  # skip temp/lock files
            continue
        if file.lower().endswith(".docx"):
            docx_path = folder / file
            building_name = pathlib.Path(file).stem

            imgs = extract_first_table_image(docx_path, out_folder)

            if imgs:
                for img in imgs:
                    rows.append([building_name, img])
                print(f"✅ Extracted ECM table from {file}")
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
