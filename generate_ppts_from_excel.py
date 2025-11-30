
"""
generate_ppts_from_excel.py

Usage:
    python generate_ppts_from_excel.py

This script:
 - Reads the Excel file: /mnt/data/presentation_data.xlsx
 - For each row, creates a new PPTX based on the template: /mnt/data/TFe6babdda-d5c0-47ad-9383-4219f87d6b5b9c615b72_wac-fb278da5e6d0.pptx
 - Replaces placeholders of the form {{FieldName}} or {{Field Name}} in text-containing shapes,
   and also replaces text for shapes by matching exact original text if no placeholders exist.
 - Saves outputs to: /mnt/data/generated_ppts
"""
from pptx import Presentation
import pandas as pd
import re
from pathlib import Path

TEMPLATE = "TFe6babdda-d5c0-47ad-9383-4219f87d6b5b9c615b72_wac-fb278da5e6d0.pptx"
EXCEL = "presentation_data.xlsx"
OUTDIR = "generated_ppts"

def replace_text_in_shape(shape, mapping):
    if not hasattr(shape, "text") or not shape.text:
        return
    text = shape.text
    # Replace {{Token}} or {Token}
    def repl_token(m):
        key = m.group(1) or m.group(2)
        return str(mapping.get(key, m.group(0)))
    text = re.sub(r"\{\{([^}]+)\}\}|\{([^}]+)\}", repl_token, text)
    for k, v in mapping.items():
        if isinstance(k, str) and len(k) < 60 and k in text:
            text = text.replace(k, str(v))
    if shape.has_text_frame:
        shape.text = text

def generate():
    df = pd.read_excel(EXCEL, index_col=0)
    Path(OUTDIR).mkdir(parents=True, exist_ok=True)
    for idx, row in df.iterrows():
        prs = Presentation(TEMPLATE)
        mapping = row.fillna("").to_dict()
        mapping = {k: (str(v) if not pd.isna(v) else "") for k,v in mapping.items()}
        for slide in prs.slides:
            for shape in slide.shapes:
                try:
                    replace_text_in_shape(shape, mapping)
                except Exception:
                    pass
        outname = Path(OUTDIR) / f"generated_ppt_{int(idx)}.pptx"
        prs.save(str(outname))
        print("Saved:", outname)

if __name__ == "__main__":
    generate()
