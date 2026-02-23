import pdfplumber
import pandas as pd
import re

pdf_path = r"JRC134682_AçoeFerro-1-10.pdf"
rows = []

def clean(text):
    if not text:
        return ""
    text = re.sub(r"\s+", " ", text)
    return text.strip()

with pdfplumber.open(pdf_path) as pdf:
    for page in pdf.pages:

        tables = page.extract_tables()

        for table in tables:
            for row in table:
                if not row:
                    continue

                row = [clean(c) for c in row]

                # skip headers
                if "Country" in row or "Product" in row:
                    continue

                # skip empty lines
                if all(c == "" for c in row):
                    continue

                rows.append(row)

# normalize column count
max_cols = max(len(r) for r in rows)
rows = [r + [""]*(max_cols-len(r)) for r in rows]

df = pd.DataFrame(rows)

output = "iron_steel_emission_intensities.xlsx"
df.to_excel(output, index=False)

print(f"Saved -> {output}")
