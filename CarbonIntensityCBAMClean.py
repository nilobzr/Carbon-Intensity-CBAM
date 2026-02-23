import pandas as pd

# ========= CONFIG =========
input_file = "JRC_AçoeFerro_Convertido.xlsx"
output_file = "output_clean.xlsx"
sheet_name = 0
# ==========================


def parse_number(x):
    if pd.isna(x) or x == "":
        return 0.0
    return float(str(x).replace(",", "."))


# ==========================
# LOAD
# ==========================

df = pd.read_excel(input_file, sheet_name=sheet_name, dtype=str)

df.columns = ["Product CN Code", "Description", "Direct", "Indirect", "Total"]

df["Product CN Code"] = df["Product CN Code"].str.strip()

for col in ["Direct", "Indirect", "Total"]:
    df[col] = (
        df[col]
        .astype(str)
        .str.replace(",", ".", regex=False)
        .str.extract(r"([-+]?\d*\.?\d+)")[0]
    )

    df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)



# ==========================
# 1) REMOVE 4-DIGIT + SEE BELOW
# ==========================

mask_remove = (
    (df["Product CN Code"].str.len() == 4) &
    (df["Description"].str.lower().str.contains("see below", na=False))
)

df = df[~mask_remove].copy()


# ==========================
# 2) HANDLE 8 → 6 DIGITS
# ==========================

df["len"] = df["Product CN Code"].str.len()

df_8 = df[df["len"] == 8].copy()
df_other = df[df["len"] != 8].copy()

# cut last two digits
df_8["Product CN Code"] = df_8["Product CN Code"].str[:6]


# NEW LOGIC: keep row with highest TOTAL
idx = df_8.groupby("Product CN Code")["Total"].idxmax()
df_8 = df_8.loc[idx]


# ==========================
# MERGE BACK
# ==========================

df_final = pd.concat(
    [df_other.drop(columns="len"), df_8.drop(columns="len")],
    ignore_index=True
)

df_final = df_final.sort_values("Product CN Code")


# ==========================
# SAVE
# ==========================

df_final.to_excel(output_file, index=False)

print("Arquivo salvo em:", output_file)
