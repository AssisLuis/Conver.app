import pandas as pd
import openpyxl
import unicodedata
import re

# ----------------------------------
# NORMALIZA COLUNAS
# ----------------------------------
def normalizar_coluna(col):
    col = str(col).replace("\n", " ").strip()
    col = "".join(
        c for c in unicodedata.normalize("NFD", col)
        if unicodedata.category(c) != "Mn"
    )
    return col.upper().replace(" ", "")

# ----------------------------------
# LER EXCEL
# ----------------------------------
df = pd.read_excel(
    "NTS.xlsx",
    engine="openpyxl"
)

df.columns = [normalizar_coluna(c) for c in df.columns]

# ----------------------------------
# COLUNAS NECESSÁRIAS
# ----------------------------------
df = df[
    ["CODIGO", "PRECOUNI", "ALIQICMS", "ALIQPISCOFINS", "QUANTID"]
]

# ----------------------------------
# REMOVER LINHAS VAZIAS
# ----------------------------------
df = df.dropna(subset=["CODIGO", "PRECOUNI", "QUANTID"])

# ----------------------------------
# CODIGO SEM CASA DECIMAL
# ----------------------------------
df["CODIGO"] = df["CODIGO"].astype(int).astype(str)

# ----------------------------------
# CONVERSÕES SIMPLES
# ----------------------------------
df["PRECOUNI"] = pd.to_numeric(df["PRECOUNI"], errors="coerce")
df["ALIQICMS"] = pd.to_numeric(df["ALIQICMS"], errors="coerce")
df["ALIQPISCOFINS"] = pd.to_numeric(df["ALIQPISCOFINS"], errors="coerce")
df["QUANTID"] = pd.to_numeric(df["QUANTID"], errors="coerce").astype(int)

# ----------------------------------
# VALIDAÇÃO BÁSICA
# ----------------------------------
df = df[
    (df["PRECOUNI"] > 0) &
    (df["QUANTID"] > 0)
]

# ----------------------------------
# PIS / COFINS FIXOS
# ----------------------------------
df["PIS"] = "0,0165"
df["COFINS"] = "0,076"

# ----------------------------------
# FORMATAÇÃO FINAL (PADRÃO EVOLT)
# ----------------------------------
df["PRECOUNI"] = df["PRECOUNI"].map(lambda x: f"{x:.4f}".replace(".", ","))
df["ALIQICMS"] = df["ALIQICMS"].map(lambda x: str(x).replace(".", ","))

# ----------------------------------
# CSV FINAL
# ----------------------------------
df_final = df[
    ["CODIGO", "PRECOUNI", "ALIQICMS", "PIS", "COFINS", "QUANTID"]
]

df_final.to_csv(
    "saida_sankhya.csv",
    sep=";",
    index=False,
    header=False,
    encoding="utf-8"
)

print("CSV gerado com sucesso no padrão EVOLT/Sankhya.")
print(f"Linhas exportadas: {len(df_final)}")