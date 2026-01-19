from flask import Flask, render_template, request, send_file, jsonify
import pandas as pd
import unicodedata
import io
import os

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB max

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
# PROCESSA ARQUIVO EXCEL
# ----------------------------------
def processar_excel(arquivo):
    # Ler Excel
    df = pd.read_excel(arquivo, engine="openpyxl")
    df.columns = [normalizar_coluna(c) for c in df.columns]
    
    # Colunas necessárias
    colunas_necessarias = ["CODIGO", "PRECOUNI", "ALIQICMS", "ALIQPISCOFINS", "QUANTID"]
    for col in colunas_necessarias:
        if col not in df.columns:
            raise ValueError(f"Coluna obrigatória não encontrada: {col}")
    
    df = df[colunas_necessarias]
    
    # Remover linhas vazias
    df = df.dropna(subset=["CODIGO", "PRECOUNI", "QUANTID"])
    
    # Código sem casa decimal
    df["CODIGO"] = df["CODIGO"].astype(int).astype(str)
    
    # Conversões simples
    df["PRECOUNI"] = pd.to_numeric(df["PRECOUNI"], errors="coerce")
    df["ALIQICMS"] = pd.to_numeric(df["ALIQICMS"], errors="coerce")
    df["ALIQPISCOFINS"] = pd.to_numeric(df["ALIQPISCOFINS"], errors="coerce")
    df["QUANTID"] = pd.to_numeric(df["QUANTID"], errors="coerce").astype(int)
    
    # Validação básica
    df = df[(df["PRECOUNI"] > 0) & (df["QUANTID"] > 0)]
    
    # PIS / COFINS fixos
    df["PIS"] = "0,0165"
    df["COFINS"] = "0,076"
    
    # Formatação final (padrão EVOLT)
    df["PRECOUNI"] = df["PRECOUNI"].map(lambda x: f"{x:.4f}".replace(".", ","))
    df["ALIQICMS"] = df["ALIQICMS"].map(lambda x: str(x).replace(".", ","))
    
    # CSV final
    df_final = df[["CODIGO", "PRECOUNI", "ALIQICMS", "PIS", "COFINS", "QUANTID"]]
    
    return df_final

@app.route("/")
def index():
    return render_template("index.html")

@app.route("/converter", methods=["POST"])
def converter():
    if "arquivo" not in request.files:
        return jsonify({"erro": "Nenhum arquivo enviado"}), 400
    
    arquivo = request.files["arquivo"]
    
    if arquivo.filename == "":
        return jsonify({"erro": "Nenhum arquivo selecionado"}), 400
    
    if not arquivo.filename.endswith(".xlsx"):
        return jsonify({"erro": "Apenas arquivos .xlsx são aceitos"}), 400
    
    try:
        df_final = processar_excel(arquivo)
        
        # Criar CSV em memória
        output = io.StringIO()
        df_final.to_csv(output, sep=";", index=False, header=False, encoding="utf-8")
        output.seek(0)
        
        # Converter para bytes
        bytes_output = io.BytesIO()
        bytes_output.write(output.getvalue().encode("utf-8"))
        bytes_output.seek(0)
        
        return send_file(
            bytes_output,
            mimetype="text/csv",
            as_attachment=True,
            download_name="saida_sankhya.csv"
        )
    
    except ValueError as e:
        return jsonify({"erro": str(e)}), 400
    except Exception as e:
        return jsonify({"erro": f"Erro ao processar arquivo: {str(e)}"}), 500

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)
