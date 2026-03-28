import os
import io
import zipfile
import requests
import pandas as pd
from flask import Flask, render_template, request, send_file
from dotenv import load_dotenv
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage

load_dotenv()

app = Flask(__name__)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))


def buscar_nfs(app_key, app_secret, data_inicial):
    url = "https://app.omie.com.br/api/v1/produtos/nfconsultar/"
    payload = {
        "call": "ListarNF",
        "app_key": app_key,
        "app_secret": app_secret,
        "param": [{
            "pagina": 1,
            "registros_por_pagina": 100,
            "ordenar_por": "CODIGO",
            "dSaiEntInicial": data_inicial
        }]
    }
    response = requests.post(url, json=payload)
    if response.status_code != 200:
        raise Exception(f"Erro na requisição da API Omie: {response.status_code}")
    data = response.json()
    nfs = data.get("nfCadastro", [])
    todas_nfs = []
    for nf in nfs:
        numero_nf = nf.get('ide', {}).get('nNF')
        
        # lstrip em numero_nf para remover zeros à esquerda, se existirem
        if numero_nf:
            numero_nf = numero_nf.lstrip('0')
        else:
            numero_nf = "N/A"

        cnpj_cpf = nf.get('nfDestInt', {}).get('cnpj_cpf')
        todas_nfs.append((cnpj_cpf, numero_nf))
    return todas_nfs


def substituir_cnpj_por_nome(todas_nfs):
    df_dist = pd.read_csv(os.path.join(BASE_DIR, "clientes_extracao_distribuidora.csv"))
    df_com = pd.read_csv(os.path.join(BASE_DIR, "clientes_extracao_comercio.csv"))

    cnpj_col = 'cnpj_cpf' if 'cnpj_cpf' in df_dist.columns else 'CNPJ'
    df_concat = pd.concat([df_dist, df_com], axis=0, ignore_index=True)
    df_concat = df_concat.drop_duplicates(subset=[cnpj_col], keep='first').reset_index(drop=True)

    nome_col = 'nome_fantasia' if 'nome_fantasia' in df_concat.columns else 'Nome Fantasia'
    cnpj_to_nome = dict(zip(df_concat[cnpj_col], df_concat[nome_col]))

    return [(cnpj_to_nome.get(cnpj, cnpj), num) for cnpj, num in todas_nfs]


def gerar_planilhas(todas_nfs, filial, data_no_protocolo):
    """Gera os arquivos .xlsx em memória e retorna lista de (nome_arquivo, bytes)."""
    blocos_por_planilha = 5
    linhas_por_bloco = 13
    linha_inicio = 7

    template_path = os.path.join(BASE_DIR, "protocolo_entrega_alterado.xlsx")
    logo_path = os.path.join(BASE_DIR, "logo.png")

    celulas_logo = ['A1', 'A14', 'A27', 'A40', 'A53',
                    'I1',  'I14', 'I27', 'I40', 'I53']

    arquivos = []
    workbook_index = 1
    block_index = 0

    wb = load_workbook(template_path)
    ws = wb.active

    for i in range(0, len(todas_nfs), 2):
        # Fecha planilha cheia e começa nova
        if block_index >= blocos_por_planilha:
            for celula in celulas_logo:
                img = XLImage(logo_path)
                img.width = 115
                img.height = 110
                ws.add_image(img, celula)

            buf = io.BytesIO()
            wb.save(buf)
            buf.seek(0)
            arquivos.append((f"{filial}_protocolo_entrega_parte_{workbook_index}.xlsx", buf.read()))

            workbook_index += 1
            block_index = 0
            wb = load_workbook(template_path)
            ws = wb.active

        lote = todas_nfs[i:i+2]
        row_base = linha_inicio + block_index * linhas_por_bloco

        if len(lote) == 2:
            cnpj1, num1 = lote[0]
            cnpj2, num2 = lote[1]
            ws.cell(row=row_base,     column=3,  value=cnpj1)
            ws.cell(row=row_base,     column=11, value=cnpj2)
            ws.cell(row=row_base + 1, column=3,  value=data_no_protocolo)
            ws.cell(row=row_base + 1, column=11, value=data_no_protocolo)
            ws.cell(row=row_base + 3, column=3,  value=num1)
            ws.cell(row=row_base + 3, column=11, value=num2)

        elif len(lote) == 1:
            cnpj1, num1 = lote[0]
            ws.cell(row=row_base,     column=3, value=cnpj1)
            ws.cell(row=row_base + 1, column=3, value=data_no_protocolo)
            ws.cell(row=row_base + 3, column=3, value=num1)

        block_index += 1

    # Salva último workbook
    if block_index > 0:
        for celula in celulas_logo:
            img = XLImage(logo_path)
            img.width = 115
            img.height = 110
            ws.add_image(img, celula)

        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        arquivos.append((f"{filial}_protocolo_entrega_parte_{workbook_index}.xlsx", buf.read()))

    return arquivos


@app.route("/", methods=["GET"])
def index():
    return render_template("index.html")


@app.route("/gerar", methods=["POST"])
def gerar():
    data_inicial = request.form.get("data_inicial")       # "24/03/2026"
    data_protocolo = request.form.get("data_protocolo")   # "25/03/2026"
    filial = request.form.get("filial")                   # "Comércio" ou "Distribuidora"

    if not data_inicial or not data_protocolo or not filial:
        return "Preencha todos os campos.", 400

    try:
        app_key = os.getenv("app_key")
        app_secret = os.getenv("app_secret")

        todas_nfs = buscar_nfs(app_key, app_secret, data_inicial)
        todas_nfs = substituir_cnpj_por_nome(todas_nfs)
        arquivos = gerar_planilhas(todas_nfs, filial, data_protocolo)

    except Exception as e:
        return f"Erro ao gerar protocolo: {e}", 500

    if len(arquivos) == 1:
        nome, conteudo = arquivos[0]
        return send_file(
            io.BytesIO(conteudo),
            as_attachment=True,
            download_name=nome,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    # Múltiplos arquivos → zip
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for nome, conteudo in arquivos:
            zf.writestr(nome, conteudo)
    zip_buf.seek(0)

    return send_file(
        zip_buf,
        as_attachment=True,
        download_name=f"{filial}_protocolos.zip",
        mimetype="application/zip"
    )


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=False)
