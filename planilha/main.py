import base64
from copy import copy
import io
import json
import logging
import os
import re
import warnings
from datetime import datetime
from flask import Flask, jsonify, render_template, request
import numpy as np
import openpyxl
from openpyxl.cell.cell import MergedCell
from PIL import Image
from pypdf import PdfReader

try:
    from rapidocr_onnxruntime import RapidOCR
    ocr_engine = RapidOCR()
except Exception:
    ocr_engine = None

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")
logging.getLogger("pypdf").setLevel(logging.ERROR)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
app = Flask(__name__, template_folder=os.path.join(BASE_DIR, "templates"))

NOME_ABA_PADRAO = "ANEXO 04"

PADRAO_DATA = (
    r"(\d{4}-\d{2}-\d{2}\s+\d{1,2}:\d{2}:\d{2}(?:\s*[AP]M)?"
    r"|\d{2}/\d{2}/\d{4}\s+\d{1,2}:\d{2}:\d{2}(?:\s*[AP]M)?"
    r"|\d{2}-[A-Za-z]{3}-\d{4}\s+\d{1,2}:\d{2}:\d{2}(?:\s*[AP]M)?)"
)


# ==============================================================================
# EXTRAÇÃO DO PDF TEMP (TEXTO NATIVO + OCR PARA PDF EM IMAGEM)
# ==============================================================================

def normalizar_espacos(texto):
    return re.sub(r"\s+", " ", texto.strip())


def parse_dt_flex(s):
    s_clean = normalizar_espacos(s)
    for fmt in (
        "%Y-%m-%d %I:%M:%S %p",
        "%Y-%m-%d %H:%M:%S",
        "%d/%m/%Y %I:%M:%S %p",
        "%d/%m/%Y %H:%M:%S",
        "%d-%b-%Y %I:%M:%S %p",
        "%d-%b-%Y %H:%M:%S",
    ):
        try:
            return datetime.strptime(s_clean, fmt)
        except ValueError:
            continue
    return None


def extrair_texto_por_ocr(pagina):
    """Extrai texto de PDFs TEMP salvos como imagem usando RapidOCR."""
    if ocr_engine is None or not getattr(pagina, "images", None):
        return ""

    blocos_texto = []
    for img_file in pagina.images:
        try:
            img = Image.open(io.BytesIO(img_file.data)).convert("RGB")
            resultado, _ = ocr_engine(np.array(img))
            if not resultado:
                continue

            itens = []
            for box, txt, _score in resultado:
                y_centro = sum(p[1] for p in box) / 4.0
                x_esq = min(p[0] for p in box)
                itens.append((y_centro, x_esq, txt))

            itens.sort(key=lambda item: (round(item[0] / 14), item[1]))

            linhas = []
            linha_atual = []
            y_ref = None
            for y, x, txt in itens:
                if y_ref is None or abs(y - y_ref) <= 14:
                    linha_atual.append((x, txt))
                    if y_ref is None:
                        y_ref = y
                else:
                    linha_atual.sort(key=lambda p: p[0])
                    linhas.append("   ".join(p[1] for p in linha_atual))
                    linha_atual = [(x, txt)]
                    y_ref = y

            if linha_atual:
                linha_atual.sort(key=lambda p: p[0])
                linhas.append("   ".join(p[1] for p in linha_atual))

            blocos_texto.append("\n".join(linhas))
        except Exception:
            continue

    return "\n".join(blocos_texto)


def extrair_serial(texto, nome_arquivo):
    m_serial = re.search(
        r"(?:Serial\s*#|S[ée]rie|Serial\s*(?:Number|No\.?)?)\s*[:\-]?\s*([A-Z0-9]{10,12})",
        texto,
        re.I,
    )
    if m_serial:
        return m_serial.group(1).strip().upper()
    return os.path.basename(nome_arquivo).split("_")[0].split(".")[0].upper()


def extrair_datas_resumo(texto_layout, texto_padrao):
    m_first = re.search(
        rf"(?:First\s*Point|Primeiro\s*ponto)\s*[:\-]?\s*{PADRAO_DATA}",
        texto_layout,
        re.I,
    ) or re.search(
        rf"(?:First\s*Point|Primeiro\s*ponto)\s*[:\-]?\s*{PADRAO_DATA}",
        texto_padrao,
        re.I,
    )

    m_stop = re.search(
        rf"(?:Stop\s*Time|Hora\s*de\s*parada)\s*[:\-]?\s*{PADRAO_DATA}",
        texto_layout,
        re.I,
    ) or re.search(
        rf"(?:Stop\s*Time|Hora\s*de\s*parada)\s*[:\-]?\s*{PADRAO_DATA}",
        texto_padrao,
        re.I,
    )

    if m_first and m_stop:
        return normalizar_espacos(m_first.group(1)), normalizar_espacos(m_stop.group(1))

    texto_limpo = re.sub(
        r"(?:Printed|Impresso|Created|Gerado|Generated|On\s*:|Em\s*:)\s*.*",
        "",
        texto_padrao,
        flags=re.I | re.S,
    )
    datas = re.findall(PADRAO_DATA, texto_limpo, re.I)
    if len(datas) >= 2:
        pares = [(parse_dt_flex(d), normalizar_espacos(d)) for d in datas]
        pares_validos = [p for p in pares if p[0] is not None]
        if len(pares_validos) >= 2:
            pares_validos.sort(key=lambda x: x[0])
            inicio = normalizar_espacos(m_first.group(1)) if m_first else pares_validos[0][1]
            fim = normalizar_espacos(m_stop.group(1)) if m_stop else pares_validos[-1][1]
            return inicio, fim

    return None, None


def extrair_temperaturas_resumo(texto_layout, texto_padrao):
    padrao_min = r"(?:Minimum|M[ií]nima|Extremo\s*baixo)\s*[:\-]?\s*(-?\d+[.,]\d+)\s*°?\s*[CF]"
    padrao_max = r"(?:Maximum|M[aá]xima|Extremo\s*alto)\s*[:\-]?\s*(-?\d+[.,]\d+)\s*°?\s*[CF]"

    m_min = re.search(padrao_min, texto_layout, re.I) or re.search(padrao_min, texto_padrao, re.I)
    m_max = re.search(padrao_max, texto_layout, re.I) or re.search(padrao_max, texto_padrao, re.I)

    if m_min and m_max:
        return (
            f"{float(m_min.group(1).replace(',', '.')):.1f}",
            f"{float(m_max.group(1).replace(',', '.')):.1f}",
        )

    m_bloco_extremos = re.search(
        r"Extremo\s*baixo\s*:\s*Extremo\s*alto\s*:.*?(-?\d+[.,]\d+)\s*°?\s*[CF]\s+(-?\d+[.,]\d+)\s*°?\s*[CF]",
        texto_padrao,
        re.I | re.S,
    )
    if m_bloco_extremos:
        return (
            f"{float(m_bloco_extremos.group(1).replace(',', '.')):.1f}",
            f"{float(m_bloco_extremos.group(2).replace(',', '.')):.1f}",
        )

    temps = re.findall(r"(-?\d+[.,]\d+)\s*°?\s*[CF](?!\s*\()", texto_padrao, re.I)
    if len(temps) >= 2:
        return (
            f"{float(temps[0].replace(',', '.')):.1f}",
            f"{float(temps[1].replace(',', '.')):.1f}",
        )

    return None, None


def extrair_dados_pdf_bytes(file_bytes, nome_arquivo):
    reader = PdfReader(io.BytesIO(file_bytes))
    if not reader.pages:
        return None

    pagina = reader.pages[0]
    texto_padrao = pagina.extract_text() or ""
    try:
        texto_layout = pagina.extract_text(extraction_mode="layout") or texto_padrao
    except Exception:
        texto_layout = texto_padrao

    if len(texto_padrao.strip()) < 30:
        texto_ocr = extrair_texto_por_ocr(pagina)
        if texto_ocr.strip():
            texto_padrao = texto_ocr
            texto_layout = texto_ocr

    serial = extrair_serial(texto_layout, nome_arquivo)
    data_inicio, data_fim = extrair_datas_resumo(texto_layout, texto_padrao)
    temp_min, temp_max = extrair_temperaturas_resumo(texto_layout, texto_padrao)

    if not (data_inicio and data_fim and temp_min and temp_max):
        return None

    return {
        "termometro": serial,
        "data_inicio": data_inicio,
        "data_fim": data_fim,
        "min": temp_min,
        "max": temp_max,
    }


def proxima_linha_livre_sensor(ws, linha_inicial=3):
    linha = linha_inicial
    while True:
        celula = ws.cell(row=linha, column=2)
        if not isinstance(celula, MergedCell) and celula.value is None:
            return linha
        linha += 1


def preencher_celula_com_estilo(ws, linha, coluna, valor, linha_modelo=6):
    destino = ws.cell(row=linha, column=coluna, value=valor)
    modelo = ws.cell(row=linha_modelo, column=coluna)
    if modelo.has_style:
        destino.font = copy(modelo.font)
        destino.fill = copy(modelo.fill)
        destino.border = copy(modelo.border)
        destino.alignment = copy(modelo.alignment)
        destino.number_format = modelo.number_format


# ==============================================================================
# ROTAS DA API
# ==============================================================================

@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/extrair", methods=["POST"])
def api_extrair():
    pdf_file = request.files.get("pdf")
    if not pdf_file:
        return jsonify({"arquivo": "-", "valido": False, "motivo": "Arquivo ausente"}), 400

    nome_pdf = pdf_file.filename
    dados = extrair_dados_pdf_bytes(pdf_file.read(), nome_pdf)
    if not dados:
        return jsonify({"arquivo": nome_pdf, "valido": False, "motivo": "Não reconhecido"})

    return jsonify({
        "arquivo": nome_pdf,
        "valido": True,
        **dados,
    })


@app.route("/api/preencher", methods=["POST"])
def api_preencher():
    arquivo_excel = request.files.get("excel")
    nome_aba = (request.form.get("aba") or NOME_ABA_PADRAO).strip()
    registros_json = request.form.get("registros") or "[]"

    if not arquivo_excel:
        return jsonify({"erro": "Envie a planilha Excel (.xlsx)."}), 400

    registros = json.loads(registros_json)
    wb = openpyxl.load_workbook(io.BytesIO(arquivo_excel.read()))
    ws = next(
        (wb[n] for n in wb.sheetnames if n.strip().upper() == nome_aba.upper()),
        wb.active,
    )

    sensores_existentes = {
        str(ws.cell(row=r, column=2).value).strip().upper()
        for r in range(3, ws.max_row + 1)
        if ws.cell(row=r, column=2).value is not None
    }

    itens_resultado = []
    novos = 0
    pulados = 0
    erros = 0

    for item in registros:
        nome_pdf = item.get("arquivo", "-")
        if not item.get("valido"):
            erros += 1
            itens_resultado.append({
                "arquivo": nome_pdf,
                "termometro": "-",
                "data_inicio": "-",
                "data_fim": "-",
                "min": "-",
                "max": "-",
                "status": item.get("motivo", "Não reconhecido"),
                "tipo": "erro",
            })
            continue

        termometro = item["termometro"]
        if termometro in sensores_existentes:
            pulados += 1
            itens_resultado.append({
                "arquivo": nome_pdf,
                "termometro": termometro,
                "data_inicio": item["data_inicio"],
                "data_fim": item["data_fim"],
                "min": item["min"],
                "max": item["max"],
                "status": "Pulado (já cadastrado)",
                "tipo": "pulado",
            })
            continue

        linha = proxima_linha_livre_sensor(ws, linha_inicial=3)
        preencher_celula_com_estilo(ws, linha, 2, termometro)
        preencher_celula_com_estilo(ws, linha, 3, item["data_inicio"])
        preencher_celula_com_estilo(ws, linha, 4, item["data_fim"])
        preencher_celula_com_estilo(ws, linha, 5, item["min"])
        preencher_celula_com_estilo(ws, linha, 6, item["max"])

        sensores_existentes.add(termometro)
        novos += 1
        itens_resultado.append({
            "arquivo": nome_pdf,
            "termometro": termometro,
            "data_inicio": item["data_inicio"],
            "data_fim": item["data_fim"],
            "min": item["min"],
            "max": item["max"],
            "status": f"Inserido (Linha {linha})",
            "tipo": "ok",
        })

    saida_excel = io.BytesIO()
    wb.save(saida_excel)
    saida_excel.seek(0)

    nome_base = os.path.splitext(arquivo_excel.filename)[0]
    nome_saida = f"{nome_base}_PREENCHIDO.xlsx"

    return jsonify({
        "novos": novos,
        "pulados": pulados,
        "erros": erros,
        "itens": itens_resultado,
        "arquivo_nome": nome_saida,
        "arquivo_base64": base64.b64encode(saida_excel.read()).decode("utf-8"),
    })


if __name__ == "__main__":
    print("Servidor rodando! Acesse no navegador: http://127.0.0.1:5000")
    app.run(host="0.0.0.0", port=5000, debug=False)