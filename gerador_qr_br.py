import csv
from datetime import datetime
from io import BytesIO, StringIO
import re
import time

import openpyxl
import qrcode
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas
import streamlit as st

st.set_page_config(page_title="Gerador de QR Codes BR (A4 - 3×5)", layout="centered")

# Design temático em laranja + barra giratória animada
st.markdown(
    """
    <style>
    .stApp {
        background: linear-gradient(180deg, #1b0e05 0%, #2a1406 45%, #160b04 100%);
        color: #fff6ed;
    }
    .frase-megan-box {
        background: linear-gradient(90deg, #ff5e00, #ff9900);
        color: #160800;
        font-weight: 800;
        font-size: 0.95rem;
        padding: 10px 16px;
        border-radius: 10px;
        text-align: center;
        letter-spacing: 0.3px;
        margin-bottom: 12px;
        box-shadow: 0 4px 14px rgba(255, 106, 0, 0.35);
    }
    .frase-suzana-box {
        background: rgba(255, 123, 0, 0.16);
        border-left: 5px solid #ff8c1a;
        border-top: 1px solid rgba(255, 159, 28, 0.35);
        border-right: 1px solid rgba(255, 159, 28, 0.35);
        border-bottom: 1px solid rgba(255, 159, 28, 0.35);
        color: #ffe5c4;
        padding: 11px 15px;
        border-radius: 10px;
        font-size: 0.96rem;
        font-weight: 600;
        margin-bottom: 16px;
    }
    div[data-testid="stMetric"] {
        background: rgba(255, 123, 0, 0.12);
        border: 1px solid rgba(255, 159, 28, 0.4);
        border-radius: 10px;
        padding: 10px 12px;
    }
    div.stButton > button[kind="primary"] {
        background: linear-gradient(90deg, #ff6a00, #ff9500);
        color: #170800;
        font-weight: 800;
        border: none;
        border-radius: 10px;
        padding: 0.55rem 1.2rem;
    }
    div.stButton > button[kind="primary"]:hover {
        background: linear-gradient(90deg, #ff7b1a, #ffa726);
        color: #170800;
    }
    .qr-spinner-box {
        display: flex;
        align-items: center;
        gap: 14px;
        padding: 12px 16px;
        border-radius: 10px;
        background: rgba(255, 123, 0, 0.16);
        border: 1px solid #ff8c1a;
        margin: 10px 0 14px 0;
    }
    .qr-ring {
        width: 28px;
        height: 28px;
        border: 3px solid rgba(255, 209, 153, 0.25);
        border-top: 3px solid #ff7b00;
        border-right: 3px solid #ffd000;
        border-radius: 50%;
        animation: girarLogistica 0.75s linear infinite;
        flex-shrink: 0;
    }
    @keyframes girarLogistica {
        0% { transform: rotate(0deg); }
        100% { transform: rotate(360deg); }
    }
    .qr-spinner-texto {
        font-size: 0.95rem;
        line-height: 1.3;
        color: #fff6ed;
    }
    .qr-spinner-sub {
        font-size: 0.8rem;
        color: #ffd199;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown(
    """
    <div class="frase-megan-box">vai se fuder megan kakay!!</div>
    <div class="frase-suzana-box">suzana minha gerente ! oque vc tem para reclamar hj?</div>
    """,
    unsafe_allow_html=True,
)

st.title("Gerador de QR Codes em PDF (A4 - 3×5)")

col_op1, col_op2, col_op3 = st.columns(3)
with col_op1:
  limpar_padronizar = st.checkbox(
      "Limpar e MAIÚSCULAS",
      value=True,
      help="Remove espaços extras/vazios e converte para maiúsculas.",
  )
with col_op2:
  remover_duplicados = st.checkbox(
      "Tirar duplicados",
      value=True,
      help="Remove códigos repetidos mantendo a primeira ocorrência.",
  )
with col_op3:
  validar_br = st.checkbox(
      "Avisar fora do padrão BR",
      value=True,
      help="Destaca itens que não parecem códigos BR (ex.: BR123456789BR).",
  )

aba_colar, aba_planilha = st.tabs(
    ["Colar códigos direto", "Planilha CSV / Excel XLSX (Só Coluna A)"]
)

texto_br = ""
csv_colado = ""
arquivo_planilha = None

with aba_colar:
  st.caption(
      "Cole seus códigos BR abaixo (um por linha, separados por espaço ou"
      " vírgula):"
  )
  texto_br = st.text_area(
      "Códigos BR",
      height=170,
      placeholder="BR123456789BR\nBR987654321BR\n...",
  )

with aba_planilha:
  st.caption(
      "O leitor pega **apenas a Coluna A** (ignora Coluna B, C, etc.). Envie"
      " uma planilha `.xlsx` (Excel) ou `.csv`, ou cole linhas CSV abaixo:"
  )
  arquivo_planilha = st.file_uploader(
      "Enviar planilha Excel (.xlsx) ou CSV (.csv) — lê apenas a Coluna A",
      type=["xlsx", "csv"],
  )
  csv_colado = st.text_area(
      "Ou cole linhas da planilha CSV aqui (lê apenas a Coluna A)",
      height=140,
      placeholder=(
          "BR123456789BR,Entregue,10/12\nBR987654321BR;Pendente;11/12"
      ),
  )

CABECALHOS_IGNORADOS = {
    "CODIGO",
    "CÓDIGO",
    "COD",
    "CÓD",
    "RASTREIO",
    "TRACKING",
    "PEDIDO",
    "BR",
    "COLUNA A",
    "COLUNA_A",
}


def detectar_delimitador_csv(amostra: str) -> str:
  for delim in [";", ",", "\t", "|"]:
    if delim in amostra:
      return delim
  return ","


def extrair_coluna_a_csv(conteudo_csv: str) -> list[str]:
  if not conteudo_csv or not conteudo_csv.strip():
    return []

  linhas_nao_vazias = [ln for ln in conteudo_csv.splitlines() if ln.strip()]
  if not linhas_nao_vazias:
    return []

  delimitador = detectar_delimitador_csv("\n".join(linhas_nao_vazias[:5]))
  leitor = csv.reader(StringIO(conteudo_csv), delimiter=delimitador)

  valores_col_a = []
  for idx_linha, linha in enumerate(leitor):
    if not linha:
      continue
    celula_a = linha[0].strip().strip('"').strip("'")
    if not celula_a:
      continue

    if idx_linha == 0 and celula_a.upper() in CABECALHOS_IGNORADOS:
      continue

    valores_col_a.append(celula_a)

  return valores_col_a


def extrair_coluna_a_xlsx(conteudo_bytes: bytes) -> list[str]:
  wb = openpyxl.load_workbook(
      BytesIO(conteudo_bytes), read_only=True, data_only=True
  )
  ws = wb.active

  valores_col_a = []
  for idx_linha, linha in enumerate(
      ws.iter_rows(min_col=1, max_col=1, values_only=True)
  ):
    if not linha or linha[0] is None:
      continue
    celula_a = str(linha[0]).strip()
    if not celula_a:
      continue

    if idx_linha == 0 and celula_a.upper() in CABECALHOS_IGNORADOS:
      continue

    valores_col_a.append(celula_a)

  wb.close()
  return valores_col_a


def processar_codigos(
    raw_text: str,
    raw_csv_colado: str,
    uploaded_file,
    padronizar: bool,
    tirar_dup: bool,
):
  itens_brutos = []

  if raw_text and raw_text.strip():
    for parte in re.split(r"[\s,;]+", raw_text.strip()):
      if parte.strip():
        itens_brutos.append(parte.strip())

  if uploaded_file is not None:
    nome_arq = uploaded_file.name.lower()
    conteudo_bytes = uploaded_file.getvalue()

    if nome_arq.endswith(".xlsx"):
      itens_brutos.extend(extrair_coluna_a_xlsx(conteudo_bytes))
    else:
      texto_arquivo = None
      for enc in ("utf-8-sig", "utf-8", "latin-1", "cp1252"):
        try:
          texto_arquivo = conteudo_bytes.decode(enc)
          break
        except UnicodeDecodeError:
          continue
      if texto_arquivo is not None:
        itens_brutos.extend(extrair_coluna_a_csv(texto_arquivo))

  if raw_csv_colado and raw_csv_colado.strip():
    itens_brutos.extend(extrair_coluna_a_csv(raw_csv_colado))

  codigos = []
  removidos_duplicados = 0

  for item in itens_brutos:
    parte = item.strip()
    if not parte:
      continue
    if padronizar:
      parte = parte.upper()

    if tirar_dup and parte in codigos:
      removidos_duplicados += 1
      continue

    codigos.append(parte)

  return codigos, removidos_duplicados


def parece_codigo_br(codigo: str) -> bool:
  return bool(re.fullmatch(r"BR[A-Z0-9]{6,20}", codigo))


def gerar_pdf_a4_3x5(codigos: list[str], container_animacao) -> bytes:
  buffer = BytesIO()
  c = canvas.Canvas(buffer, pagesize=A4)
  largura_pag, altura_pag = A4

  cols = 3
  rows = 5
  por_pagina = cols * rows

  margem_x = 10 * mm
  margem_y = 12 * mm
  espaco_x = 4 * mm
  espaco_y = 4 * mm

  cel_w = (largura_pag - 2 * margem_x - (cols - 1) * espaco_x) / cols
  cel_h = (altura_pag - 2 * margem_y - (rows - 1) * espaco_y) / rows

  padding_interno = 3 * mm
  altura_texto = 5 * mm
  total = len(codigos)

  for idx, codigo in enumerate(codigos):
    pct = int(((idx + 1) / max(total, 1)) * 100)
    container_animacao.markdown(
        f"""
            <div class="qr-spinner-box">
                <div class="qr-ring"></div>
                <div class="qr-spinner-texto">
                    <div><strong>Bipando e montando QR {idx + 1} de {total}</strong> ({pct}%)</div>
                    <div class="qr-spinner-sub">Código atual: <code>{codigo}</code> • Grade A4 3×5</div>
                </div>
            </div>
            """,
        unsafe_allow_html=True,
    )

    pos_na_pagina = idx % por_pagina
    if idx > 0 and pos_na_pagina == 0:
      c.showPage()

    col = pos_na_pagina % cols
    row = pos_na_pagina // cols

    x0 = margem_x + col * (cel_w + espaco_x)
    y_topo = altura_pag - margem_y - row * (cel_h + espaco_y)
    y0 = y_topo - cel_h

    c.setStrokeColorRGB(0.82, 0.82, 0.82)
    c.setLineWidth(0.5)
    c.rect(x0, y0, cel_w, cel_h, stroke=1, fill=0)

    qr = qrcode.QRCode(
        version=None,
        error_correction=qrcode.constants.ERROR_CORRECT_M,
        box_size=6,
        border=1,
    )
    qr.add_data(codigo)
    qr.make(fit=True)
    img_qr = qr.make_image(fill_color="black", back_color="white").convert("RGB")

    img_buffer = BytesIO()
    img_qr.save(img_buffer, format="PNG")
    img_buffer.seek(0)

    max_qr_w = cel_w - 2 * padding_interno
    max_qr_h = cel_h - altura_texto - 2 * padding_interno
    qr_tam = max(10 * mm, min(max_qr_w, max_qr_h))

    qr_x = x0 + (cel_w - qr_tam) / 2
    qr_y = y0 + altura_texto + padding_interno + ((max_qr_h - qr_tam) / 2)

    c.drawImage(
        ImageReader(img_buffer),
        qr_x,
        qr_y,
        width=qr_tam,
        height=qr_tam,
        preserveAspectRatio=True,
        mask="auto",
    )

    c.setFillColorRGB(0, 0, 0)
    c.setFont("Helvetica-Bold", 8)
    c.drawCentredString(x0 + cel_w / 2, y0 + 2 * mm, codigo)

  c.save()
  buffer.seek(0)
  return buffer.getvalue()


codigos_processados, qtd_duplicados = processar_codigos(
    texto_br,
    csv_colado,
    arquivo_planilha,
    limpar_padronizar,
    remover_duplicados,
)
qtd_codigos = len(codigos_processados)
qtd_paginas = (qtd_codigos + 14) // 15 if qtd_codigos > 0 else 0

c1, c2, c3 = st.columns(3)
c1.metric("Códigos prontos", qtd_codigos)
c2.metric("Folhas A4 (3×5)", qtd_paginas)
c3.metric("Duplicados removidos", qtd_duplicados if remover_duplicados else 0)

if validar_br and codigos_processados:
  fora_padrao = [c for c in codigos_processados if not parece_codigo_br(c)]
  if fora_padrao:
    st.warning(
        f"Atenção: {len(fora_padrao)} item(ns) parecem fora do padrão BR:"
        f" {', '.join(fora_padrao[:10])}"
        f"{'...' if len(fora_padrao) > 10 else ''}"
    )

if st.button("Gerar PDF", type="primary"):
  if not codigos_processados:
    st.error("Cole códigos ou envie uma planilha Excel/CSV antes de gerar o PDF.")
  else:
    anim_area = st.empty()
    pdf_bytes = gerar_pdf_a4_3x5(codigos_processados, anim_area)
    time.sleep(0.4)
    anim_area.success(
        f"PDF pronto! {qtd_codigos} código(s) em {qtd_paginas} folha(s) A4."
    )

    nome_arquivo = f"qr_br_{datetime.now().strftime('%Y-%m-%d_%H-%M')}.pdf"
    st.download_button(
        label="Baixar PDF (A4 - 3×5)",
        data=pdf_bytes,
        file_name=nome_arquivo,
        mime="application/pdf",
    )
