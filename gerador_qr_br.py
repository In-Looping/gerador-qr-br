from datetime import datetime
from io import BytesIO
import re
import time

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
    .top-artes-bar {
        display: flex;
        flex-wrap: wrap;
        justify-content: space-between;
        align-items: center;
        gap: 14px;
        padding: 14px 18px;
        border-radius: 14px;
        background: linear-gradient(135deg, rgba(255, 106, 0, 0.24), rgba(255, 159, 28, 0.10));
        border: 1.5px solid #ff7b00;
        box-shadow: 0 6px 24px rgba(255, 106, 0, 0.16);
        margin-bottom: 14px;
    }
    .escudos-grupo {
        display: flex;
        align-items: center;
        gap: 10px;
    }
    .escudo-item {
        display: flex;
        flex-direction: column;
        align-items: center;
        gap: 3px;
        background: rgba(255, 136, 0, 0.12);
        border: 1px solid rgba(255, 159, 28, 0.45);
        border-radius: 10px;
        padding: 6px 8px;
    }
    .escudo-label {
        font-size: 0.68rem;
        font-weight: 700;
        letter-spacing: 0.4px;
        color: #ffd199;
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

# Arte superior: Escudos (Man United, CRB, Flamengo) lado a lado + Bandeira de Maragogi
st.markdown(
    """
    <div class="top-artes-bar">
        <div class="escudos-grupo">
            <!-- Escudo Man United -->
            <div class="escudo-item">
                <svg width="36" height="40" viewBox="0 0 36 40" xmlns="http://www.w3.org/2000/svg">
                    <path d="M4 5 H32 V21 C32 30 18 37 18 37 C18 37 4 30 4 21 Z" fill="#b91c1c" stroke="#facc15" stroke-width="2"/>
                    <circle cx="18" cy="18" r="7" fill="#fef08a" stroke="#7f1d1d" stroke-width="1.5"/>
                    <path d="M14 21 L18 13 L22 21 Z" fill="#b91c1c"/>
                    <text x="18" y="31" text-anchor="middle" font-size="6.5" font-weight="bold" fill="#ffffff">MUFC</text>
                </svg>
                <span class="escudo-label">MAN UTD</span>
            </div>
            <!-- Escudo CRB -->
            <div class="escudo-item">
                <svg width="36" height="40" viewBox="0 0 36 40" xmlns="http://www.w3.org/2000/svg">
                    <path d="M5 5 H31 V20 C31 29.5 18 37 18 37 C18 37 5 29.5 5 20 Z" fill="#ffffff" stroke="#dc2626" stroke-width="2.2"/>
                    <rect x="7" y="7" width="22" height="6" fill="#dc2626"/>
                    <rect x="7" y="16" width="22" height="5" fill="#dc2626"/>
                    <text x="18" y="29" text-anchor="middle" font-size="8" font-weight="bold" fill="#dc2626">CRB</text>
                </svg>
                <span class="escudo-label">CRB</span>
            </div>
            <!-- Escudo Flamengo -->
            <div class="escudo-item">
                <svg width="36" height="40" viewBox="0 0 36 40" xmlns="http://www.w3.org/2000/svg">
                    <path d="M5 5 H31 V21 C31 30 18 37 18 37 C18 37 5 30 5 21 Z" fill="#111111" stroke="#dc2626" stroke-width="2"/>
                    <rect x="6" y="6" width="24" height="5" fill="#dc2626"/>
                    <rect x="6" y="15" width="24" height="5" fill="#dc2626"/>
                    <text x="18" y="29" text-anchor="middle" font-size="7.5" font-weight="bold" fill="#ffffff">CRF</text>
                </svg>
                <span class="escudo-label">FLAMENGO</span>
            </div>
        </div>
        <!-- Bandeira de Maragogi -->
        <div class="escudo-item">
            <svg width="56" height="40" viewBox="0 0 56 40" xmlns="http://www.w3.org/2000/svg">
                <rect x="1" y="1" width="54" height="38" rx="3" fill="#0095ff" stroke="#ffffff" stroke-width="1.5"/>
                <polygon points="1,1 28,20 1,39" fill="#ffffff"/>
                <polygon points="1,1 55,1 28,20" fill="#fde047"/>
                <polygon points="1,39 55,39 28,20" fill="#16a34a"/>
                <circle cx="28" cy="20" r="5" fill="#f97316" stroke="#ffffff" stroke-width="1.2"/>
                <text x="41" y="34" text-anchor="middle" font-size="5.5" font-weight="bold" fill="#ffffff">MARAGOGI</text>
            </svg>
            <span class="escudo-label">BANDEIRA MARAGOGI</span>
        </div>
    </div>
    <div class="frase-megan-box">vai se fuder megan kakay!!</div>
    <div class="frase-suzana-box">suzana minha gerente ! oque vc tem para reclamar hj?</div>
    """,
    unsafe_allow_html=True,
)

st.title("Gerador de QR Codes em PDF (A4 - 3×5)")
st.caption("Cole seus códigos BR abaixo (um por linha, separados por espaço ou vírgula):")

# Opções rápidas para a rotina de logística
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

texto_br = st.text_area(
    "Códigos BR",
    height=180,
    placeholder="BR123456789BR\nBR987654321BR\n...",
)


def processar_codigos(raw_text: str, padronizar: bool, tirar_dup: bool):
  brutos = re.split(r"[\s,;]+", raw_text.strip())
  codigos = []
  removidos_duplicados = 0

  for item in brutos:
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
    texto_br, limpar_padronizar, remover_duplicados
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
    st.error("Cole pelo menos um código BR antes de gerar o PDF.")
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
