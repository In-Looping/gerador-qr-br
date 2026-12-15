import io
import re
import qrcode
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.pdfgen import canvas
from reportlab.lib.utils import ImageReader
import streamlit as st


def extrair_codigos(texto: str) -> list[str]:
    """Separa códigos por quebra de linha, espaço, vírgula ou ponto e vírgula, removendo vazios."""
    partes = re.split(r"[\s,;]+", texto.strip().upper())
    return [p for p in partes if p]


def gerar_qr_imagem(conteudo: str) -> ImageReader:
    """Gera um QR code em memória sem salvar arquivos temporários em disco."""
    qr = qrcode.QRCode(
        version=None,
        error_correction=qrcode.constants.ERROR_CORRECT_M,
        box_size=8,
        border=2,
    )
    qr.add_data(conteudo)
    qr.make(fit=True)
    img = qr.make_image(fill_color="black", back_color="white").convert("RGB")

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return ImageReader(buf)


def gerar_pdf_grade_a4(codigos: list[str], cols: int = 3, rows: int = 5) -> bytes:
    """Gera um PDF A4 com grade cols x rows (padrão 3x5 = 15 QR codes por página)."""
    pdf_buf = io.BytesIO()
    largura_pag, altura_pag = A4  # 210mm x 297mm em pontos
    c = canvas.Canvas(pdf_buf, pagesize=A4)

    margem_x = 10 * mm
    margem_y = 12 * mm
    espaco_x = 4 * mm
    espaco_y = 4 * mm

    area_util_w = largura_pag - (2 * margem_x) - ((cols - 1) * espaco_x)
    area_util_h = altura_pag - (2 * margem_y) - ((rows - 1) * espaco_y)

    cel_w = area_util_w / cols
    cel_h = area_util_h / rows

    por_pagina = cols * rows
    altura_texto = 5 * mm
    padding_interno = 2 * mm

    for idx, codigo in enumerate(codigos):
        pos_na_pagina = idx % por_pagina

        if idx > 0 and pos_na_pagina == 0:
            c.showPage()

        col = pos_na_pagina % cols
        row = pos_na_pagina // cols  # 0 = topo, rows-1 = base

        # Coordenada (0,0) no ReportLab fica no canto inferior esquerdo
        x0 = margem_x + col * (cel_w + espaco_x)
        y_topo = altura_pag - margem_y - row * (cel_h + espaco_y)
        y0 = y_topo - cel_h

        # Borda leve de corte/guia (opcional)
        c.setStrokeColorRGB(0.82, 0.82, 0.82)
        c.setLineWidth(0.5)
        c.rect(x0, y0, cel_w, cel_h, stroke=1, fill=0)

        # Área disponível para o QR code acima do texto
        max_qr_w = cel_w - (2 * padding_interno)
        max_qr_h = cel_h - altura_texto - (2 * padding_interno)
        qr_tam = max(10 * mm, min(max_qr_w, max_qr_h))

        qr_x = x0 + (cel_w - qr_tam) / 2
        qr_y = y0 + altura_texto + padding_interno + ((max_qr_h - qr_tam) / 2)

        img_qr = gerar_qr_imagem(codigo)
        c.drawImage(img_qr, qr_x, qr_y, width=qr_tam, height=qr_tam)

        # Texto do código BR centralizado na parte inferior da célula
        c.setFillColorRGB(0, 0, 0)
        c.setFont("Helvetica-Bold", 8.5)
        c.drawCentredString(x0 + cel_w / 2, y0 + 2 * mm, codigo)

    c.save()
    pdf_buf.seek(0)
    return pdf_buf.getvalue()


# --- Interface Web com Streamlit ---
st.set_page_config(page_title="Gerador de QR Codes A4 (3x5)", layout="centered")
st.title("Gerador de QR Codes em PDF (A4 - 3×5)")
st.write("Cole seus códigos BR abaixo (um por linha, separados por espaço ou vírgula):")

entrada = st.text_area(
    "Códigos BR",
    height=180,
    placeholder="BR123456789BR\nBR987654321BR\n...",
)

if st.button("Gerar PDF", type="primary"):
    codigos = extrair_codigos(entrada)
    if not codigos:
        st.warning("Cole pelo menos um código antes de gerar o PDF.")
    else:
        pdf_bytes = gerar_pdf_grade_a4(codigos, cols=3, rows=5)
        paginas = (len(codigos) - 1) // 15 + 1
        st.success(f"PDF gerado com {len(codigos)} QR code(s) em {paginas} página(s) A4.")
        st.download_button(
            label="Baixar PDF",
            data=pdf_bytes,
            file_name="qrcodes_a4_3x5.pdf",
            mime="application/pdf",
        )
