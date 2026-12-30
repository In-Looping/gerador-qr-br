import csv
from datetime import datetime
import hashlib
import html
from io import BytesIO, StringIO
import re
import sys
import time

import openpyxl
import qrcode
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas
import streamlit as st

try:
    from pypdf import PdfReader

    TEM_PYPDF = True
except ImportError:
    PdfReader = None
    TEM_PYPDF = False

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

TEMPLATE_SCRIPT_AUTOBIP = r'''# Script local para auto-bipar códigos no campo SPX TN (ou outro campo em foco)
# Requisitos: pip install pyautogui pyperclip pypdf
# Segurança: jogue o mouse para o canto superior esquerdo da tela para abortar.

from pathlib import Path
import re
import sys
import time

try:
    import pyautogui
    import pyperclip
except ImportError as exc:
    raise SystemExit(
        f"Faltam bibliotecas ({exc}). Instale com:\n"
        "pip install pyautogui pyperclip pypdf"
    )

pyautogui.FAILSAFE = True
TECLA_MOD = "command" if sys.platform == "darwin" else "ctrl"

CODIGOS_EMBUTIDOS = __CODIGOS__
PAUSA_PADRAO = __PAUSA__
ATRASO_INICIAL_PADRAO = __ATRASO__
SELECIONAR_TUDO_PADRAO = __CTRL_A__
BACKSPACE_PADRAO = __BACKSPACE__


def extrair_de_arquivo(caminho_str: str) -> list[str]:
    caminho = Path(caminho_str.strip().strip('"').strip("'"))
    if not caminho.is_file():
        raise FileNotFoundError(f"Arquivo não encontrado: {caminho}")

    if caminho.suffix.lower() == ".pdf":
        try:
            from pypdf import PdfReader
        except ImportError as exc:
            raise SystemExit(
                f"Para ler PDF, instale pypdf: pip install pypdf ({exc})"
            )
        reader = PdfReader(str(caminho))
        texto = "\n".join(pag.extract_text() or "" for pag in reader.pages)
        encontrados = re.findall(r"\bBR[A-Z0-9]{6,20}\b", texto.upper())
        return list(dict.fromkeys(encontrados))

    texto = None
    for enc in ("utf-8-sig", "utf-8", "latin-1", "cp1252"):
        try:
            texto = caminho.read_text(encoding=enc)
            break
        except UnicodeDecodeError:
            continue
    if texto is None:
        raise ValueError("Não foi possível decodificar o arquivo de texto.")

    itens = [ln.strip() for ln in re.split(r"[\s,;]+", texto) if ln.strip()]
    return list(dict.fromkeys(itens))


def escolher_codigos() -> list[str]:
    if CODIGOS_EMBUTIDOS:
        print(f"Este script já trouxe {len(CODIGOS_EMBUTIDOS)} código(s) do lote.")
        opc = input(
            "[Enter / 1] Usar esses códigos | [2] Carregar outro .txt ou .pdf: "
        ).strip()
        if opc != "2":
            return list(CODIGOS_EMBUTIDOS)

    caminho = input("Arraste um arquivo .txt ou .pdf aqui e aperte Enter: ")
    return extrair_de_arquivo(caminho)


def main():
    codigos = escolher_codigos()
    total = len(codigos)
    if total == 0:
        print("Nenhum código encontrado. Encerrando.")
        return

    print(f"\nTotal disponível: {total} código(s).")

    try:
        txt_inicio = input("Começar do item nº [Enter = 1]: ").strip()
        inicio = max(1, min(total, int(txt_inicio))) if txt_inicio else 1

        txt_qtd = input("Quantos enviar neste disparo? [Enter = todos]: ").strip()
        limite = max(0, int(txt_qtd)) if txt_qtd else 0

        txt_pausa = (
            input(f"Pausa entre cada Enter em segundos [Enter = {PAUSA_PADRAO}]: ")
            .strip()
            .replace(",", ".")
        )
        pausa = max(0.05, float(txt_pausa)) if txt_pausa else PAUSA_PADRAO

        txt_atraso = input(
            f"Segundos para clicar no campo antes de começar [Enter = {ATRASO_INICIAL_PADRAO}]: "
        ).strip()
        atraso = max(0, int(txt_atraso)) if txt_atraso else ATRASO_INICIAL_PADRAO
    except ValueError:
        print("Valor inválido informado. Rode novamente e digite apenas números.")
        return

    lote = codigos[inicio - 1 :]
    if limite > 0:
        lote = lote[:limite]

    print(
        f"\nVai enviar {len(lote)} código(s): "
        f"do nº {inicio} ({lote[0]}) ao nº {inicio + len(lote) - 1} ({lote[-1]})."
    )
    print("Segurança: mova o mouse para o canto superior esquerdo para abortar.")
    input("Pressione Enter para iniciar a contagem regressiva...")

    for seg in range(atraso, 0, -1):
        print(f"Começando em {seg}s... clique no campo 'SPX TN' na direita!")
        time.sleep(1)

    try:
        for offset, codigo in enumerate(lote):
            idx_real = inicio + offset
            print(f"[{idx_real}/{total}] Enviando: {codigo}")
            pyperclip.copy(codigo)
            if SELECIONAR_TUDO_PADRAO:
                pyautogui.hotkey(TECLA_MOD, "a")
            if BACKSPACE_PADRAO:
                pyautogui.press("backspace")
            pyautogui.hotkey(TECLA_MOD, "v")
            pyautogui.press("enter")
            time.sleep(pausa)
    except pyautogui.FailSafeException:
        print(f"\nAbortado (failsafe) no item {idx_real}/{total} ({codigo}).")
        print(f"Para retomar, informe 'Começar do item nº' = {idx_real}.")
        return
    except KeyboardInterrupt:
        print("\nExecução interrompida pelo usuário (Ctrl+C).")
        return

    print("\nConcluído! Confira o contador de recebidos/pendentes na tela.")


if __name__ == "__main__":
    main()
'''


def detectar_delimitador_csv(amostra: str) -> str:
    try:
        dialeto = csv.Sniffer().sniff(amostra, delimiters=";,\t|")
        return dialeto.delimiter
    except csv.Error:
        contagens = {d: amostra.count(d) for d in (";", ",", "\t", "|")}
        melhor = max(contagens, key=contagens.get)
        return melhor if contagens[melhor] > 0 else ","


def extrair_coluna_a_csv(conteudo_csv: str) -> list[str]:
    if not conteudo_csv or not conteudo_csv.strip():
        return []

    linhas_nao_vazias = [ln for ln in conteudo_csv.splitlines() if ln.strip()]
    if not linhas_nao_vazias:
        return []

    delimitador = detectar_delimitador_csv("\n".join(linhas_nao_vazias[:10]))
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


def extrair_codigos_pdf(conteudo_bytes: bytes, apenas_br: bool = True) -> list[str]:
    reader = PdfReader(BytesIO(conteudo_bytes))
    texto_total = "\n".join(pag.extract_text() or "" for pag in reader.pages)

    if apenas_br:
        return re.findall(r"\bBR[A-Z0-9]{6,20}\b", texto_total.upper())

    return [ln.strip() for ln in re.split(r"[\s,;]+", texto_total) if ln.strip()]


def processar_codigos(
    raw_text: str,
    raw_csv_colado: str,
    uploaded_planilha,
    uploaded_pdf,
    filtrar_pdf_br: bool,
    padronizar: bool,
    tirar_dup: bool,
) -> tuple[list[str], int]:
    itens_brutos = []

    if raw_text and raw_text.strip():
        for parte in re.split(r"[\s,;]+", raw_text.strip()):
            if parte.strip():
                itens_brutos.append(parte.strip())

    if uploaded_planilha is not None:
        nome_arq = uploaded_planilha.name.lower()
        conteudo_bytes = uploaded_planilha.getvalue()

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

    if uploaded_pdf is not None and TEM_PYPDF:
        itens_brutos.extend(
            extrair_codigos_pdf(uploaded_pdf.getvalue(), apenas_br=filtrar_pdf_br)
        )

    codigos = []
    vistos = set()
    removidos_duplicados = 0

    for item in itens_brutos:
        parte = item.strip()
        if not parte:
            continue
        if padronizar:
            parte = parte.upper()

        if tirar_dup:
            if parte in vistos:
                removidos_duplicados += 1
                continue
            vistos.add(parte)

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
    passo_ui = 1 if total <= 80 else max(1, total // 50)

    for idx, codigo in enumerate(codigos):
        if idx == 0 or (idx + 1) % passo_ui == 0 or idx == total - 1:
            pct = int(((idx + 1) / max(total, 1)) * 100)
            codigo_seguro = html.escape(codigo)
            container_animacao.markdown(
                f"""
                <div class="qr-spinner-box">
                    <div class="qr-ring"></div>
                    <div class="qr-spinner-texto">
                        <div><strong>Bipando e montando QR {idx + 1} de {total}</strong> ({pct}%)</div>
                        <div class="qr-spinner-sub">Código atual: <code>{codigo_seguro}</code> • Grade A4 3×5</div>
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


def gerar_script_autobip(
    codigos: list[str],
    pausa_padrao: float,
    atraso_padrao: int,
    limpar_antes: bool,
    usar_backspace: bool,
) -> bytes:
    conteudo = (
        TEMPLATE_SCRIPT_AUTOBIP.replace("__CODIGOS__", repr(codigos))
        .replace("__PAUSA__", f"{float(pausa_padrao):.2f}")
        .replace("__ATRASO__", str(int(atraso_padrao)))
        .replace("__CTRL_A__", repr(bool(limpar_antes)))
        .replace("__BACKSPACE__", repr(bool(usar_backspace)))
    )
    return conteudo.encode("utf-8")


def checar_suporte_local() -> tuple[bool, str]:
    try:
        import pyautogui  # noqa: F401
        import pyperclip  # noqa: F401

        return True, ""
    except Exception as exc:
        return False, str(exc)


def executar_autobip_local(
    lote: list[str],
    inicio_real: int,
    total_geral: int,
    atraso_inicial: int,
    pausa: float,
    selecionar_tudo: bool,
    apagar_antes: bool,
    container_animacao,
):
    import pyautogui
    import pyperclip

    pyautogui.FAILSAFE = True
    tecla_mod = "command" if sys.platform == "darwin" else "ctrl"

    for seg in range(atraso_inicial, 0, -1):
        container_animacao.markdown(
            f"""
            <div class="qr-spinner-box">
                <div class="qr-ring"></div>
                <div class="qr-spinner-texto">
                    <div><strong>Começando em {seg}s...</strong></div>
                    <div class="qr-spinner-sub">Clique agora no campo <code>SPX TN</code> na janela da direita.</div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        time.sleep(1)

    idx_real = inicio_real
    codigo = lote[0]
    try:
        for offset, codigo in enumerate(lote):
            idx_real = inicio_real + offset
            pct = int(((offset + 1) / max(len(lote), 1)) * 100)
            codigo_seguro = html.escape(codigo)
            container_animacao.markdown(
                f"""
                <div class="qr-spinner-box">
                    <div class="qr-ring"></div>
                    <div class="qr-spinner-texto">
                        <div><strong>Enviando item {idx_real} de {total_geral}</strong> ({pct}% deste disparo)</div>
                        <div class="qr-spinner-sub">Código: <code>{codigo_seguro}</code> • Mouse no canto sup. esquerdo aborta</div>
                    </div>
                </div>
                """,
                unsafe_allow_html=True,
            )
            pyperclip.copy(codigo)
            if selecionar_tudo:
                pyautogui.hotkey(tecla_mod, "a")
            if apagar_antes:
                pyautogui.press("backspace")
            pyautogui.hotkey(tecla_mod, "v")
            pyautogui.press("enter")
            time.sleep(pausa)
    except pyautogui.FailSafeException:
        container_animacao.warning(
            f"Abortado (mouse no canto superior esquerdo) no item {idx_real}/{total_geral} "
            f"(`{codigo}`). Para retomar, ajuste 'Começar do item nº' para **{idx_real}**."
        )
        return

    container_animacao.success(
        f"Disparo finalizado! {len(lote)} código(s) enviados (até o nº {idx_real}). "
        "Confira o contador de recebidos/pendentes na tela."
    )


# Opções gerais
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

# Abas de entrada
aba_colar, aba_planilha, aba_pdf = st.tabs(
    [
        "Colar códigos direto",
        "Planilha CSV / Excel XLSX (Só Coluna A)",
        "Reaproveitar PDF gerado",
    ]
)

texto_br = ""
csv_colado = ""
arquivo_planilha = None
arquivo_pdf = None
filtrar_pdf_br = True

with aba_colar:
    st.caption(
        "Cole seus códigos BR abaixo (um por linha, separados por espaço ou vírgula):"
    )
    texto_br = st.text_area(
        "Códigos BR",
        height=170,
        placeholder="BR123456789BR\nBR987654321BR\n...",
    )

with aba_planilha:
    st.caption(
        "O leitor pega **apenas a Coluna A** (ignora Coluna B, C, etc.). Envie "
        "uma planilha `.xlsx` (Excel) ou `.csv`, ou cole linhas CSV abaixo:"
    )
    arquivo_planilha = st.file_uploader(
        "Enviar planilha Excel (.xlsx) ou CSV (.csv) — lê apenas a Coluna A",
        type=["xlsx", "csv"],
    )
    csv_colado = st.text_area(
        "Ou cole linhas da planilha CSV aqui (lê apenas a Coluna A)",
        height=140,
        placeholder="BR123456789BR,Entregue,10/12\nBR987654321BR;Pendente;11/12",
    )

with aba_pdf:
    if TEM_PYPDF:
        st.caption(
            "Envie um PDF já gerado anteriormente para extrair os códigos em texto "
            "(para baixar `.txt`, gerar outro PDF ou auto-bipar)."
        )
        arquivo_pdf = st.file_uploader("Enviar PDF (.pdf)", type=["pdf"])
        filtrar_pdf_br = st.checkbox(
            "Extrair apenas códigos no padrão BR",
            value=True,
            help="Ignora textos soltos do PDF e captura apenas itens no formato BR...",
        )
    else:
        st.info(
            "Para ler PDFs diretamente aqui, instale a biblioteca `pypdf` "
            "(adicione `pypdf` ao `requirements.txt` ou rode `pip install pypdf`)."
        )

# Processamento
codigos_processados = []
qtd_duplicados = 0
erro_leitura = None

try:
    codigos_processados, qtd_duplicados = processar_codigos(
        texto_br,
        csv_colado,
        arquivo_planilha,
        arquivo_pdf,
        filtrar_pdf_br,
        limpar_padronizar,
        remover_duplicados,
    )
except Exception as exc:
    erro_leitura = str(exc)

if erro_leitura:
    st.error(f"Não foi possível ler os dados enviados: {erro_leitura}")

qtd_codigos = len(codigos_processados)
qtd_paginas = (qtd_codigos + 14) // 15 if qtd_codigos > 0 else 0
assinatura_lista = hashlib.md5(
    "\n".join(codigos_processados).encode("utf-8")
).hexdigest()

c1, c2, c3 = st.columns(3)
c1.metric("Códigos prontos", qtd_codigos)
c2.metric("Folhas A4 (3×5)", qtd_paginas)
c3.metric("Duplicados removidos", qtd_duplicados if remover_duplicados else 0)

if validar_br and codigos_processados:
    fora_padrao = [c for c in codigos_processados if not parece_codigo_br(c)]
    if fora_padrao:
        st.warning(
            f"Atenção: {len(fora_padrao)} item(ns) parecem fora do padrão BR: "
            f"{', '.join(fora_padrao[:10])}"
            f"{'...' if len(fora_padrao) > 10 else ''}"
        )

# Geração do PDF com persistência na sessão
if st.button("Gerar PDF", type="primary"):
    if not codigos_processados:
        st.error("Cole códigos ou envie uma planilha/PDF antes de gerar o PDF.")
    else:
        anim_area = st.empty()
        pdf_bytes = gerar_pdf_a4_3x5(codigos_processados, anim_area)
        time.sleep(0.3)
        anim_area.success(
            f"PDF pronto! {qtd_codigos} código(s) em {qtd_paginas} folha(s) A4."
        )
        st.session_state["pdf_bytes"] = pdf_bytes
        st.session_state["pdf_nome"] = (
            f"qr_br_{datetime.now().strftime('%Y-%m-%d_%H-%M')}.pdf"
        )
        st.session_state["pdf_assinatura"] = assinatura_lista

tem_pdf_atual = (
    st.session_state.get("pdf_bytes") is not None
    and st.session_state.get("pdf_assinatura") == assinatura_lista
    and qtd_codigos > 0
)

# Configurações e automação (Auto-Bipar)
with st.expander("Auto-Bipar no SPX (Local ou baixar script pronto)", expanded=False):
    suporte_local, motivo_sem_suporte = checar_suporte_local()

    if not suporte_local:
        st.info(
            "Este ambiente não tem acesso direto ao teclado do seu PC (normal no "
            "Streamlit Cloud). Use o botão **Baixar script auto-bip (.py)** abaixo "
            "e rode na sua máquina, ou rode este app localmente com "
            "`pip install pyautogui pyperclip pypdf` e `streamlit run gerador_qr_br.py`."
        )

    col_b1, col_b2 = st.columns(2)
    with col_b1:
        atraso_inicial = st.number_input(
            "Atraso inicial para clicar no campo (s)",
            min_value=1,
            max_value=30,
            value=5,
            step=1,
        )
        inicio_bip = st.number_input(
            "Começar do item nº",
            min_value=1,
            max_value=max(qtd_codigos, 1),
            value=1,
            step=1,
        )
    with col_b2:
        pausa_enter = st.number_input(
            "Pausa entre cada Enter (s)",
            min_value=0.1,
            max_value=5.0,
            value=0.6,
            step=0.1,
            format="%.1f",
        )
        limite_bip = st.number_input(
            "Limite neste disparo (0 = todos)",
            min_value=0,
            max_value=max(qtd_codigos, 1),
            value=0,
            step=1,
            help="Bom para testar com 5 códigos antes de soltar o lote inteiro.",
        )

    col_ck1, col_ck2 = st.columns(2)
    with col_ck1:
        usar_ctrl_a = st.checkbox("Selecionar tudo antes de colar (Ctrl+A)", value=True)
    with col_ck2:
        usar_backspace = st.checkbox("Pressionar Backspace antes de colar", value=False)

    inicio_idx = min(int(inicio_bip), qtd_codigos) if qtd_codigos > 0 else 1
    lote_bip = codigos_processados[inicio_idx - 1 :] if qtd_codigos > 0 else []
    if int(limite_bip) > 0:
        lote_bip = lote_bip[: int(limite_bip)]

    if lote_bip:
        fim_idx = inicio_idx + len(lote_bip) - 1
        st.caption(
            f"Pronto para enviar **{len(lote_bip)} código(s)** "
            f"(do nº **{inicio_idx}**: `{lote_bip[0]}` ao nº **{fim_idx}**: `{lote_bip[-1]}`)."
        )

    if st.button(
        "Disparar no SPX (modo local)",
        type="primary",
        disabled=(not suporte_local or not lote_bip),
        key="btn_disparar_spx",
    ):
        area_bip = st.empty()
        executar_autobip_local(
            lote=lote_bip,
            inicio_real=inicio_idx,
            total_geral=qtd_codigos,
            atraso_inicial=int(atraso_inicial),
            pausa=float(pausa_enter),
            selecionar_tudo=usar_ctrl_a,
            apagar_antes=usar_backspace,
            container_animacao=area_bip,
        )

    st.caption(
        "Dica: no modo local, jogar o mouse para o canto superior esquerdo aborta na hora. "
        "Teste com 5 códigos primeiro e confira o contador de recebidos/pendentes ao final."
    )

# Barra de downloads
if qtd_codigos > 0:
    carimbo = datetime.now().strftime("%Y-%m-%d_%H-%M")
    txt_bytes = ("\n".join(codigos_processados) + "\n").encode("utf-8")
    script_bytes = gerar_script_autobip(
        codigos_processados,
        pausa_padrao=float(pausa_enter),
        atraso_padrao=int(atraso_inicial),
        limpar_antes=usar_ctrl_a,
        usar_backspace=usar_backspace,
    )

    st.markdown("**Downloads**")
    col_dl1, col_dl2, col_dl3 = st.columns(3)
    with col_dl1:
        if tem_pdf_atual:
            st.download_button(
                label="Baixar PDF (A4 - 3×5)",
                data=st.session_state["pdf_bytes"],
                file_name=st.session_state["pdf_nome"],
                mime="application/pdf",
            )
        else:
            st.caption("Clique em **Gerar PDF** para liberar o arquivo PDF.")
    with col_dl2:
        st.download_button(
            label="Baixar lista limpa (.txt)",
            data=txt_bytes,
            file_name=f"codigos_br_{carimbo}.txt",
            mime="text/plain",
        )
    with col_dl3:
        st.download_button(
            label="Baixar script auto-bip (.py)",
            data=script_bytes,
            file_name=f"auto_bipar_br_{carimbo}.py",
            mime="text/x-python",
        )
