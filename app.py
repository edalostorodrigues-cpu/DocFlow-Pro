import io
import re
from datetime import datetime
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
import pandas as pd
import pdfplumber
from pypdf import PdfReader
import streamlit as st


# ==============================================================================
# CONFIGURAÇÃO DA PÁGINA & IDENTIDADE VISUAL
# ==============================================================================
st.set_page_config(
    page_title="DocFlow Pro • Extrator Inteligente de Documentos",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    .block-container { padding-top: 1.5rem; padding-bottom: 2rem; }
    div[data-testid="stMetric"] {
        background-color: #111827;
        border: 1px solid #1f2937;
        padding: 14px 18px;
        border-radius: 10px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# ==============================================================================
# FUNÇÕES DE NORMALIZAÇÃO E EXTRAÇÃO ROBUSTA
# ==============================================================================
def normalizar_moeda_br(texto: str) -> float | None:
    """Converte strings monetárias brasileiras para float com tratamento de sinal D/C."""
    if not texto:
        return None
    sinal = 1.0
    texto_upper = texto.upper().strip()
    if texto_upper.endswith("D") or texto_upper.startswith("-") or "(-)" in texto_upper:
        sinal = -1.0

    limpo = re.sub(r"[^\d,\.]", "", texto_upper)
    if not limpo:
        return None

    if "," in limpo and "." in limpo:
        if limpo.rfind(",") > limpo.rfind("."):
            limpo = limpo.replace(".", "").replace(",", ".")
        else:
            limpo = limpo.replace(",", "")
    elif "," in limpo:
        limpo = limpo.replace(",", ".")

    try:
        valor = float(limpo) * sinal
        return round(valor, 2)
    except ValueError:
        return None


def detectar_categoria_linha(linha: str, valor: float) -> str:
    """Classifica automaticamente o lançamento com base em palavras-chave."""
    t = linha.lower()
    if any(k in t for k in ["pix enviado", "pix recebido", "pix", "ted", "doc", "transferencia", "transferência"]):
        return "Transferência / PIX"
    if any(k in t for k in ["boleto", "liq", "pagamento", "fatura", "guia", "darf", "gps", "das"]):
        return "Boleto / Tributo"
    if any(k in t for k in ["tarifa", "iof", "juros", "encargo", "anuidade", "taxa"]):
        return "Tarifa / Encargo"
    if any(k in t for k in ["nota fiscal", "nf-e", "nfs-e", "danfe", "servico", "serviço", "venda"]):
        return "Nota Fiscal / Serviço"
    if any(k in t for k in ["cartao", "cartão", "credito", "crédito", "debito", "débito", "compra"]):
        return "Cartão / Compra"
    return "Entrada" if valor > 0 else "Saída / Outros"


def extrair_texto_multipass(conteudo_bytes: bytes) -> list[tuple[int, str]]:
    """
    Extrai texto página a página usando pdfplumber (preserva layout tabular)
    com fallback automático para pypdf caso necessário.
    """
    paginas_texto: list[tuple[int, str]] = []

    try:
        with pdfplumber.open(io.BytesIO(conteudo_bytes)) as pdf:
            for idx, pagina in enumerate(pdf.pages, start=1):
                texto = pagina.extract_text(layout=True) or pagina.extract_text() or ""
                if texto.strip():
                    paginas_texto.append((idx, texto))
    except Exception:
        paginas_texto = []

    if not paginas_texto:
        try:
            leitor = PdfReader(io.BytesIO(conteudo_bytes))
            for idx, pagina in enumerate(leitor.pages, start=1):
                texto = pagina.extract_text() or ""
                if texto.strip():
                    paginas_texto.append((idx, texto))
        except Exception:
            pass

    return paginas_texto


def extrair_metadados_cabecalho(texto_completo: str) -> dict[str, str]:
    """Captura CNPJ/CPF principal e datas de referência no documento."""
    cnpjs = re.findall(r"\b\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2}\b", texto_completo)
    cpfs = re.findall(r"\b\d{3}\.\d{3}\.\d{3}-\d{2}\b", texto_completo)
    doc_principal = cnpjs[0] if cnpjs else (cpfs[0] if cpfs else "Não identificado")
    return {"documento_base": doc_principal}


def parsear_linhas_documento(
    nome_arquivo: str,
    paginas_texto: list[tuple[int, str]],
    ignorar_zerados: bool = True,
) -> list[dict[str, Any]]:
    """Analisa linhas, extrai datas, documentos, descrições, valores e classifica."""
    registros: list[dict[str, Any]] = []
    texto_total = "\n".join(t for _, t in paginas_texto)
    meta = extrair_metadados_cabecalho(texto_total)

    padrao_valor = re.compile(
        r"(?:R\$\s*)?-?\d{1,3}(?:\.\d{3})*,\d{2}(?:\s*[DCdc])?(?=\s|$|\))|(?:\(-\)\s*)?\d{1,3}(?:\.\d{3})*,\d{2}"
    )
    padrao_data = re.compile(r"\b(\d{2}/\d{2}/\d{4}|\d{2}/\d{2}/\d{2}|\d{4}-\d{2}-\d{2})\b")
    padrao_doc = re.compile(r"\b(\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2}|\d{3}\.\d{3}\.\d{3}-\d{2})\b")

    termos_ignorar = [
        "saldo anterior",
        "saldo atual",
        "saldo final",
        "total geral",
        "subtotal",
        "valor total da nota",
        "página ",
        "pagina ",
    ]

    data_corrente = ""

    for num_pag, texto in paginas_texto:
        for linha_bruta in texto.splitlines():
            linha = re.sub(r"\s+", " ", linha_bruta).strip()
            if len(linha) < 6:
                continue

            linha_lower = linha.lower()
            if any(termo in linha_lower for termo in termos_ignorar):
                continue

            match_data = padrao_data.search(linha)
            if match_data:
                data_corrente = match_data.group(1)

            matches_valores = list(padrao_valor.finditer(linha))
            if not matches_valores:
                continue

            # Em linhas de extrato com valor + saldo na mesma linha, pega o penúltimo se houver 2 valores e data
            if len(matches_valores) >= 2 and match_data:
                match_escolhido = matches_valores[-2]
            else:
                match_escolhido = matches_valores[-1]

            valor = normalizar_moeda_br(match_escolhido.group(0))
            if valor is None:
                continue
            if ignorar_zerados and valor == 0.0:
                continue

            match_doc = padrao_doc.search(linha)
            doc_linha = match_doc.group(1) if match_doc else meta["documento_base"]

            descricao = linha
            if match_data:
                descricao = descricao.replace(match_data.group(0), "", 1)
            if match_doc:
                descricao = descricao.replace(match_doc.group(0), "", 1)
            for mv in matches_valores:
                descricao = descricao.replace(mv.group(0), "", 1)

            descricao = re.sub(r"R\$", "", descricao)
            descricao = re.sub(r"\s{2,}", " ", descricao).strip(" -|•:\t")
            if not descricao:
                descricao = "Lançamento identificado"

            categoria = detectar_categoria_linha(linha, valor)
            status = "Validado" if data_corrente else "Conferir Data"

            registros.append(
                {
                    "Arquivo": nome_arquivo,
                    "Página": num_pag,
                    "Data": data_corrente,
                    "CPF/CNPJ": doc_linha,
                    "Categoria": categoria,
                    "Descrição": descricao[:160],
                    "Valor (R$)": valor,
                    "Tipo": "Entrada (+)" if valor > 0 else "Saída (-)",
                    "Status": status,
                }
            )

    return registros


def gerar_excel_formatado(df: pd.DataFrame) -> bytes:
    """Gera planilha Excel executiva com 3 abas, formatação monetária e auto-ajuste de colunas."""
    buffer = io.BytesIO()

    resumo_arquivo = (
        df.groupby("Arquivo", dropna=False)
        .agg(
            Qtd_Itens=("Valor (R$)", "count"),
            Entradas=("Valor (R$)", lambda s: round(s[s > 0].sum(), 2)),
            Saidas=("Valor (R$)", lambda s: round(s[s < 0].sum(), 2)),
            Saldo_Liquido=("Valor (R$)", "sum"),
        )
        .reset_index()
    )

    resumo_categoria = (
        df.groupby("Categoria", dropna=False)
        .agg(
            Qtd_Itens=("Valor (R$)", "count"),
            Total_R=("Valor (R$)", "sum"),
        )
        .sort_values(by="Total_R", ascending=False)
        .reset_index()
    )

    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Lancamentos_Extraidos", index=False)
        resumo_arquivo.to_excel(writer, sheet_name="Resumo_Por_Arquivo", index=False)
        resumo_categoria.to_excel(writer, sheet_name="Resumo_Por_Categoria", index=False)

        wb = writer.book
        header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)

        for nome_aba in wb.sheetnames:
            ws = wb[nome_aba]
            ws.freeze_panes = "A2"

            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")

            for col in ws.columns:
                max_len = 0
                col_letter = col[0].column_letter
                header_val = str(col[0].value or "")
                is_currency = any(k in header_val for k in ["Valor", "Entradas", "Saidas", "Saldo", "Total"])

                for cell in col:
                    val_str = str(cell.value or "")
                    if len(val_str) > max_len:
                        max_len = len(val_str)
                    if cell.row > 1 and is_currency and isinstance(cell.value, (int, float)):
                        cell.number_format = 'R$ #,##0.00;[Red]-R$ #,##0.00;"-"'

                ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 52)

    buffer.seek(0)
    return buffer.getvalue()


# ==============================================================================
# INTERFACE PRINCIPAL DO USUÁRIO
# ==============================================================================
with st.sidebar:
    st.title("⚡ DocFlow Pro")
    st.caption("Automação de Documentos para Planilha")
    st.markdown("---")

    ignorar_zeros = st.checkbox("Ignorar valores R$ 0,00", value=True)
    remover_duplicados = st.checkbox("Remover linhas idênticas duplicadas", value=True)
    filtro_tipo = st.selectbox("Filtrar movimentação", ["Todos", "Entrada (+)", "Saída (-)"])
    filtro_status = st.selectbox("Filtrar status", ["Todos", "Validado", "Conferir Data"])

    st.markdown("---")
    st.info(
        "**Formatos suportados:**\n"
        "- Extratos Bancários (PDF)\n"
        "- Notas Fiscais / DANFE / NFS-e\n"
        "- Comprovantes Pix / Boletos\n"
        "- Relatórios e Recibos em PDF"
    )

st.title("Extrator Automático de PDFs para Planilha")
st.markdown(
    "Transforme lotes de PDFs, extratos, notas e comprovantes em **planilhas Excel formatadas e auditadas** em segundos."
)

arquivos_enviados = st.file_uploader(
    "Arraste e solte seus arquivos PDF aqui (aceita múltiplos arquivos de uma vez)",
    type=["pdf"],
    accept_multiple_files=True,
)

if arquivos_enviados:
    todos_registros: list[dict[str, Any]] = []
    arquivos_sem_texto: list[str] = []

    progresso = st.progress(0, text="Processando documentos...")
    total_arqs = len(arquivos_enviados)

    for idx, arquivo in enumerate(arquivos_enviados, start=1):
        progresso.progress(idx / total_arqs, text=f"Lendo {arquivo.name} ({idx}/{total_arqs})...")
        bytes_pdf = arquivo.getvalue()
        paginas = extrair_texto_multipass(bytes_pdf)

        if not paginas:
            arquivos_sem_texto.append(arquivo.name)
            continue

        itens = parsear_linhas_documento(
            nome_arquivo=arquivo.name,
            paginas_texto=paginas,
            ignorar_zerados=ignorar_zeros,
        )
        if not itens:
            arquivos_sem_texto.append(arquivo.name)
        else:
            todos_registros.extend(itens)

    progresso.empty()

    if arquivos_sem_texto:
        st.warning(
            "Arquivos sem valores identificáveis ou escaneados como imagem pura: "
            + ", ".join(arquivos_sem_texto)
        )

    if todos_registros:
        df = pd.DataFrame(todos_registros)

        if remover_duplicados:
            df = df.drop_duplicates(subset=["Arquivo", "Data", "Descrição", "Valor (R$)"]).reset_index(drop=True)

        if filtro_tipo != "Todos":
            df = df[df["Tipo"] == filtro_tipo]
        if filtro_status != "Todos":
            df = df[df["Status"] == filtro_status]

        total_entradas = float(df[df["Valor (R$)"] > 0]["Valor (R$)"].sum())
        total_saidas = float(df[df["Valor (R$)"] < 0]["Valor (R$)"].sum())
        saldo_liquido = float(df["Valor (R$)"].sum())

        def fmt_brl(v: float) -> str:
            return f"R$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Registros Extraídos", f"{len(df)}")
        m2.metric("Total Entradas (+)", fmt_brl(total_entradas))
        m3.metric("Total Saídas (-)", fmt_brl(total_saidas))
        m4.metric("Saldo / Soma Líquida", fmt_brl(saldo_liquido))

        st.markdown("### Conferência e Edição Rápida")
        st.caption("Clique em qualquer célula abaixo se desejar ajustar uma descrição, categoria ou valor antes de baixar.")

        df_final = st.data_editor(
            df,
            num_rows="dynamic",
            use_container_width=True,
            hide_index=True,
            column_config={
                "Valor (R$)": st.column_config.NumberColumn("Valor (R$)", format="R$ %.2f"),
                "Página": st.column_config.NumberColumn("Pág.", width="small"),
            },
        )

        st.markdown("### Exportar Resultado")
        timestamp = datetime.now().strftime("%Y%m%d_%H%M")
        col_btn1, col_btn2 = st.columns(2)

        with col_btn1:
            excel_data = gerar_excel_formatado(df_final)
            st.download_button(
                label="📥 Baixar Planilha Excel Completa (.xlsx)",
                data=excel_data,
                file_name=f"DocFlow_Extracao_{timestamp}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                type="primary",
            )

        with col_btn2:
            csv_data = df_final.to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig")
            st.download_button(
                label="📄 Baixar CSV Padronizado (.csv)",
                data=csv_data,
                file_name=f"DocFlow_Extracao_{timestamp}.csv",
                mime="text/csv",
                use_container_width=True,
            )
    else:
        st.error("Nenhum lançamento financeiro foi detectado nos filtros selecionados.")
else:
    st.info("👆 Envie um ou mais PDFs acima para iniciar a extração automática.")
