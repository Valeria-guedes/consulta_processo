from datetime import datetime
from io import BytesIO
from pathlib import Path
import re
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright
import streamlit as st

import consultar_processo as cp

st.set_page_config(page_title="Consulta SIGP - Processos de Pagamentos", layout="centered")
st.title("Consulta de Processos no SIGP")
st.write(
    "Aba **Processos de pagamentos** — linhas **3 a 56**, a partir de **08/2026**, "
    "pulando **FATURAMENTO OK** e atualizando **SITUAÇÃO** e **DATA** (com hora)."
)

BASE_DIR = Path(__file__).resolve().parent
BANCO_PADRAO = BASE_DIR / "estado_processos.sqlite3"

arquivo_enviado = st.file_uploader("Escolha a planilha (.xlsx)", type=["xlsx"])

col_b1, col_b2, col_b3 = st.columns(3)
navegador = col_b1.selectbox("Navegador", ["msedge", "chromium", "chrome"], index=0)
modo_visivel = col_b2.checkbox("Mostrar navegador", value=False)
timeout_seg = int(col_b3.number_input("Timeout (s)", min_value=10, max_value=180, value=45, step=5))

formato_situacao = st.selectbox(
    "O que gravar na coluna SITUAÇÃO",
    [
        "Último destino (ex.: TESOURARIA / FATURAMENTO)",
        "Situação do portal + último destino",
        "Apenas situação do portal",
    ],
    index=0,
)

incluir_coluna_hora = st.checkbox(
    "Preencher também uma coluna HORA separada ao lado de DATA",
    value=False,
)

COMPETENCIAS = {
    "Mês 08/2026 (AU / AV / AW)": {"proc": 47, "sit": 48, "data": 49},
    "Mês 09/2026 — 107 (AX / AY / AZ)": {"proc": 50, "sit": 51, "data": 52},
    "Mês 09/2026 — 102 (BA / BB / BC)": {"proc": 53, "sit": 54, "data": 55},
}

TEXTOS_IGNORAR = ("NÃO TEM", "NAO TEM", "NÃO ATENDE", "NAO ATENDE")


def tem_valor(valor) -> bool:
    if valor is None:
        return False
    texto = str(valor).strip()
    return texto != "" and texto.upper() != "NONE"


def normalizar_numero_processo(valor) -> str:
    if isinstance(valor, float) and valor.is_integer():
        return str(int(valor))
    texto = str(valor).strip()
    digitos = re.sub(r"\D", "", texto)
    return digitos if len(digitos) == 10 else texto


def formatar_situacao_retorno(retorno: dict, modo: str) -> str:
    sit_portal = (retorno.get("situacao_portal") or "").strip()
    ult_mov = retorno.get("ultima_movimentacao")
    if not ult_mov and retorno.get("movimentacoes_mais_recentes"):
        ult_mov = retorno["movimentacoes_mais_recentes"][0]

    destino = ((ult_mov or {}).get("destino") or "").strip()
    sit_mov = ((ult_mov or {}).get("situacao") or "").strip()

    if modo == "Apenas situação do portal":
        return sit_portal or sit_mov or destino or "Sem situação"
    if modo == "Situação do portal + último destino":
        partes = [p for p in (sit_portal, destino) if p]
        return " - ".join(dict.fromkeys(partes)) or sit_mov or "Sem situação"
    return destino or sit_portal or sit_mov or "Sem situação"


def abrir_pagina_sigp(playwright_inst, navegador_nome: str, visivel: bool, timeout_s: int):
    kwargs = {"headless": not visivel}
    if navegador_nome != "chromium":
        kwargs["channel"] = navegador_nome
    browser = playwright_inst.chromium.launch(**kwargs)
    page = browser.new_page()
    page.set_default_timeout(timeout_s * 1000)
    page.goto(cp.PORTAL, wait_until="domcontentloaded")
    page.wait_for_selector('[nat="ConsultarAndamentoProcessoProcesso"] input', timeout=timeout_s * 1000)
    return browser, page


if arquivo_enviado is not None:
    wb = load_workbook(arquivo_enviado)

    aba_alvo = next(
        (nome for nome in wb.sheetnames if "processos de pagamentos" in nome.strip().lower()),
        wb.sheetnames[0],
    )
    ws = wb[aba_alvo]
    st.caption(f"Aba carregada: **{aba_alvo}**")

    col_cfg1, col_cfg2, col_cfg3 = st.columns([2, 1, 1])
    competencia_escolhida = col_cfg1.selectbox(
        "Competência (PROCESSO MÊS / SITUAÇÃO / DATA)",
        list(COMPETENCIAS.keys()),
        index=0,
    )
    linha_inicio = int(col_cfg2.number_input("Linha inicial", min_value=3, max_value=56, value=3, step=1))
    linha_fim = int(col_cfg3.number_input("Linha final", min_value=3, max_value=56, value=56, step=1))

    cols = COMPETENCIAS[competencia_escolhida]
    col_ups = 2
    col_proc = cols["proc"]
    col_sit = cols["sit"]
    col_data = cols["data"]
    col_hora = col_data + 1 if incluir_coluna_hora else None

    if incluir_coluna_hora and col_hora is not None:
        if not tem_valor(ws.cell(row=2, column=col_hora).value):
            ws.cell(row=2, column=col_hora).value = "HORA"

    pendentes = []
    pulados_ok = 0
    sem_processo = 0

    for linha in range(linha_inicio, linha_fim + 1):
        ups_val = ws.cell(row=linha, column=col_ups).value
        proc_val = ws.cell(row=linha, column=col_proc).value
        sit_val = ws.cell(row=linha, column=col_sit).value

        if not tem_valor(proc_val):
            sem_processo += 1
            continue

        bruto_str = str(proc_val).strip()
        if any(bruto_str.upper().startswith(prefixo) for prefixo in TEXTOS_IGNORAR):
            sem_processo += 1
            continue

        protocolo = normalizar_numero_processo(proc_val)
        if not re.fullmatch(r"[0-9]{10}", protocolo):
            sem_processo += 1
            continue

        situacao_atual = str(sit_val).strip().upper() if tem_valor(sit_val) else ""
        if situacao_atual == "FATURAMENTO OK":
            pulados_ok += 1
            continue

        pendentes.append({
            "linha": linha,
            "ups": str(ups_val).strip() if tem_valor(ups_val) else f"Linha {linha}",
            "protocolo": protocolo,
        })

    m1, m2, m3 = st.columns(3)
    m1.metric("Para consultar no SIGP", len(pendentes))
    m2.metric("Pulados (FATURAMENTO OK)", pulados_ok)
    m3.metric("Sem processo / Ignorados", sem_processo)

    if len(pendentes) == 0:
        st.info("Nenhum processo pendente de consulta no intervalo selecionado.")
    elif st.button("Iniciar consulta no SIGP"):
        fluxo = cp.carregar_fluxo(cp.CONFIG_PADRAO, "pagamento")
        banco = cp.abrir_banco(BANCO_PADRAO)

        barra = st.progress(0)
        status_msg = st.empty()
        log_box = st.empty()
        logs = []
        total = len(pendentes)

        try:
            with sync_playwright() as p:
                browser, page = abrir_pagina_sigp(p, navegador, modo_visivel, timeout_seg)
                try:
                    for indice, item in enumerate(pendentes, start=1):
                        linha = item["linha"]
                        protocolo = item["protocolo"]
                        ups = item["ups"]

                        status_msg.info(f"Consultando {indice}/{total}: **{protocolo}** — {ups} (Linha {linha})...")

                        try:
                            processo_dados, historico_dados = cp.consultar_na_sessao(
                                page, protocolo, timeout=timeout_seg
                            )
                            retorno = cp.comparar_e_salvar(banco, protocolo, processo_dados, historico_dados, fluxo)
                            texto_situacao = formatar_situacao_retorno(retorno, formato_situacao)
                        except cp.FalhaConsulta as exc:
                            if exc.resultado == "nao_encontrado":
                                texto_situacao = "NÃO ENCONTRADO NO SIGP"
                            elif exc.resultado == "restrito":
                                texto_situacao = "ACESSO RESTRITO / SIGILOSO"
                            else:
                                texto_situacao = f"Erro SIGP: {exc}"
                        except Exception as exc:
                            texto_situacao = f"Erro ({type(exc).__name__}): {exc}"

                        agora = datetime.now()
                        data_hora_str = agora.strftime("%d/%m/%Y %H:%M")

                        ws.cell(row=linha, column=col_sit).value = texto_situacao
                        ws.cell(row=linha, column=col_data).value = data_hora_str
                        if incluir_coluna_hora and col_hora is not None:
                            ws.cell(row=linha, column=col_hora).value = agora.strftime("%H:%M")

                        logs.append(f"[{indice}/{total}] L{linha} | {protocolo} | {ups} -> {texto_situacao} ({data_hora_str})")
                        barra.progress(indice / total)
                        log_box.text_area("Log da consulta", value="\n".join(logs), height=250)
                finally:
                    browser.close()
        finally:
            banco.close()

        status_msg.success("Consulta concluída! A planilha atualizada está pronta para download.")

        buffer = BytesIO()
        wb.save(buffer)
        buffer.seek(0)

        nome_saida = f"processos_pagamentos_08_2026_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        st.download_button(
            label="Baixar planilha atualizada (.xlsx)",
            data=buffer,
            file_name=nome_saida,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )