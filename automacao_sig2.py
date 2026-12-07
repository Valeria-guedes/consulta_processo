from datetime import datetime, timedelta
from email.mime.text import MIMEText
import os
from pathlib import Path
import re
import shutil
import smtplib
import time
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright

import consultar_processo as cp

BASE_DIR = Path(__file__).resolve().parent
BANCO_PATH = BASE_DIR / "estado_processos_teste.sqlite3"
PASTA_BACKUP = BASE_DIR / "backups_planilha"

PLANILHA_DRIVE = Path(
    os.environ.get(
        "SIGP_PLANILHA_PATH",
        r"G:\Meu Drive\SIG\consulta_processo.xlsx",
    )
)

LINHA_INICIO = 3
LINHA_FIM_MINIMA = 60
COL_UPS = 2
QUANTIDADE_ULTIMOS_MESES = 8

HORAS_LIMITE_PARADO = 48
SITUACAO_ALERTA_EXCLUSIVA = "PROTOCOLO SMS"
TEXTOS_IGNORAR = ("NÃO TEM", "NAO TEM", "NÃO ATENDE", "NAO ATENDE")

SITUACOES_IGNORAR = {
    "FATURAMENTO OK",
    "AGUARDANDO EMPENHO",
    "PAGO",
    "FALTA CERTIDÕES",
    "FALTA CERTIDOES",
    "FAT. PG PARCIAL",
    "NÃO TEM PRODUÇÃO",
    "NAO TEM PRODUÇÃO",
}

PADRAO_PROCESSO_MES = re.compile(
    r"PROCESSO\s+M[ÊE]S\s*(?:102|107(?:/102)?)?\s*(\d{2})/(\d{4})(?:\s*(?:102|107(?:/102)?))?",
    re.IGNORECASE,
)

MAPA_DESTINO_LEGENDA = {
    "COORDENADORIA DE FATURAMENTO - DAC/SMS": "PROTOCOLO SMS",
    "COORDENACAO DE FATURAMENTO - DAC/SMS": "PROTOCOLO SMS",
    "COORDENAÇÃO DE FATURAMENTO - DAC/SMS": "PROTOCOLO SMS",
    "CHEFIA PROTOCOLO E CORRESPONDENCIA": "PROTOCOLO STFC",
    "CHEFIA PROTOCOLO E CORRESPONDÊNCIA": "PROTOCOLO STFC",
    "STFC - PROTOCOLO": "PROTOCOLO STFC",
    "STFC - DIRETORIA DE CONTROLE E GESTÃO": "CONTROLE E GESTÃO STFC",
    "STFC - DIRETORIA DE CONTROLE E GESTAO": "CONTROLE E GESTÃO STFC",
    "DIRETORIA CONTROLE E GESTAO STFC": "CONTROLE E GESTÃO STFC",
    "DIRETORIA CONTROLE E GESTÃO STFC": "CONTROLE E GESTÃO STFC",
    "STFC - DIRETORIA DE FISCALIZACAO": "FISCALIZAÇÃO STFC",
    "STFC - DIRETORIA DE FISCALIZAÇÃO": "FISCALIZAÇÃO STFC",
    "DIRETORIA DE FISCALIZACAO STFC": "FISCALIZAÇÃO STFC",
    "DIRETORIA DE FISCALIZAÇÃO STFC": "FISCALIZAÇÃO STFC",
    "NUCLEO DE TESOURARIA - SAUDE": "TESOURARIA",
    "NUCLEO DE TESOURARIA SAUDE": "TESOURARIA",
    "NÚCLEO DE TESOURARIA SAÚDE": "TESOURARIA",
    "COORDENADORIA DA F.M.S - SAUDE": "FMS",
    "DIRETORIA FUNDO MUNICIPAL DE SAUDE": "FMS",
    "DIRETORIA FUNDO MUNICIPAL DE SAÚDE": "FMS",
    "CORDENADORIA DE AUDITORIA - DAC/SMS": "AUDITORIA",
    "COORDENADORIA DE AUDITORIA - DAC/SMS": "AUDITORIA",
}

ETAPAS_APOS_ENTRADA = {
    "FISCALIZAÇÃO STFC",
    "CONTROLE E GESTÃO STFC",
    "FMS",
    "TESOURARIA",
    "AUDITORIA",
}

SMTP_HOST = os.environ.get("SMTP_HOST", "smtp.gmail.com")
SMTP_PORT = int(os.environ.get("SMTP_PORT", "587"))
SMTP_USER = os.environ.get("SMTP_USER", "valeriaguedescosta3@gmail.com")
SMTP_PASSWORD = os.environ.get("SMTP_PASSWORD", "")
EMAIL_DESTINO = os.environ.get("EMAIL_DESTINO", "valeriaguedescosta3@gmail.com")


def tem_valor(valor) -> bool:
    if valor is None:
        return False
    texto = str(valor).strip()
    return texto != "" and texto.upper() != "NONE"


def normalizar_texto_cabecalho(valor) -> str:
    if not tem_valor(valor):
        return ""
    return re.sub(r"\s+", " ", str(valor).strip()).upper()


def _normalizar_chave_setor(texto: str) -> str:
    return re.sub(r"\s+", " ", (texto or "").strip()).upper()


def _eh_coordenacao_faturamento_dac(destino_bruto: str) -> bool:
    chave = _normalizar_chave_setor(destino_bruto)
    return "COORDENACAO DE FATURAMENTO" in chave or "COORDENAÇÃO DE FATURAMENTO" in chave


def _eh_chefia_protocolo(destino_bruto: str) -> bool:
    chave = _normalizar_chave_setor(destino_bruto)
    return (
        "CHEFIA PROTOCOLO E CORRESPONDENCIA" in chave
        or "CHEFIA PROTOCOLO E CORRESPONDÊNCIA" in chave
    )


def _mapear_sigla_legenda(destino_bruto: str) -> str:
    chave = _normalizar_chave_setor(destino_bruto)
    if chave in MAPA_DESTINO_LEGENDA:
        return MAPA_DESTINO_LEGENDA[chave]
    for origem, sigla in MAPA_DESTINO_LEGENDA.items():
        if _normalizar_chave_setor(origem) in chave:
            return sigla
    return chave or "SEM DESTINO"


def _parse_data_hora_mov(mov: dict) -> datetime | None:
    for campo in ("data_hora", "dataHora", "data_movimentacao", "data"):
        val = mov.get(campo)
        if not val:
            continue
        s = str(val).strip()
        for fmt in (
            "%Y-%m-%dT%H:%M:%S",
            "%Y-%m-%d %H:%M:%S",
            "%Y-%m-%dT%H:%M",
            "%d/%m/%Y %H:%M",
            "%d/%m/%Y",
        ):
            try:
                return datetime.strptime(s[:19], fmt)
            except ValueError:
                continue
        try:
            return datetime.fromisoformat(s)
        except ValueError:
            continue
    return None


def _ordenar_historico_cronologico(retorno: dict) -> list[dict]:
    raw = None
    for chave_lista in ("historico", "movimentacoes", "movimentacoes_mais_recentes"):
        itens = retorno.get(chave_lista)
        if isinstance(itens, list) and itens:
            raw = [item for item in itens if isinstance(item, dict)]
            break

    if not raw:
        return []

    com_dt = [(idx, _parse_data_hora_mov(item), item) for idx, item in enumerate(raw)]
    validos = [(idx, dt) for idx, dt, _ in com_dt if dt is not None]

    if len(validos) >= 2 and validos[0][1] > validos[-1][1]:
        return list(reversed(raw))

    return raw


def _extrair_competencia_data(titulo_cabecalho: str) -> tuple[int, int] | None:
    m = PADRAO_PROCESSO_MES.search(titulo_cabecalho or "")
    if not m:
        return None
    mes = int(m.group(1))
    ano = int(m.group(2))
    if not (1 <= mes <= 12):
        return None
    return (ano, mes)


def descobrir_ultimos_blocos_competencia(
    ws,
    quantidade_meses: int = QUANTIDADE_ULTIMOS_MESES,
) -> list[dict]:
    candidatos = []
    for col in range(1, ws.max_column + 1):
        titulo_limpo = normalizar_texto_cabecalho(ws.cell(row=2, column=col).value)
        comp = _extrair_competencia_data(titulo_limpo)
        if comp is not None:
            ano, mes = comp
            nome_curto = re.sub(r"^PROCESSO\s+M[ÊE]S\s+", "", titulo_limpo).strip()
            candidatos.append(
                {
                    "col": col,
                    "nome": nome_curto or f"{mes:02d}/{ano}",
                    "comp": (ano, mes),
                }
            )

    if not candidatos:
        raise ValueError("Nenhuma coluna 'PROCESSO MÊS ...' foi encontrada na linha 2.")

    competencias_unicas = sorted({item["comp"] for item in candidatos})
    ultimas_competencias = set(competencias_unicas[-quantidade_meses:])

    cols_selecionadas = sorted(
        [item for item in candidatos if item["comp"] in ultimas_competencias],
        key=lambda x: (x["comp"], x["col"]),
    )

    todas_cols_proc = sorted(item["col"] for item in candidatos)
    blocos = []

    for item in cols_selecionadas:
        col_proc = item["col"]
        idx_geral = todas_cols_proc.index(col_proc)
        prox_proc = (
            todas_cols_proc[idx_geral + 1]
            if idx_geral + 1 < len(todas_cols_proc)
            else ws.max_column + 1
        )

        col_sit = None
        col_data = None
        col_hora = None

        for c in range(col_proc + 1, min(prox_proc, col_proc + 6)):
            cab = normalizar_texto_cabecalho(ws.cell(row=2, column=c).value)
            if col_sit is None and "SITUA" in cab:
                col_sit = c
            elif col_data is None and cab.startswith("DATA"):
                col_data = c
            elif col_hora is None and cab.startswith("HORA"):
                col_hora = c

        if col_sit is None:
            col_sit = col_proc + 1
        if col_data is None:
            col_data = col_sit + 1
        if col_hora is None:
            col_hora = col_data + 1

        if not tem_valor(ws.cell(row=2, column=col_sit).value):
            ws.cell(row=2, column=col_sit).value = "SITUAÇÃO"
        if not tem_valor(ws.cell(row=2, column=col_data).value):
            ws.cell(row=2, column=col_data).value = "DATA"
        if not tem_valor(ws.cell(row=2, column=col_hora).value):
            ws.cell(row=2, column=col_hora).value = "HORA"

        blocos.append(
            {
                "nome": item["nome"],
                "proc": col_proc,
                "sit": col_sit,
                "data": col_data,
                "hora": col_hora,
            }
        )

    return blocos


def normalizar_protocolo(valor) -> str:
    if isinstance(valor, float) and valor.is_integer():
        return str(int(valor))
    texto = str(valor).strip()
    digitos = re.sub(r"\D", "", texto)
    return digitos if len(digitos) == 10 else texto


def resolver_situacao_com_legenda(retorno: dict, destino_atual: str) -> str:
    cronologico = _ordenar_historico_cronologico(retorno)
    qtd_movs = len(cronologico)
    anteriores = cronologico[:-1] if qtd_movs > 1 else []

    destinos_anteriores = [
        (m.get("destino") or m.get("unidadeDestino") or "")
        for m in anteriores
    ]
    siglas_anteriores = [_mapear_sigla_legenda(d) for d in destinos_anteriores]
    ja_avancou = any(s in ETAPAS_APOS_ENTRADA for s in siglas_anteriores)

    if _eh_coordenacao_faturamento_dac(destino_atual):
        return "FATURAMENTO DAC/SMS" if ja_avancou else "AUTUADO"

    if _eh_chefia_protocolo(destino_atual):
        if ja_avancou:
            return "PROTOCOLO STFC (RETORNANDO)"
        if qtd_movs == 2:
            return "PROTOCOLO SMS"
        return "PROTOCOLO STFC (INICIANDO)"

    sigla_atual = _mapear_sigla_legenda(destino_atual)

    if sigla_atual == "PROTOCOLO SMS (RETORNANDO)":
        return "FATURAMENTO DAC/SMS"

    if sigla_atual == "PROTOCOLO SMS" and ja_avancou:
        return "FATURAMENTO DAC/SMS"

    if sigla_atual == "PROTOCOLO STFC":
        return "PROTOCOLO STFC (RETORNANDO)" if ja_avancou else "PROTOCOLO STFC (INICIANDO)"

    if ja_avancou and sigla_atual in siglas_anteriores and sigla_atual not in ETAPAS_APOS_ENTRADA:
        return f"{sigla_atual} (RETORNANDO)"

    return sigla_atual


def extrair_dados_ultima_movimentacao(retorno: dict, agora: datetime) -> dict:
    candidatos = []
    if isinstance(retorno.get("ultima_movimentacao"), dict):
        candidatos.append(retorno["ultima_movimentacao"])
    for lista_chave in ("movimentacoes_mais_recentes", "historico", "movimentacoes"):
        itens = retorno.get(lista_chave)
        if isinstance(itens, list):
            for item in itens:
                if isinstance(item, dict):
                    candidatos.append(item)

    ult_mov = None
    dt_mov = None

    if retorno.get("movimentacoes_mais_recentes"):
        primeiro = retorno["movimentacoes_mais_recentes"][0]
        if isinstance(primeiro, dict):
            ult_mov = primeiro
            dt_mov = _parse_data_hora_mov(primeiro)

    if ult_mov is None and isinstance(retorno.get("ultima_movimentacao"), dict):
        ult_mov = retorno["ultima_movimentacao"]
        dt_mov = _parse_data_hora_mov(ult_mov)

    if dt_mov is None:
        com_data = []
        for item in candidatos:
            parsed = _parse_data_hora_mov(item)
            if parsed is not None:
                com_data.append((parsed, item))
        if com_data:
            com_data.sort(key=lambda par: par[0], reverse=True)
            dt_mov, ult_mov = com_data[0]

    ult_mov = ult_mov or {}
    destino_bruto = (
        ult_mov.get("destino")
        or ult_mov.get("unidadeDestino")
        or retorno.get("situacao_portal")
        or "Sem destino"
    ).strip()

    situacao_legenda = resolver_situacao_com_legenda(retorno, destino_bruto)

    if dt_mov is not None:
        data_str = dt_mov.strftime("%d/%m/%Y")
        hora_str = dt_mov.strftime("%H:%M")
    else:
        dt_mov = agora
        data_str = agora.strftime("%d/%m/%Y")
        hora_str = agora.strftime("%H:%M")

    return {
        "situacao": situacao_legenda,
        "destino_bruto": destino_bruto,
        "data_str": data_str,
        "hora_str": hora_str,
        "dt_mov": dt_mov,
    }


def garantir_tabela_controle(banco) -> None:
    banco.execute(
        """
        CREATE TABLE IF NOT EXISTS controle_situacao_48h (
            chave_item TEXT PRIMARY KEY,
            protocolo TEXT NOT NULL,
            ups TEXT,
            competencia TEXT,
            situacao TEXT NOT NULL,
            desde_em TEXT NOT NULL,
            ultimo_alerta_em TEXT
        )
        """
    )


def avaliar_alerta_48h(
    banco,
    chave_item: str,
    protocolo: str,
    ups: str,
    competencia: str,
    situacao: str,
    dt_movimentacao: datetime,
    agora: datetime,
):
    situacao_norm = re.sub(r"\s+", " ", (situacao or "").strip()).upper()

    if situacao_norm in SITUACOES_IGNORAR or situacao_norm != SITUACAO_ALERTA_EXCLUSIVA:
        banco.execute("DELETE FROM controle_situacao_48h WHERE chave_item = ?", (chave_item,))
        return False, 0.0

    row = banco.execute(
        "SELECT situacao, desde_em, ultimo_alerta_em FROM controle_situacao_48h WHERE chave_item = ?",
        (chave_item,),
    ).fetchone()

    referencia_dt = dt_movimentacao if dt_movimentacao <= agora else agora
    referencia_iso = referencia_dt.isoformat(timespec="seconds")
    agora_iso = agora.isoformat(timespec="seconds")

    if row is None or re.sub(r"\s+", " ", row[0].strip()).upper() != situacao_norm:
        banco.execute(
            """
            INSERT INTO controle_situacao_48h (chave_item, protocolo, ups, competencia, situacao, desde_em, ultimo_alerta_em)
            VALUES (?, ?, ?, ?, ?, ?, NULL)
            ON CONFLICT(chave_item) DO UPDATE SET
                protocolo = excluded.protocolo,
                ups = excluded.ups,
                competencia = excluded.competencia,
                situacao = excluded.situacao,
                desde_em = excluded.desde_em,
                ultimo_alerta_em = NULL
            """,
            (chave_item, protocolo, ups, competencia, situacao, referencia_iso),
        )
        desde_em = referencia_dt
        ultimo_alerta_str = None
    else:
        _, desde_em_str, ultimo_alerta_str = row
        desde_em = datetime.fromisoformat(desde_em_str)
        if referencia_dt != desde_em:
            desde_em = referencia_dt
            banco.execute(
                "UPDATE controle_situacao_48h SET desde_em = ?, ultimo_alerta_em = NULL WHERE chave_item = ?",
                (desde_em.isoformat(timespec="seconds"), chave_item),
            )
            ultimo_alerta_str = None

    horas_parado = (agora - desde_em).total_seconds() / 3600.0
    if horas_parado < HORAS_LIMITE_PARADO:
        return False, horas_parado

    if ultimo_alerta_str:
        ultimo_alerta = datetime.fromisoformat(ultimo_alerta_str)
        if (agora - ultimo_alerta) < timedelta(hours=24):
            return False, horas_parado

    banco.execute(
        "UPDATE controle_situacao_48h SET ultimo_alerta_em = ? WHERE chave_item = ?",
        (agora_iso, chave_item),
    )
    return True, horas_parado


def enviar_email_alerta(alertas: list[dict]) -> None:
    if not alertas:
        return
    if not (SMTP_HOST and SMTP_USER and SMTP_PASSWORD and EMAIL_DESTINO):
        print("[AVISO E-MAIL] Configure SMTP_PASSWORD para envio automático. Alertas detectados:")
        for a in alertas:
            print(
                f"  - Processo {a['protocolo']} ({a['competencia']}) está em '{a['situacao']}' "
                f"há {a['horas']:.1f}h (desde {a['data_mov']} {a['hora_mov']})"
            )
        return

    linhas = [
        "Os seguintes processos em PROTOCOLO SMS estão há mais de 48 horas sem movimentação no SIGP:\n"
    ]
    for a in alertas:
        linhas.append(
            f"• Processo {a['protocolo']} | {a['competencia']} | UPS: {a['ups']}\n"
            f"  Situação: {a['situacao']}\n"
            f"  Última movimentação: {a['data_mov']} às {a['hora_mov']} (parado há {a['horas']:.1f}h)\n"
        )

    msg = MIMEText("\n".join(linhas), _charset="utf-8")
    msg["Subject"] = f"[SIGP] Alerta: {len(alertas)} processo(s) em PROTOCOLO SMS parado(s) há mais de 48h"
    msg["From"] = SMTP_USER
    msg["To"] = EMAIL_DESTINO

    with smtplib.SMTP(SMTP_HOST, SMTP_PORT, timeout=30) as server:
        server.starttls()
        server.login(SMTP_USER, SMTP_PASSWORD)
        server.send_message(msg)
    print(f"[E-MAIL] Alerta enviado com sucesso para {EMAIL_DESTINO} ({len(alertas)} processo(s)).")


def salvar_planilha_com_seguranca(wb, destino: Path, tentativas: int = 5) -> None:
    temp_path = destino.with_name(f".~tmp_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{destino.name}")
    wb.save(temp_path)
    ultimo_erro = None
    for _ in range(tentativas):
        try:
            os.replace(temp_path, destino)
            return
        except PermissionError as exc:
            ultimo_erro = exc
            time.sleep(1.5)
    raise PermissionError(
        f"Não foi possível substituir '{destino}'. A planilha atualizada foi salva em '{temp_path}'."
    ) from ultimo_erro


def executar_automacao(navegador="msedge", visivel=False, timeout_seg=45) -> None:
    print(f"[{datetime.now():%d/%m/%Y %H:%M:%S}] Iniciando automação...")
    if not PLANILHA_DRIVE.exists():
        raise FileNotFoundError(f"Planilha não encontrada em: {PLANILHA_DRIVE}")

    PASTA_BACKUP.mkdir(parents=True, exist_ok=True)
    carimbo_arq = datetime.now().strftime("%Y%m%d_%H%M%S")
    shutil.copy2(PLANILHA_DRIVE, PASTA_BACKUP / f"backup_{carimbo_arq}_{PLANILHA_DRIVE.name}")

    wb = load_workbook(PLANILHA_DRIVE)
    aba_nome = next(
        (n for n in wb.sheetnames if "pagamento" in n.strip().lower()),
        None,
    )
    if not aba_nome:
        raise ValueError(f"Nenhuma aba de pagamentos encontrada. Abas disponíveis: {wb.sheetnames}")

    ws = wb[aba_nome]
    linha_fim = max(LINHA_FIM_MINIMA, ws.max_row)
    blocos_competencia = descobrir_ultimos_blocos_competencia(ws, QUANTIDADE_ULTIMOS_MESES)
    print("Blocos detectados para atualização:", [b["nome"] for b in blocos_competencia])

    fluxo = cp.carregar_fluxo(cp.CONFIG_PADRAO, "pagamento")
    banco = cp.abrir_banco(BANCO_PATH)
    garantir_tabela_controle(banco)

    alertas_pendentes: list[dict] = []

    try:
        with sync_playwright() as p:
            kwargs = {"headless": not visivel}
            if navegador != "chromium":
                kwargs["channel"] = navegador
            browser = p.chromium.launch(**kwargs)
            page = browser.new_page()
            page.set_default_timeout(timeout_seg * 1000)
            page.goto(cp.PORTAL, wait_until="domcontentloaded")
            page.wait_for_selector('[nat="ConsultarAndamentoProcessoProcesso"] input', timeout=timeout_seg * 1000)

            try:
                for linha in range(LINHA_INICIO, linha_fim + 1):
                    ups_val = ws.cell(row=linha, column=COL_UPS).value
                    ups_str = str(ups_val).strip() if tem_valor(ups_val) else f"Linha {linha}"

                    for bloco in blocos_competencia:
                        proc_val = ws.cell(row=linha, column=bloco["proc"]).value
                        sit_val = ws.cell(row=linha, column=bloco["sit"]).value

                        if not tem_valor(proc_val):
                            continue

                        bruto = str(proc_val).strip()
                        if any(bruto.upper().startswith(pref) for pref in TEXTOS_IGNORAR):
                            continue

                        protocolo = normalizar_protocolo(proc_val)
                        if not re.fullmatch(r"[0-9]{10}", protocolo):
                            continue

                        sit_atual_planilha = (
                            re.sub(r"\s+", " ", str(sit_val).strip()).upper()
                            if tem_valor(sit_val)
                            else ""
                        )
                        if sit_atual_planilha in SITUACOES_IGNORAR:
                            continue

                        agora = datetime.now()

                        try:
                            proc_dados, hist_dados = cp.consultar_na_sessao(page, protocolo, timeout=timeout_seg)
                            retorno = cp.comparar_e_salvar(banco, protocolo, proc_dados, hist_dados, fluxo)
                            dados_mov = extrair_dados_ultima_movimentacao(retorno, agora)

                            ws.cell(row=linha, column=bloco["sit"]).value = dados_mov["situacao"]
                            ws.cell(row=linha, column=bloco["data"]).value = dados_mov["data_str"]
                            ws.cell(row=linha, column=bloco["hora"]).value = dados_mov["hora_str"]

                            chave_item = f"{bloco['nome']}|L{linha}|{protocolo}"
                            alertar, horas = avaliar_alerta_48h(
                                banco,
                                chave_item,
                                protocolo,
                                ups_str,
                                bloco["nome"],
                                dados_mov["situacao"],
                                dados_mov["dt_mov"],
                                agora,
                            )
                            if alertar:
                                alertas_pendentes.append(
                                    {
                                        "protocolo": protocolo,
                                        "ups": ups_str,
                                        "competencia": bloco["nome"],
                                        "situacao": dados_mov["situacao"],
                                        "data_mov": dados_mov["data_str"],
                                        "hora_mov": dados_mov["hora_str"],
                                        "horas": horas,
                                    }
                                )
                        except cp.FalhaConsulta as exc:
                            msg_erro = (
                                "NÃO ENCONTRADO NO SIGP"
                                if exc.resultado == "nao_encontrado"
                                else f"Erro SIGP: {exc}"
                            )
                            ws.cell(row=linha, column=bloco["sit"]).value = msg_erro
                            ws.cell(row=linha, column=bloco["data"]).value = agora.strftime("%d/%m/%Y")
                            ws.cell(row=linha, column=bloco["hora"]).value = agora.strftime("%H:%M")
                        except Exception as exc:
                            ws.cell(row=linha, column=bloco["sit"]).value = f"Erro ({type(exc).__name__}): {exc}"
                            ws.cell(row=linha, column=bloco["data"]).value = agora.strftime("%d/%m/%Y")
                            ws.cell(row=linha, column=bloco["hora"]).value = agora.strftime("%H:%M")
            finally:
                browser.close()
    finally:
        banco.close()

    salvar_planilha_com_seguranca(wb, PLANILHA_DRIVE)
    enviar_email_alerta(alertas_pendentes)
    print(f"[{datetime.now():%d/%m/%Y %H:%M:%S}] Concluído. Alertas >48h enviados: {len(alertas_pendentes)}")


if __name__ == "__main__":
    executar_automacao()