from copy import copy
from datetime import datetime, timedelta
from email.mime.text import MIMEText
import os
from pathlib import Path
import re
import shutil
import smtplib
import time
import unicodedata
from openpyxl import load_workbook
from openpyxl.styles import Font
from playwright.sync_api import sync_playwright

import consultar_processo as cp
from drive_sync import baixar_planilha_drive, enviar_planilha_drive

BASE_DIR = Path(__file__).resolve().parent
BANCO_PATH = BASE_DIR / "estado_processos_teste.sqlite3"
PASTA_BACKUP_LOCAL = BASE_DIR / "backups_planilha"

GDRIVE_FILE_ID = os.environ.get("GDRIVE_FILE_ID", "").strip()
GDRIVE_CREDENTIALS_PATH = Path(
    os.environ.get(
        "GDRIVE_CREDENTIALS_PATH",
        str(BASE_DIR / "service_account.json"),
    )
)
PASTA_TRABALHO_DRIVE = BASE_DIR / "trabalho_drive"
PLANILHA_DRIVE = Path(
    os.environ.get(
        "SIGP_PLANILHA_PATH",
        str(PASTA_TRABALHO_DRIVE / "consulta_processo_atual.xlsx"),
    )
)
PASTA_BACKUP_DRIVE = BASE_DIR / "backups_drive"

LINHA_INICIO = 3
LINHA_FIM_MINIMA = 60
LINHA_INICIO_ADMIN = 2
COL_UPS = 2
QUANTIDADE_ULTIMOS_MESES = 6

HORAS_LIMITE_PARADO = 48
SITUACAO_ALERTA_EXCLUSIVA = "PROTOCOLO SMS"
TEXTOS_IGNORAR = ("NÃO TEM", "NAO TEM", "NÃO ATENDE", "NAO ATENDE")

SITUACOES_IGNORAR_PAGAMENTO = {
    "FATURAMENTO OK",
    "AGUARDANDO EMPENHO",
    "PAGO",
    "FALTA CERTIDÕES",
    "FALTA CERTIDOES",
    "FAT. PG PARCIAL",
    "NÃO TEM PRODUÇÃO",
    "NAO TEM PRODUÇÃO",
}

SITUACOES_IGNORAR_ADMINISTRATIVOS = SITUACOES_IGNORAR_PAGAMENTO | {
    "PAGO PARCIAL",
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
    "COORDENADORIA DE CONTABILIDADE - SAÉDE": "FMS",
}

MAPA_ADMINISTRATIVOS_DESTINO = {
    "SMS- SUPERINTENDÊNCIA DE REGULAÇÃO": "COORDENAÇÃO DE FAT- DAC/SMS",
    "SMS - SUPERINTENDÊNCIA DE REGULAÇÃO": "COORDENAÇÃO DE FAT- DAC/SMS",
    "SMS- SUPERINTENDENCIA DE REGULACAO": "COORDENAÇÃO DE FAT- DAC/SMS",
    "SMS - SUPERINTENDENCIA DE REGULACAO": "COORDENAÇÃO DE FAT- DAC/SMS",
    "FATURAMENTO PROCESSOS PAGOS": "COORDENAÇÃO DE FAT- DAC/SMS",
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
SMTP_USER = os.environ.get("SMTP_USER", "faturamentosrac@gmail.com")
SMTP_PASSWORD = os.environ.get("SMTP_PASSWORD", "")
EMAIL_DESTINO = os.environ.get("EMAIL_DESTINO", "faturamentosrac@gmail.com,faturamentoaparecidasms@gmail.com")


def tem_valor(valor) -> bool:
    if valor is None:
        return False
    texto = str(valor).strip()
    return texto != "" and texto.upper() != "NONE"


def normalizar_texto_cabecalho(valor) -> str:
    if not tem_valor(valor):
        return ""
    return re.sub(r"\s+", " ", str(valor).strip()).upper()


def _normalizar_chave_setor(texto) -> str:
    if texto is None:
        return ""
    return re.sub(r"\s+", " ", str(texto).strip()).upper()


def _remover_acentos_e_espacos(texto) -> str:
    if texto is None:
        return ""
    texto_str = str(texto).strip()
    if not texto_str or texto_str.upper() == "NONE":
        return ""
    sem_acento = "".join(
        ch for ch in unicodedata.normalize("NFD", texto_str)
        if unicodedata.category(ch) != "Mn"
    )
    return re.sub(r"\s+", " ", sem_acento).strip().upper()


def _eh_coordenacao_faturamento_dac(destino_bruto: str) -> bool:
    chave = _remover_acentos_e_espacos(destino_bruto)
    return (
        "COORDENACAO DE FATURAMENTO" in chave
        or "COORDENADORIA DE FATURAMENTO" in chave
        or "COORDENACAO DE FAT" in chave
    )


def _eh_chefia_protocolo(destino_bruto: str) -> bool:
    chave = _remover_acentos_e_espacos(destino_bruto)
    return "CHEFIA PROTOCOLO E CORRESPONDENCIA" in chave


def _mapear_sigla_legenda(destino_bruto: str) -> str:
    chave = _normalizar_chave_setor(destino_bruto)
    if chave in MAPA_DESTINO_LEGENDA:
        return MAPA_DESTINO_LEGENDA[chave]
    for origem, sigla in MAPA_DESTINO_LEGENDA.items():
        if _normalizar_chave_setor(origem) in chave:
            return sigla
    return chave or "SEM DESTINO"


def _mapear_situacao_administrativos(destino_bruto: str, situacao_padrao: str) -> str:
    chave_limpa = _remover_acentos_e_espacos(destino_bruto)
    for origem, destino_final in MAPA_ADMINISTRATIVOS_DESTINO.items():
        origem_limpa = _remover_acentos_e_espacos(origem)
        if origem_limpa in chave_limpa:
            return destino_final
    return situacao_padrao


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

        # Procura apenas dentro do intervalo pertencente a este bloco (antes do próximo PROCESSO MÊS)
        for c in range(col_proc + 1, prox_proc):
            cab = normalizar_texto_cabecalho(ws.cell(row=2, column=c).value)
            if col_sit is None and "SITUA" in cab:
                col_sit = c
            elif col_data is None and cab.startswith("DATA"):
                col_data = c
            elif col_hora is None and cab.startswith("HORA"):
                col_hora = c

        # Se não houver coluna SITUAÇÃO explícita, usa a coluna imediatamente à direita
        # apenas se estiver antes do próximo bloco de processo
        if col_sit is None and (col_proc + 1) < prox_proc:
            col_sit = col_proc + 1

        # Só associa DATA e HORA se existirem ou se houver coluna vazia dentro do mesmo bloco
        if col_sit is not None:
            if col_data is None and (col_sit + 1) < prox_proc:
                cab_prox1 = normalizar_texto_cabecalho(ws.cell(row=2, column=col_sit + 1).value)
                if cab_prox1 in ("", "DATA"):
                    col_data = col_sit + 1
            if col_hora is None and col_data is not None and (col_data + 1) < prox_proc:
                cab_prox2 = normalizar_texto_cabecalho(ws.cell(row=2, column=col_data + 1).value)
                if cab_prox2 in ("", "HORA"):
                    col_hora = col_data + 1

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


def detectar_estrutura_administrativos(ws) -> dict | None:
    linha_cabecalho = None
    mapa_cols = {}

    for r in range(1, min(6, ws.max_row + 1)):
        achados = {}
        for c in range(1, ws.max_column + 1):
            parte1 = _remover_acentos_e_espacos(ws.cell(row=r, column=c).value)
            parte2 = (
                _remover_acentos_e_espacos(ws.cell(row=r + 1, column=c).value)
                if r + 1 <= ws.max_row
                else ""
            )
            cab = f"{parte1} {parte2}".strip()
            if not cab:
                continue
            if parte1 == "UPS" or parte1.startswith("UPS"):
                achados.setdefault("ups", c)
            elif parte1 == "PROCESSO" or parte1.startswith("PROCESSO"):
                achados.setdefault("proc", c)
            elif parte1.startswith("SITUAC"):
                achados.setdefault("sit", c)
            elif parte1 == "DATA" or parte1.startswith("DATA"):
                achados.setdefault("data", c)
            elif parte1 == "HORA" or parte1.startswith("HORA"):
                achados.setdefault("hora", c)

        if "proc" in achados and "sit" in achados:
            linha_cabecalho = r
            mapa_cols = achados
            break

    if linha_cabecalho is None:
        return None

    col_proc = mapa_cols["proc"]
    col_sit = mapa_cols["sit"]
    col_ups = mapa_cols.get("ups", 1)
    col_data = mapa_cols.get("data")
    col_hora = mapa_cols.get("hora")

    linha_dados = linha_cabecalho + 1
    if any(
        _remover_acentos_e_espacos(ws.cell(row=linha_dados, column=c).value)
        in {"DATA", "HORA", "SITUACAO", "SITUAÇÃO"}
        for c in range(1, ws.max_column + 1)
    ):
        linha_dados += 1

    return {
        "linha_inicio": linha_dados,
        "ups": col_ups,
        "proc": col_proc,
        "sit": col_sit,
        "data": col_data,
        "hora": col_hora,
    }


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
        if ja_avancou:
            return "FATURAMENTO DAC/SMS"
        return "AUTUADO"

    if _eh_chefia_protocolo(destino_atual):
        if ja_avancou:
            return "PROTOCOLO STFC (RETORNANDO)"
        if qtd_movs <= 2 and "AUTUADO" not in siglas_anteriores:
            return "PROTOCOLO SMS"
        return "PROTOCOLO STFC"

    sigla_atual = _mapear_sigla_legenda(destino_atual)

    if sigla_atual == "PROTOCOLO SMS (RETORNANDO)":
        return "FATURAMENTO DAC/SMS"

    if sigla_atual == "PROTOCOLO SMS" and ja_avancou:
        return "FATURAMENTO DAC/SMS"

    if sigla_atual == "PROTOCOLO STFC":
        return "PROTOCOLO STFC (RETORNANDO)" if ja_avancou else "PROTOCOLO STFC"

    if ja_avancou and sigla_atual in siglas_anteriores and sigla_atual not in ETAPAS_APOS_ENTRADA:
        return f"{sigla_atual} (RETORNANDO)"

    return sigla_atual


def extrair_dados_ultima_movimentacao(retorno: dict, agora: datetime, aba_admin: bool = False) -> dict:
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
    if aba_admin:
        situacao_legenda = _mapear_situacao_administrativos(destino_bruto, situacao_legenda)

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
    situacoes_ignorar: set[str],
):
    situacao_norm = re.sub(r"\s+", " ", (situacao or "").strip()).upper()

    if situacao_norm in situacoes_ignorar or situacao_norm != SITUACAO_ALERTA_EXCLUSIVA:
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
        if (agora - ultimo_alerta) < timedelta(seconds=0):
            return False, horas_parado

    banco.execute(
        "UPDATE controle_situacao_48h SET ultimo_alerta_em = ? WHERE chave_item = ?",
        (agora_iso, chave_item),
    )
    return True, horas_parado


def enviar_email_alerta(alertas: list[dict]) -> None:
    # Envia resumo mesmo sem alertas >48h
    if not (SMTP_HOST and SMTP_USER and SMTP_PASSWORD and EMAIL_DESTINO):
        print("[AVISO E-MAIL] Configure SMTP_PASSWORD para envio automático. Alertas detectados:")
        for a in alertas:
            print(
                f"  - Processo {a['protocolo']} ({a['competencia']}) está em '{a['situacao']}' "
                f"há {a['horas']:.1f}h (desde {a['data_mov']} {a['hora_mov']})"
            )
        return

    if not alertas:
        assunto = f"[SIGP] Planilha Atualizada - {datetime.now():%d/%m/%Y %H:%M}"
        corpo = f"A planilha de processos foi atualizada com sucesso em {datetime.now():%d/%m/%Y %H:%M:%S}.\nNenhum processo parado ha mais de 48h em PROTOCOLO SMS."
        msg = MIMEText(corpo, "plain", "utf-8")
        msg["Subject"] = assunto
        msg["From"] = SMTP_USER
        msg["To"] = EMAIL_DESTINO
        if SMTP_HOST and SMTP_USER and SMTP_PASSWORD and EMAIL_DESTINO:
            with smtplib.SMTP(SMTP_HOST, SMTP_PORT, timeout=30) as server:
                server.starttls()
                server.login(SMTP_USER, SMTP_PASSWORD)
                server.send_message(msg, to_addrs=[e.strip() for e in EMAIL_DESTINO.split(",") if e.strip()])
            print(f"[E-MAIL] Resumo de atualizacao enviado para {EMAIL_DESTINO}.")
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
        server.send_message(msg, to_addrs=[e.strip() for e in EMAIL_DESTINO.split(",") if e.strip()])
    print(f"[E-MAIL] Alerta enviado com sucesso para {EMAIL_DESTINO} ({len(alertas)} processo(s)).")


def criar_backup_planilha(origem: Path, motivo: str = "antes_execucao") -> list[Path]:
    salvos: list[Path] = []
    if not origem.exists():
        return salvos

    carimbo = datetime.now().strftime("%Y%m%d_%H%M%S")
    nome_arq = f"backup_{motivo}_{carimbo}_{origem.name}"

    for pasta in (PASTA_BACKUP_DRIVE, PASTA_BACKUP_LOCAL):
        try:
            pasta.mkdir(parents=True, exist_ok=True)
            destino = pasta / nome_arq
            shutil.copy2(origem, destino)
            salvos.append(destino)
            print(f"[BACKUP] Salvo em: {destino}")
        except Exception as exc:
            print(f"[AVISO BACKUP] Falha ao salvar em '{pasta}': {exc}")

    return salvos



CORES_TEXTO_SITUACAO = {
    "TESOURARIA": "498E2B",
    "FISCALIZAÇÃO STFC": "D2609C",
    "AUTUADO": "000000",
    "PROTOCOLO STFC": "886AD4",
    "CONTROLE E GESTÃO STFC": "980000",
    "FATURAMENTO DAC/SMS": "0000FF",
    "PROTOCOLO SMS": "FF0000",
    "FMS": "FF00FF",
    "PROTOCOLO STFC (RETORNANDO)": "434343",
    "AUDITORIA": "FF00FF",
    "COORDENAÇÃO DE FAT- DAC/SMS": "4A86E8",
    "NÃO ENCONTRADO NO SIGP": "FF0000",
}

FONTE_PADRAO = Font(color="000000", bold=False)


def _normalizar_chave_cor(texto: str) -> str:
    sem_acento = "".join(
        ch for ch in unicodedata.normalize("NFD", str(texto).strip())
        if unicodedata.category(ch) != "Mn"
    )
    sem_acento = re.sub(r"\s*-\s*", "-", sem_acento)
    return re.sub(r"\s+", " ", sem_acento).strip().upper()


def _cor_hex_para_situacao(situacao: str) -> str | None:
    if not tem_valor(situacao):
        return None
    chave_alvo = _normalizar_chave_cor(situacao)
    for nome_cor, hex_cor in CORES_TEXTO_SITUACAO.items():
        if _normalizar_chave_cor(nome_cor) == chave_alvo:
            return hex_cor
    return None


def aplicar_cor_texto_situacao(celula, situacao: str) -> None:
    atual = celula.font
    nome_fonte = atual.name if atual and atual.name else "Calibri"
    tamanho_fonte = atual.size if atual and atual.size else 11

    if not tem_valor(situacao):
        celula.font = Font(name=nome_fonte, size=tamanho_fonte, bold=True, color="000000")
        return

    cor_hex = _cor_hex_para_situacao(situacao)
    cor_final = cor_hex if cor_hex else "000000"
    celula.font = Font(name=nome_fonte, size=tamanho_fonte, bold=True, color=cor_final)


def gravar_resultado_celula(
    ws,
    linha: int,
    col_proc: int,
    col_sit: int | None,
    col_data: int | None,
    col_hora: int | None,
    situacao: str,
    data_str: str,
    hora_str: str,
) -> None:
    # Nunca escreve na coluna do número do processo
    if col_sit is not None and col_sit != col_proc:
        cel_sit = ws.cell(row=linha, column=col_sit)
        cel_sit.value = situacao
        aplicar_cor_texto_situacao(cel_sit, situacao)
    if col_data is not None and col_data != col_proc and col_data != col_sit:
        d_limpa = str(data_str).strip() if data_str is not None else ""
        if re.match(r"^\d{2}/\d{2}/\d{4}$", d_limpa):
            ws.cell(row=linha, column=col_data).value = d_limpa
    if col_hora is not None and col_hora != col_proc and col_hora != col_sit and col_hora != col_data:
        ws.cell(row=linha, column=col_hora).value = hora_str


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
    print(f"[{datetime.now():%d/%m/%Y %H:%M:%S}] Iniciando automacao...")
    mime_type_original = None
    if GDRIVE_FILE_ID:
        if not GDRIVE_CREDENTIALS_PATH.exists():
            raise FileNotFoundError(f"Credencial do Google Drive nao encontrada em: {GDRIVE_CREDENTIALS_PATH}")
        mime_type_original = baixar_planilha_drive(
            file_id=GDRIVE_FILE_ID,
            destino_local=PLANILHA_DRIVE,
            credentials_path=GDRIVE_CREDENTIALS_PATH,
        )
    elif not PLANILHA_DRIVE.exists():
        raise FileNotFoundError(f"Planilha nao encontrada em: {PLANILHA_DRIVE}")

    criar_backup_planilha(PLANILHA_DRIVE, motivo="antes_execucao")

    try:
        wb = load_workbook(PLANILHA_DRIVE)
        aba_pag_nome = next(
            (n for n in wb.sheetnames if "pagamento" in n.strip().lower()),
            None,
        )
        if not aba_pag_nome:
            raise ValueError(f"Nenhuma aba de pagamentos encontrada. Abas disponíveis: {wb.sheetnames}")

        ws_pag = wb[aba_pag_nome]
        linha_fim_pag = max(LINHA_FIM_MINIMA, ws_pag.max_row)
        blocos_competencia = descobrir_ultimos_blocos_competencia(ws_pag, QUANTIDADE_ULTIMOS_MESES)
        print("Blocos detectados (Pagamentos):", [b["nome"] for b in blocos_competencia])

        aba_adm_nome = next(
            (n for n in wb.sheetnames if "administrativ" in n.strip().lower()),
            None,
        )
        ws_adm = wb[aba_adm_nome] if aba_adm_nome else None
        estrutura_adm = detectar_estrutura_administrativos(ws_adm) if ws_adm is not None else None
        if ws_adm is not None and estrutura_adm is not None:
            print(
                f"Aba '{aba_adm_nome}' detectada da linha "
                f"{max(LINHA_INICIO_ADMIN, estrutura_adm['linha_inicio'])} até {ws_adm.max_row} "
                f"(colunas SIT={estrutura_adm['sit']}, DATA={estrutura_adm['data']}, HORA={estrutura_adm['hora']})."
            )
        elif ws_adm is not None:
            print(f"[AVISO] Aba '{aba_adm_nome}' encontrada, mas cabeçalhos PROCESSO/SITUAÇÃO não foram localizados.")

        fluxo = cp.carregar_fluxo(cp.CONFIG_PADRAO, "pagamento")
        banco = cp.abrir_banco(BANCO_PATH)
        garantir_tabela_controle(banco)

        alertas_pendentes: list[dict] = []

        def processar_consulta_celula(
            page,
            linha: int,
            rotulo_comp: str,
            ups_str: str,
            proc_val,
            sit_val,
            col_proc: int,
            col_sit: int | None,
            col_data: int | None,
            col_hora: int | None,
            situacoes_ignorar: set[str],
            aba_admin: bool,
        ):
            if not tem_valor(proc_val):
                return

            bruto = str(proc_val).strip()
            if any(bruto.upper().startswith(pref) for pref in TEXTOS_IGNORAR):
                return

            protocolo = normalizar_protocolo(proc_val)
            if not re.fullmatch(r"[0-9]{10}", protocolo):
                return

            sit_atual_planilha = (
                _remover_acentos_e_espacos(sit_val)
                if tem_valor(sit_val)
                else ""
            )
            if sit_atual_planilha in {_remover_acentos_e_espacos(s) for s in situacoes_ignorar}:
                return

            agora = datetime.now()
            ws_alvo = ws_adm if aba_admin else ws_pag

            try:
                proc_dados, hist_dados = cp.consultar_na_sessao(page, protocolo, timeout=timeout_seg)
                retorno = cp.comparar_e_salvar(banco, protocolo, proc_dados, hist_dados, fluxo)
                dados_mov = extrair_dados_ultima_movimentacao(retorno, agora, aba_admin=aba_admin)

                data_gravar = dados_mov.get("data_str") or agora.strftime("%d/%m/%Y")
                hora_gravar = dados_mov.get("hora_str") or agora.strftime("%H:%M")

                gravar_resultado_celula(
                    ws=ws_alvo,
                    linha=linha,
                    col_proc=col_proc,
                    col_sit=col_sit,
                    col_data=col_data,
                    col_hora=col_hora,
                    situacao=dados_mov["situacao"],
                    data_str=data_gravar,
                    hora_str=hora_gravar,
                )

                chave_item = f"{'ADM' if aba_admin else 'PAG'}|{rotulo_comp}|L{linha}|{protocolo}"
                alertar, horas = avaliar_alerta_48h(
                    banco,
                    chave_item,
                    protocolo,
                    ups_str,
                    rotulo_comp,
                    dados_mov["situacao"],
                    dados_mov["dt_mov"],
                    agora,
                    situacoes_ignorar,
                )
                if alertar:
                    alertas_pendentes.append(
                        {
                            "protocolo": protocolo,
                            "ups": ups_str,
                            "competencia": rotulo_comp,
                            "situacao": dados_mov["situacao"],
                            "data_mov": data_gravar,
                            "hora_mov": hora_gravar,
                            "horas": horas,
                        }
                    )
            except cp.FalhaConsulta as exc:
                msg_erro = (
                    "NÃO ENCONTRADO NO SIGP"
                    if exc.resultado == "nao_encontrado"
                    else f"Erro SIGP: {exc}"
                )
                gravar_resultado_celula(
                    ws=ws_alvo,
                    linha=linha,
                    col_proc=col_proc,
                    col_sit=col_sit,
                    col_data=col_data,
                    col_hora=col_hora,
                    situacao=msg_erro,
                    data_str=agora.strftime("%d/%m/%Y"),
                    hora_str=agora.strftime("%H:%M"),
                )
            except Exception as exc:
                gravar_resultado_celula(
                    ws=ws_alvo,
                    linha=linha,
                    col_proc=col_proc,
                    col_sit=col_sit,
                    col_data=col_data,
                    col_hora=col_hora,
                    situacao=f"Erro ({type(exc).__name__}): {exc}",
                    data_str=agora.strftime("%d/%m/%Y"),
                    hora_str=agora.strftime("%H:%M"),
                )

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
                    for linha in range(LINHA_INICIO, linha_fim_pag + 1):
                        ups_val = ws_pag.cell(row=linha, column=COL_UPS).value
                        ups_str = str(ups_val).strip() if tem_valor(ups_val) else f"Linha {linha}"

                        for bloco in blocos_competencia:
                            processar_consulta_celula(
                                page=page,
                                linha=linha,
                                rotulo_comp=bloco["nome"],
                                ups_str=ups_str,
                                proc_val=ws_pag.cell(row=linha, column=bloco["proc"]).value,
                                sit_val=ws_pag.cell(row=linha, column=bloco["sit"]).value if bloco["sit"] else None,
                                col_proc=bloco["proc"],
                                col_sit=bloco["sit"],
                                col_data=bloco["data"],
                                col_hora=bloco["hora"],
                                situacoes_ignorar=SITUACOES_IGNORAR_PAGAMENTO,
                                aba_admin=False,
                            )

                    if ws_adm is not None and estrutura_adm is not None:
                        linha_inicio_adm = max(LINHA_INICIO_ADMIN, estrutura_adm["linha_inicio"])
                        linha_fim_adm = ws_adm.max_row
                        for linha in range(linha_inicio_adm, linha_fim_adm + 1):
                            ups_val = ws_adm.cell(row=linha, column=estrutura_adm["ups"]).value
                            ups_str = str(ups_val).strip() if tem_valor(ups_val) else f"Linha {linha}"

                            processar_consulta_celula(
                                page=page,
                                linha=linha,
                                rotulo_comp=aba_adm_nome,
                                ups_str=ups_str,
                                proc_val=ws_adm.cell(row=linha, column=estrutura_adm["proc"]).value,
                                sit_val=ws_adm.cell(row=linha, column=estrutura_adm["sit"]).value if estrutura_adm["sit"] else None,
                                col_proc=estrutura_adm["proc"],
                                col_sit=estrutura_adm["sit"],
                                col_data=estrutura_adm["data"],
                                col_hora=estrutura_adm["hora"],
                                situacoes_ignorar=SITUACOES_IGNORAR_ADMINISTRATIVOS,
                                aba_admin=True,
                            )
                finally:
                    browser.close()
        finally:
            banco.close()

        salvar_planilha_com_seguranca(wb, PLANILHA_DRIVE)
        enviar_email_alerta(alertas_pendentes)
        if GDRIVE_FILE_ID:
            enviar_planilha_drive(
                file_id=GDRIVE_FILE_ID,
                arquivo_local=Path(PLANILHA_DRIVE),
                credentials_path=GDRIVE_CREDENTIALS_PATH,
                mime_type_original=mime_type_original,
            )
        print(f"[{datetime.now():%d/%m/%Y %H:%M:%S}] Concluído. Alertas >48h enviados: {len(alertas_pendentes)}")
    except Exception:
        criar_backup_planilha(PLANILHA_DRIVE, motivo="erro")
        raise


if __name__ == "__main__":
    executar_automacao()
