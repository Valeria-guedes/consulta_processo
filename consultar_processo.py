"""Consulta individual do SIGP, com comparação persistente e destinos configuráveis.

Instalação: python -m pip install playwright
Navegador: Microsoft Edge instalado ou python -m playwright install chromium
Uso: python consultar_processo.py 2026257367
Configuração editável: python consultar_processo.py --criar-config destinos.json
Depois: python consultar_processo.py 2026257367 --config destinos.json
Saída: JSON em stdout; códigos 0=consulta concluída, 1=erro, 2=não encontrado,
3=restrito. Na primeira consulta, todo o histórico é salvo, mas somente o(s)
movimento(s) cronologicamente mais recente(s) recebe(m) destaque de novidade.
O banco padrão fica ao lado deste script, sem modificar a planilha.
"""

import argparse
import hashlib
import json
import re
import sqlite3
import sys
import unicodedata
from datetime import datetime, timezone
from pathlib import Path

PORTAL = "https://sigp.aparecida.go.gov.br/sigonline/app.html#/servicosonline/andamento-processo/"
HOME = Path(__file__).resolve().parent
CONFIG_PADRAO = {
    "fluxos": {
        "pagamento": {
            "etapas": {
                "faturamento": {"posicao": 1, "descricao": "Autuação no faturamento"},
                "secretaria": {"posicao": 2, "descricao": "Secretaria: assinatura do secretário"},
                "stfc": {"posicao": 3, "descricao": "STFC: análise e liquidação"},
                "fundo": {"posicao": 4, "descricao": "Fundo Municipal de Saúde: pagamento"},
                "retorno_faturamento": {"posicao": 5, "descricao": "Retorno ao faturamento: conferência e arquivamento"},
            },
            "destinos": {
                "COORDENADORIA DE FATURAMENTO - DAC/SMS": "faturamento",
                "CHEFIA PROTOCOLO E CORRESPONDENCIA": "secretaria",
                "STFC - PROTOCOLO": "stfc",
                "STFC - DIRETORIA DE FISCALIZACAO": "stfc",
                "STFC - DIRETORIA DE CONTROLE E GESTÃO": "stfc",
                "COORDENADORIA DA F.M.S - SAUDE": "fundo",
                "DIRETORIA FUNDO MUNICIPAL DE SAUDE": "fundo",
                "NUCLEO DE TESOURARIA - SAUDE": "fundo",
            },
            "regras_retorno": [
                {"etapa_destino": "faturamento", "apos_etapa": "fundo", "etapa_resultante": "retorno_faturamento"}
            ],
        }
    }
}


class FalhaConsulta(Exception):
    def __init__(self, resultado, mensagem, dados=None):
        super().__init__(mensagem)
        self.resultado = resultado
        self.dados = dados or {}


def chave_texto(valor):
    texto = unicodedata.normalize("NFKD", valor)
    return " ".join("".join(c for c in texto if not unicodedata.combining(c)).upper().split())


def carregar_fluxo(config, nome):
    fluxo = config["fluxos"][nome]
    etapas = fluxo["etapas"]
    for etapa in etapas.values():
        if type(etapa["posicao"]) is not int or etapa["posicao"] < 1 or not etapa["descricao"]:
            raise ValueError("Etapas precisam de posição inteira positiva e descrição.")
    destinos = {}
    for destino, etapa in fluxo["destinos"].items():
        if etapa not in etapas:
            raise ValueError(f"Etapa inexistente para o destino {destino}.")
        chave = chave_texto(destino)
        if chave in destinos:
            raise ValueError(f"Destino duplicado após normalização: {destino}.")
        destinos[chave] = etapa
    for regra in fluxo.get("regras_retorno", []):
        if any(regra[c] not in etapas for c in ("etapa_destino", "apos_etapa", "etapa_resultante")):
            raise ValueError("Regra de retorno referencia etapa inexistente.")
    return {**fluxo, "destinos": destinos}


def ler_resposta(response):
    if response.status in (401, 403):
        raise FalhaConsulta("restrito", "O portal restringiu esta consulta.")
    if not response.ok:
        raise FalhaConsulta("erro", f"Portal retornou HTTP {response.status}.")
    if response.status == 200 and not response.text().strip():
        return []
    try:
        dados = response.json()
    except Exception as exc:
        raise FalhaConsulta("erro", "Resposta do portal não é JSON válido.") from exc
    if not isinstance(dados, list) or any(not isinstance(row, dict) for row in dados):
        raise FalhaConsulta("erro", "Formato inesperado na resposta do portal.")
    return dados


def consultar_na_pagina(page, numero):
    page.locator('[nat="ConsultarAndamentoProcessoProcesso"] input').fill(numero)

    def resposta_metodo(metodo):
        return lambda r: r.request.method == "POST" and r.url.split("?")[0].endswith("/processoController/" + metodo)

    with page.expect_response(resposta_metodo("getAndamentoDeProcessos")) as pesquisa:
        page.locator('[nat="ConsultarAndamentoProcessoPesquisar"]').click()
    registros = ler_resposta(pesquisa.value)
    if not registros:
        raise FalhaConsulta("nao_encontrado", "Processo não encontrado pelo portal.")
    if len(registros) != 1 or str(registros[0].get("numero_processo")) != numero:
        raise FalhaConsulta("erro", "Pesquisa ambígua ou número retornado diferente do solicitado.")
    processo = registros[0]
    if processo.get("sigiloso") == "S":
        raise FalhaConsulta("restrito", "Processo sigiloso; histórico não consultado.")
    with page.expect_response(resposta_metodo("pesquisarDetalhesProcesso")) as detalhes:
        page.get_by_title("Detalhes", exact=True).click()
    historico = ler_resposta(detalhes.value)
    if not historico:
        raise FalhaConsulta("sem_historico", "Processo localizado, mas o portal não disponibilizou histórico de movimentações.",
                            {"metadados_portal": processo})
    modal = page.locator(".modal-dialog")
    contador = modal.locator('[title="Quantidade de registros da grid"]')
    # O JSON é o conjunto que alimenta a grade, incluindo linhas virtualizadas.
    contador.get_by_text(re.compile(r"/\s*\d+\s*reg\.")).wait_for()
    total = re.search(r"/\s*(\d+)\s*reg\.", contador.inner_text())
    if not total or int(total.group(1)) != len(historico):
        raise FalhaConsulta("erro", "Não foi possível conferir a integridade do histórico com a grade.")
    if any(str(row.get("numero_processo")) != numero for row in historico):
        raise FalhaConsulta("erro", "Histórico contém número de processo divergente.")
    if any(row.get("sigiloso_s_n") == "S" for row in historico):
        raise FalhaConsulta("restrito", "Histórico sinalizado como sigiloso.")
    return processo, historico


def consultar_na_sessao(page, numero, timeout=30):
    """Reutiliza o cliente HTTP da própria página, com sua sessão e interceptores.

    O site retorna a lista integral usada pela grade, sem extrair somente suas
    linhas visíveis. Não reproduz assinaturas nem acessa endpoints de escrita.
    """
    resultado = page.evaluate("""async ({numero, timeout}) => {
        const http = angular.element(document.body).injector().get('$http');
        async function consulta(metodo, dados) {
            try {
                const r = await http.post('rest/processoController/' + metodo, dados, {timeout});
                return {status:r.status, dados:r.data};
            } catch (e) { return {status:e.status || 0, dados:null}; }
        }
        const pesquisa = await consulta('getAndamentoDeProcessos', {numero_processo:Number(numero), isServicosOnline:true});
        let detalhes = null;
        if (pesquisa.status === 200 && Array.isArray(pesquisa.dados) && pesquisa.dados.length === 1 && pesquisa.dados[0].sigiloso !== 'S') {
            detalhes = await consulta('pesquisarDetalhesProcesso', pesquisa.dados[0]);
        }
        return {pesquisa, detalhes};
    }""", {"numero": numero, "timeout": timeout * 1000})

    def lista(resposta):
        if resposta is None:
            raise FalhaConsulta("erro", "Resposta de detalhes ausente.")
        if resposta["status"] in (401, 403):
            raise FalhaConsulta("restrito", "Portal restringiu a consulta.")
        dados = resposta["dados"]
        if resposta["status"] != 200 or not isinstance(dados, list) or any(not isinstance(r, dict) for r in dados):
            raise FalhaConsulta("erro", f"Resposta inesperada do portal (HTTP {resposta['status']}).")
        return dados

    pesquisa = resultado["pesquisa"]
    if pesquisa["status"] == 200 and pesquisa["dados"] in ("", None):
        raise FalhaConsulta("nao_encontrado", "O portal retornou pesquisa vazia, equivalente a zero registros na grade pública.")
    registros = lista(pesquisa)
    if not registros:
        raise FalhaConsulta("nao_encontrado", "Processo não encontrado pelo portal.")
    if len(registros) != 1 or str(registros[0].get("numero_processo")) != numero:
        raise FalhaConsulta("erro", "Pesquisa ambígua ou número divergente.")
    if registros[0].get("sigiloso") == "S":
        raise FalhaConsulta("restrito", "Processo sigiloso.")
    detalhes = resultado["detalhes"]
    if detalhes and detalhes["status"] == 200 and detalhes["dados"] in ("", None):
        raise FalhaConsulta("sem_historico", "Processo localizado, mas o portal não disponibilizou histórico de movimentações.",
                            {"metadados_portal": registros[0]})
    try:
        historico = lista(detalhes)
    except FalhaConsulta as exc:
        exc.dados["metadados_portal"] = registros[0]
        raise
    if any(str(r.get("numero_processo")) != numero for r in historico):
        raise FalhaConsulta("erro", "Histórico contém processo divergente.")
    if any(r.get("sigiloso_s_n") == "S" for r in historico):
        raise FalhaConsulta("restrito", "Histórico sigiloso.")
    return registros[0], historico


def buscar_processos_por_interessado_na_sessao(
    page,
    interessado,
    *,
    tipo_processo=3,
    mes=None,
    ano=None,
    dt_inicio=None,
    dt_fim=None,
    timeout=45,
):
    """Pesquisa processos no portal por interessado via sessão Angular/HTTP da página.

    Limitação confirmada no portal SIGP: `getAndamentoDeProcessos` não aceita busca
    por CPF/CNPJ e limita respostas do servidor a no máximo 100 registros.
    """
    termo = (interessado or "").strip()
    if len(termo) < 3:
        raise ValueError("Informe ao menos 3 caracteres para busca por interessado.")
    if re.fullmatch(r"[\d.\-/]+", termo):
        raise FalhaConsulta(
            "erro",
            "O portal SIGP não suporta busca por CPF/CNPJ; informe o nome/razão social do interessado (mín. 3 letras).",
        )
    if tipo_processo not in (1, 2, 3):
        raise ValueError("tipo_processo deve ser 1 (Abertos), 2 (Fechados) ou 3 (Todos).")

    payload = {
        "isServicosOnline": True,
        "mostrarTodos": True,
        "tabela": {},
        "interessado": termo,
        "tipoProcesso": tipo_processo,
    }
    if mes is not None and ano is not None:
        payload["mes"] = int(mes)
        payload["ano"] = int(ano)
    elif ano is not None:
        payload["ano"] = int(ano)
    if dt_inicio:
        payload["dt_inicio"] = str(dt_inicio).strip()
    if dt_fim:
        payload["dt_fim"] = str(dt_fim).strip()

    resp = page.evaluate(
        """async ({payload, timeout}) => {
            const http = angular.element(document.body).injector().get('$http');
            try {
                const r = await http.post('rest/processoController/getAndamentoDeProcessos', payload, {timeout});
                return {status: r.status, dados: r.data};
            } catch (e) {
                return {status: e.status || 0, dados: null};
            }
        }""",
        {"payload": payload, "timeout": int(timeout) * 1000},
    )

    status = resp.get("status", 0)
    if status in (401, 403):
        raise FalhaConsulta("restrito", "O portal restringiu a busca por interessado.")
    if status != 200:
        raise FalhaConsulta("erro", f"Portal retornou HTTP {status} na busca por interessado.")

    dados = resp.get("dados")
    if dados in ("", None):
        return {"registros": [], "incompleto": False, "aviso": None}
    if not isinstance(dados, list) or any(not isinstance(r, dict) for r in dados):
        raise FalhaConsulta("erro", "Formato inesperado na resposta de busca por interessado.")

    incompleto = len(dados) >= 100
    aviso = (
        "Portal retornou 100 registros (limite máximo observado no servidor); resultado pode estar incompleto — refine o termo ou restrinja o período."
        if incompleto
        else None
    )
    return {"registros": dados, "incompleto": incompleto, "aviso": aviso}


def buscar_portal_interessado(
    interessado,
    *,
    tipo_processo=3,
    mes=None,
    ano=None,
    dt_inicio=None,
    dt_fim=None,
    timeout=45,
    navegador="msedge",
    visivel=False,
):
    """Abre sessão Playwright no portal SIGP e executa busca por interessado."""
    try:
        from playwright.sync_api import sync_playwright
    except ImportError as exc:
        raise FalhaConsulta("erro", "Instale a dependência: python -m pip install playwright") from exc

    with sync_playwright() as p:
        kwargs = {"headless": not visivel}
        if navegador != "chromium":
            kwargs["channel"] = navegador
        browser = p.chromium.launch(**kwargs)
        try:
            page = browser.new_page()
            page.set_default_timeout(timeout * 1000)
            page.goto(PORTAL, wait_until="domcontentloaded")
            page.wait_for_selector('[nat="ConsultarAndamentoProcessoProcesso"] input', timeout=timeout * 1000)
            return buscar_processos_por_interessado_na_sessao(
                page,
                interessado,
                tipo_processo=tipo_processo,
                mes=mes,
                ano=ano,
                dt_inicio=dt_inicio,
                dt_fim=dt_fim,
                timeout=timeout,
            )
        finally:
            browser.close()


def consultar_portal(numero, timeout=45, navegador="msedge", visivel=False):
    try:
        from playwright.sync_api import sync_playwright
    except ImportError as exc:
        raise FalhaConsulta("erro", "Instale a dependência: python -m pip install playwright") from exc
    with sync_playwright() as p:
        kwargs = {"headless": not visivel}
        if navegador != "chromium":
            kwargs["channel"] = navegador
        browser = p.chromium.launch(**kwargs)
        try:
            page = browser.new_page()
            page.set_default_timeout(timeout * 1000)
            page.goto(PORTAL, wait_until="domcontentloaded")
            return consultar_na_pagina(page, numero)
        finally:
            browser.close()


def data_hora(data, hora):
    if not data:
        raise ValueError("Movimentação sem data; comparação interrompida.")
    valor = datetime.strptime(str(data)[:10], "%Y-%m-%d")
    if hora is not None and str(hora).strip():
        texto = str(hora).strip()
        parsed = datetime.strptime(texto, "%H:%M:%S" if texto.count(":") == 2 else "%H:%M")
        valor = valor.replace(hour=parsed.hour, minute=parsed.minute, second=parsed.second)
    return valor.isoformat(timespec="seconds")


def preparar_historico(rows):
    eventos = {}
    for row in rows:
        remessa = row.get("numero_remessa")
        evento = {
            "remessa": str(remessa) if remessa is not None else None,
            "data_hora": data_hora(row.get("data_remessa"), row.get("hora_remessa")),
            "hora_informada": bool(row.get("hora_remessa")),
            "destino": row.get("destino"),
            "situacao": row.get("situacao"),
            "despacho": row.get("despacho"),
            "data_hora_despacho": data_hora(row["dt_despacho"], row.get("hr_despacho")) if row.get("dt_despacho") else None,
        }
        if not isinstance(evento["destino"], str) or not evento["destino"].strip():
            raise ValueError("Movimentação sem destino; comparação interrompida.")
        # Sem identificador externo, uma correção pode aparecer como inclusão/remoção.
        # Isso é sinalizado, sem apagar silenciosamente o histórico anterior.
        identidade = json.dumps([evento[k] for k in ("data_hora", "destino", "situacao", "despacho", "data_hora_despacho")], ensure_ascii=False)
        chave = "remessa:" + str(remessa) if remessa is not None else "hash:" + hashlib.sha256(identidade.encode()).hexdigest()
        evento["id"] = chave
        if chave in eventos and eventos[chave] != evento:
            raise ValueError("Identificador de remessa com conteúdos divergentes.")
        eventos[chave] = evento
    return sorted(eventos.values(), key=lambda e: (e["data_hora"], e["id"]))


def classificar_historico(eventos, fluxo):
    vistos = set()
    resultado = []
    # Eventos com o mesmo horário não estabelecem ordem entre si.
    from itertools import groupby
    for _, grupo in groupby(eventos, key=lambda e: e["data_hora"]):
        etapas_grupo = set()
        for evento in grupo:
            etapa_base = fluxo["destinos"].get(chave_texto(evento["destino"]))
            etapa = etapa_base
            for regra in fluxo.get("regras_retorno", []):
                if etapa_base == regra["etapa_destino"] and regra["apos_etapa"] in vistos:
                    etapa = regra["etapa_resultante"]
            info = fluxo["etapas"].get(etapa, {})
            resultado.append({**evento, "etapa": etapa, "posicao_fluxo": info.get("posicao"),
                              "descricao_etapa": info.get("descricao"), "destino_parametrizado": etapa is not None})
            if etapa_base:
                etapas_grupo.add(etapa_base)
        vistos.update(etapas_grupo)
    return resultado


def abrir_banco(path):
    path.parent.mkdir(parents=True, exist_ok=True)
    banco = sqlite3.connect(path, timeout=30, isolation_level=None)
    banco.execute("CREATE TABLE IF NOT EXISTS consultas_individuais (numero TEXT PRIMARY KEY, consultado_em TEXT NOT NULL, dados TEXT NOT NULL)")
    return banco


def _carregar_antigos_canonicos(banco, numero):
    """Carrega movimentações já persistidas na tabela canônica `movimentacoes`, se existir."""
    tem_tab = banco.execute(
        "SELECT 1 FROM sqlite_master WHERE type='table' AND name='movimentacoes'"
    ).fetchone()
    if not tem_tab:
        return None
    rows = banco.execute(
        """
        SELECT chave_movimento, numero_remessa, data_hora_iso, hora_informada,
               destino, situacao, despacho, data_hora_despacho_iso
        FROM movimentacoes
        WHERE numero_processo = ?
        """,
        (numero,),
    ).fetchall()
    if not rows:
        return None
    proc_row = banco.execute(
        "SELECT situacao_portal FROM processos WHERE numero_processo = ?", (numero,)
    ).fetchone()
    antigos = {}
    for chave_mov, rem, dt_iso, hora_inf, dest, sit, desp, dt_desp in rows:
        dt_norm = dt_iso.replace(" ", "T")
        if len(dt_norm) == 16:
            dt_norm += ":00"
        elif len(dt_norm) == 10:
            dt_norm += "T00:00:00"
        dt_desp_norm = None
        if dt_desp:
            dt_desp_norm = dt_desp.replace(" ", "T")
            if len(dt_desp_norm) == 16:
                dt_desp_norm += ":00"
            elif len(dt_desp_norm) == 10:
                dt_desp_norm += "T00:00:00"
        ev_id = "remessa:" + str(rem) if rem is not None and str(rem).strip() != "" else chave_mov
        antigos[ev_id] = {
            "remessa": str(rem) if rem is not None else None,
            "data_hora": dt_norm,
            "hora_informada": bool(hora_inf),
            "destino": dest,
            "situacao": sit,
            "despacho": desp,
            "data_hora_despacho": dt_desp_norm,
            "id": ev_id,
        }
    return {"eventos": antigos, "situacao_portal": proc_row[0] if proc_row else None}


def comparar_e_salvar(banco, numero, processo, rows, fluxo, pos_salvar_hook=None):
    eventos = preparar_historico(rows)
    banco.execute("BEGIN IMMEDIATE")
    try:
        anterior_row = banco.execute("SELECT consultado_em, dados FROM consultas_individuais WHERE numero=?", (numero,)).fetchone()
        anterior = json.loads(anterior_row[1]) if anterior_row else None
        if anterior is not None:
            antigos = {e["id"]: e for e in anterior["eventos"]}
            situacao_anterior = anterior.get("situacao_portal")
        else:
            canonico = _carregar_antigos_canonicos(banco, numero)
            if canonico is not None:
                antigos = canonico["eventos"]
                situacao_anterior = canonico["situacao_portal"]
            else:
                antigos = {}
                situacao_anterior = None
        atuais = {e["id"]: e for e in eventos}
        ausentes = sorted(set(antigos) - set(atuais))
        if ausentes:
            raise FalhaConsulta("erro", "O portal omitiu movimentações já conhecidas; possível histórico parcial ou remoção. Estado anterior preservado.")
        incluidos = [e["id"] for e in eventos if e["id"] not in antigos]
        alterados = [e["id"] for e in eventos if e["id"] in antigos and e != antigos[e["id"]]]
        classificados = classificar_historico(eventos, fluxo)
        mais_recentes = [e for e in classificados if e["data_hora"] == eventos[-1]["data_hora"]] if eventos else []
        for evento in classificados:
            evento["data_hora_ultima_atualizacao"] = max(evento["data_hora"], evento["data_hora_despacho"] or evento["data_hora"])
        ultima_data = max((e["data_hora_ultima_atualizacao"] for e in classificados), default=None)
        atualizacoes_recentes = {e["id"] for e in classificados if e["data_hora_ultima_atualizacao"] == ultima_data}
        tem_baseline_previo = anterior is not None or bool(antigos)
        destaques = atualizacoes_recentes if not tem_baseline_previo else set(incluidos + alterados)
        for evento in classificados:
            evento["mais_recente"] = any(e["id"] == evento["id"] for e in mais_recentes)
            evento["atualizacao_mais_recente"] = evento["id"] in atualizacoes_recentes
            evento["novo"] = evento["id"] in destaques
            evento["alterado"] = evento["id"] in alterados
        # Mais de um movimento simultâneo é devolvido sem escolher um setor arbitrário.
        mais_recentes = [e for e in classificados if e["mais_recente"]]
        agora = datetime.now(timezone.utc).isoformat(timespec="seconds")
        situacao = processo.get("situacao")
        situacao_alterada = tem_baseline_previo and situacao != situacao_anterior
        retorno = {
            "resultado": "ok", "processo": numero, "primeira_consulta": not tem_baseline_previo,
            "houve_andamento_novo": bool(destaques),
            "situacao_portal": situacao,
            "situacao_portal_anterior": situacao_anterior,
            "situacao_portal_alterada": situacao_alterada,
            "houve_novidade": bool(destaques) or situacao_alterada,
            "consultado_em": agora, "consulta_anterior_em": anterior_row[0] if anterior_row else None,
            "total_movimentacoes": len(eventos),
            "quantidade_movimentacoes_adicionadas": len(incluidos) if tem_baseline_previo else 0,
            "quantidade_movimentacoes_alteradas": len(alterados),
            "ultima_movimentacao": mais_recentes[0] if len(mais_recentes) == 1 else None,
            "movimentacoes_mais_recentes": mais_recentes,
            "data_hora_ultima_atualizacao": ultima_data,
            "atualizacoes_mais_recentes": [e for e in classificados if e["atualizacao_mais_recente"]],
            "novidades": [e for e in classificados if e["novo"]],
            "historico": classificados,
            "destinos_sem_parametro": sorted({e["destino"] for e in classificados if not e["destino_parametrizado"]}),
            "aviso": "A posição no fluxo não comprova pagamento ou arquivamento. Horários do portal são locais, sem fuso informado.",
        }
        estado = {"eventos": eventos, "situacao_portal": situacao, "ultima_movimentacao": retorno["ultima_movimentacao"]}
        banco.execute("INSERT INTO consultas_individuais VALUES (?, ?, ?) ON CONFLICT(numero) DO UPDATE SET consultado_em=excluded.consultado_em, dados=excluded.dados", (numero, agora, json.dumps(estado, ensure_ascii=False)))
        if pos_salvar_hook is not None:
            pos_salvar_hook(banco, retorno)
        banco.execute("COMMIT")
        return retorno
    except Exception:
        banco.execute("ROLLBACK")
        raise


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("processo", nargs="?")
    parser.add_argument("--banco", type=Path, default=HOME / "estado_processos.sqlite3")
    parser.add_argument("--config", type=Path)
    parser.add_argument("--fluxo", default="pagamento")
    parser.add_argument("--criar-config", type=Path, metavar="ARQUIVO")
    parser.add_argument("--navegador", choices=["msedge", "chrome", "chromium"], default="msedge")
    parser.add_argument("--visivel", action="store_true")
    parser.add_argument("--timeout", type=int, default=45)
    args = parser.parse_args(argv)
    banco = None
    try:
        if args.criar_config:
            # Modo exclusivo impede sobrescrever uma configuração já editada.
            with args.criar_config.open("x", encoding="utf-8") as arquivo:
                json.dump(CONFIG_PADRAO, arquivo, ensure_ascii=False, indent=2)
            print(json.dumps({"resultado": "config_criada", "arquivo": str(args.criar_config.resolve())}, ensure_ascii=False))
            return 0
        if not args.processo or not re.fullmatch(r"[0-9]{10}", args.processo):
            raise ValueError("Informe o número do processo com exatamente 10 dígitos.")
        if not 1 <= args.timeout <= 300:
            raise ValueError("Timeout deve estar entre 1 e 300 segundos.")
        config = json.loads(args.config.read_text(encoding="utf-8-sig")) if args.config else CONFIG_PADRAO
        fluxo = carregar_fluxo(config, args.fluxo)
        banco = abrir_banco(args.banco)
        processo, historico = consultar_portal(args.processo, args.timeout, args.navegador, args.visivel)
        retorno = comparar_e_salvar(banco, args.processo, processo, historico, fluxo)
        retorno["fluxo"] = args.fluxo
        codigo = 0
    except Exception as exc:
        resultado = exc.resultado if isinstance(exc, FalhaConsulta) else "erro"
        retorno = {"resultado": resultado, "processo": args.processo, "houve_andamento_novo": None,
                   "erro": str(exc), "estado_anterior_preservado": True}
        if banco is not None:
            ultimo = banco.execute("SELECT consultado_em, dados FROM consultas_individuais WHERE numero=?", (args.processo,)).fetchone()
            if ultimo:
                retorno["ultima_consulta_com_sucesso"] = ultimo[0]
                retorno["ultima_movimentacao_conhecida"] = json.loads(ultimo[1])["ultima_movimentacao"]
        codigo = {"nao_encontrado": 2, "restrito": 3}.get(resultado, 1)
    finally:
        if banco is not None:
            banco.close()
    print(json.dumps(retorno, ensure_ascii=False, indent=2))
    return codigo


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
