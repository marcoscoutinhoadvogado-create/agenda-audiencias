"""Integração com o DJEN (Diário de Justiça Eletrônico Nacional – CNJ).

Duas responsabilidades, ambas sem dependência do Flask:

* ``buscar_comunicacoes``: consulta a API pública de comunicações processuais
  (https://comunicaapi.pje.jus.br) filtrando por advogado (OAB/UF ou nome).
* ``interpretar``: lê o texto da publicação e identifica designação,
  redesignação ou cancelamento de audiência (data, hora, tipo, modalidade).
"""
import json
import re
import time
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
from datetime import date

API_URL = "https://comunicaapi.pje.jus.br/api/v1/comunicacao"
POR_PAGINA = 100
MAX_PAGINAS = 30


# ── Consulta à API ────────────────────────────────────────────────────────────

class DjenErro(RuntimeError):
    pass


def _get(params, tentativas=3):
    url = f"{API_URL}?{urllib.parse.urlencode(params)}"
    req = urllib.request.Request(url, headers={"Accept": "application/json",
                                               "User-Agent": "agenda-audiencias"})
    ultimo = None
    for i in range(tentativas):
        try:
            with urllib.request.urlopen(req, timeout=30) as r:
                return json.loads(r.read().decode("utf-8"))
        except urllib.error.HTTPError as e:
            ultimo = e
            if e.code == 429 or e.code >= 500:      # limite de taxa / indisponibilidade
                time.sleep(2 * (i + 1))
                continue
            raise DjenErro(f"DJEN respondeu HTTP {e.code}") from e
        except (urllib.error.URLError, TimeoutError, json.JSONDecodeError) as e:
            ultimo = e
            time.sleep(2 * (i + 1))
    raise DjenErro(f"Falha ao consultar o DJEN: {ultimo}")


def buscar_comunicacoes(inicio: date, fim: date, *, oab=None, uf_oab=None,
                        nome_advogado=None, tribunal=None, fetch=_get):
    """Devolve todas as comunicações disponibilizadas entre ``inicio`` e ``fim``.

    ``fetch`` é injetável para testes. Informe ``oab`` + ``uf_oab`` ou
    ``nome_advogado``.
    """
    if not (oab or nome_advogado):
        raise DjenErro("Informe a OAB (DJEN_OAB/DJEN_UF) ou o nome do advogado (DJEN_NOME).")
    base = {
        "dataDisponibilizacaoInicio": inicio.isoformat(),
        "dataDisponibilizacaoFim": fim.isoformat(),
        "itensPorPagina": POR_PAGINA,
    }
    if oab:
        base["numeroOab"] = re.sub(r"\D", "", oab)
        if uf_oab:
            base["ufOab"] = uf_oab.upper()
    if nome_advogado:
        base["nomeAdvogado"] = nome_advogado
    if tribunal:
        base["siglaTribunal"] = tribunal.upper()

    itens = []
    for pagina in range(1, MAX_PAGINAS + 1):
        dados = fetch({**base, "pagina": pagina})
        lote = dados.get("items") or []
        itens.extend(lote)
        if len(lote) < POR_PAGINA:
            break
    return itens


# ── Leitura do texto ──────────────────────────────────────────────────────────

MESES = {m: i for i, m in enumerate(
    ["janeiro", "fevereiro", "marco", "abril", "maio", "junho", "julho",
     "agosto", "setembro", "outubro", "novembro", "dezembro"], 1)}

_TIPOS = [  # ordem importa: o mais específico primeiro
    ("Una", r"\bun[ao]s?\b|\bunica\b(?=.{0,20}audiencia)"),
    ("Instrução", r"instrucao"),
    ("Conciliação", r"concilia"),
    ("Inicial", r"\binicial\b"),
    ("Julgamento", r"julgamento|encerramento"),
    ("Perícia", r"pericia"),
]


def _norm(s):
    s = unicodedata.normalize("NFKD", s or "")
    s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", s).lower()


def limpar_html(texto):
    texto = re.sub(r"<[^>]+>", " ", texto or "")
    return re.sub(r"\s+", " ", texto).strip()


_DATA_NUM = r"(\d{1,2})\s*/\s*(\d{1,2})\s*/\s*(\d{4})"
_DATA_EXT = r"(\d{1,2})\s*(?:o|º)?\s*de\s+([a-z]+)\s+de\s+(\d{4})"
_HORA = r"(?:as|a|horas?|hs?)?\s*(\d{1,2})\s*(?:h|:|horas?)\s*(\d{2})?"


def _achar_data(trecho):
    """Primeira data (dd/mm/aaaa ou 'dd de mês de aaaa') do trecho normalizado."""
    achados = []
    for m in re.finditer(_DATA_NUM, trecho):
        achados.append((m.start(), m.end(), int(m[1]), int(m[2]), int(m[3])))
    for m in re.finditer(_DATA_EXT, trecho):
        mes = MESES.get(m[2])
        if mes:
            achados.append((m.start(), m.end(), int(m[1]), mes, int(m[3])))
    for ini, fim, d, mes, a in sorted(achados):
        try:
            return date(a, mes, d), fim
        except ValueError:
            continue
    return None, 0


def _achar_hora(trecho):
    m = re.search(r"(?<!\d)(\d{1,2})\s*(?:h|:|horas?)\s*(\d{2})?(?:\s*min)?", trecho)
    if not m:
        return ""
    h, mi = int(m[1]), int(m[2] or 0)
    return f"{h:02d}:{mi:02d}" if 0 <= h < 24 and 0 <= mi < 60 else ""


def interpretar(texto):
    """Analisa o texto de uma publicação.

    Retorna ``None`` se não houver menção a audiência; caso contrário um dict:
    ``acao`` ('designada' | 'redesignada' | 'cancelada'), ``data`` (date|None),
    ``hora`` ('HH:MM'|''), ``tipo``, ``modalidade``.
    """
    t = _norm(limpar_html(texto))
    if "audiencia" not in t:
        return None

    cancelada = bool(re.search(
        r"audiencia[^.]{0,80}(cancelad|adiad|dispensad|retirad[ao] de pauta)"
        r"|(cancel|adi)(a|ou|am|ando)[^.]{0,40}audiencia|retirad[ao] de pauta", t))
    redesig = bool(re.search(r"redesign", t))

    # Âncora: a menção à audiência mais próxima de uma data futura.
    pos = [m.start() for m in re.finditer(r"audiencia", t)]
    data = None
    corte = 0
    for p in pos:
        trecho = t[p:p + 260]
        data, corte = _achar_data(trecho)
        if data:
            hora = _achar_hora(trecho[corte:corte + 60]) or _achar_hora(trecho[:corte])
            janela = t[max(0, p - 120):p + 260]
            break
    else:
        hora, janela = "", t[:400]

    if not data:
        # redesignação costuma citar a data após o verbo, antes da palavra "audiência"
        for m in re.finditer(r"designad[ao][^.]{0,60}", t):
            data, corte = _achar_data(m.group(0))
            if data:
                hora = _achar_hora(m.group(0)[corte:])
                janela = t
                break

    tipo = ""
    for nome, rx in _TIPOS:
        if re.search(rx, janela):
            tipo = nome
            break

    if re.search(r"telepresencial|videoconferencia|por video|teams|zoom|meet", janela):
        modalidade = "Telepresencial"
    elif re.search(r"semipresencial|hibrid", janela):
        modalidade = "Híbrida"
    elif re.search(r"presencial", janela):
        modalidade = "Presencial"
    else:
        modalidade = ""

    if cancelada and not (redesig and data):
        acao = "cancelada"
    elif redesig:
        acao = "redesignada"
    else:
        acao = "designada"
    return {"acao": acao, "data": data, "hora": hora, "tipo": tipo, "modalidade": modalidade}


def cliente_da_comunicacao(item):
    """Nome do cliente: polo ativo (reclamante) quando houver, senão o primeiro destinatário."""
    dest = item.get("destinatarios") or []
    for d in dest:
        if (d.get("polo") or "").upper() == "A" and d.get("nome"):
            return d["nome"].strip().title()
    return (dest[0].get("nome", "").strip().title() if dest else "")
