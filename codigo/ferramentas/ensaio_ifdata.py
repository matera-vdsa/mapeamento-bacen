# -*- coding: utf-8 -*-
"""Ensaio com o IF.data congelado: valida o radar mesmo com a API do IF.data fora do ar.

Por que existe: de 30/11 a 04/12/2026 a API de dados abertos do IF.data (Olinda) devolveu
HTTP 500 em toda consulta de dados, e sem ela não havia como validar o caminho sadio do
gerador. Este utilitário guarda uma cópia do IF.data enquanto a API está no ar e, depois,
roda o gerador ou os testes numa CÓPIA da ferramenta servindo o IF.data dessa cópia. As
demais fontes (BcBase, Pix, processos, juros, Open Finance) continuam vindo ao vivo.

Nada aqui altera a pasta real da ferramenta, com uma exceção: `congelar` grava a cópia em
historico/copia-ifdata/ (fora do git, como todo o historico/).

Uso, a partir da pasta da ferramenta:
  python codigo/ferramentas/ensaio_ifdata.py congelar            (com a API no ar)
  python codigo/ferramentas/ensaio_ifdata.py copiar  <pasta>     (cópia isolada)
  python codigo/ferramentas/ensaio_ifdata.py gerador <pasta>     (gerador na cópia)
  python codigo/ferramentas/ensaio_ifdata.py testes  <pasta>     (testes na cópia)

Limite conhecido: no ensaio o teste D7 (histórico de migrações == fonte atual) compara o
cache com ele mesmo, porque os trimestres antigos não são congelados. Ele só prova algo
com a API no ar.
"""
import gzip
import json
import shutil
import sys
import tempfile
from pathlib import Path

AQUI = Path(__file__).resolve().parent
BASE = AQUI.parent.parent                      # pasta da ferramenta (acima de codigo/)
SUBPASTA_COPIA = Path("historico") / "copia-ifdata"
RELATORIOS_INDICADORES = ("10", "14", "5")     # ifdata_indicadores.py (TipoInstituicao=1)


def _anomes_menos(anomes, meses):
    a, m = int(anomes[:4]), int(anomes[4:])
    total = a * 12 + (m - 1) - meses
    return f"{total // 12}{total % 12 + 1:02d}"


def _grava(pasta, nome, linhas):
    with gzip.open(pasta / f"{nome}.json.gz", "wt", encoding="utf-8") as f:
        json.dump({"value": linhas}, f, ensure_ascii=False)


def _le(pasta, nome):
    arq = pasta / f"{nome}.json.gz"
    if not arq.exists():
        return None
    with gzip.open(arq, "rt", encoding="utf-8") as f:
        return json.load(f)


# ---------------------------------------------------------------------------- congelar
def congelar():
    """Baixa, da API no ar, tudo o que o gerador lê do IF.data para a data-base atual e para
    a base do YoY. Só substitui a cópia anterior se TODOS os arquivos vierem completos."""
    sys.path.insert(0, str(BASE / "codigo"))
    import atualizar_mapeamento_bacen as g       # reusa fetch_json (truststore, retentativas)

    volumes = json.loads((BASE / "historico" / "volumes-fontes.json").read_text(encoding="utf-8"))
    db = str(volumes.get("_db_ifdata") or "")
    if len(db) != 6:
        raise SystemExit("Sem data-base do IF.data em historico/volumes-fontes.json — rode o radar antes.")
    base_yoy, tri_anterior = _anomes_menos(db, 12), _anomes_menos(db, 3)
    url_val = (f"{g.OLINDA}/IFDATA/versao/v1/odata/IfDataValores("
               f"AnoMes=@AnoMes,TipoInstituicao=@TipoInstituicao,Relatorio=@Relatorio)")
    tmp = Path(tempfile.mkdtemp(prefix="copia-ifdata-", dir=BASE / "historico"))
    manifesto = {"data_base": db, "base_yoy": base_yoy, "arquivos": {}}
    try:
        for am in (db, tri_anterior):            # os 2 trimestres que o histórico revalida
            rows = g._fetch_ifdata_cadastro(am)
            if not rows:
                raise SystemExit(f"IfDataCadastro {am} não veio — a API está no ar? Nada foi alterado.")
            _grava(tmp, f"cadastro-{am}", rows)
            manifesto["arquivos"][f"cadastro-{am}"] = len(rows)
        pedidos = [(am, 3, "1") for am in (db, base_yoy)] + \
                  [(am, 1, r) for am in (db, base_yoy) for r in RELATORIOS_INDICADORES]
        for am, ti, rel in pedidos:
            data = g.fetch_json(url_val, {"@AnoMes": am, "@TipoInstituicao": ti,
                                          "@Relatorio": f"'{rel}'", "$format": "json",
                                          "$top": 200000})
            rows = (data or {}).get("value") if isinstance(data, dict) else None
            if not rows:
                raise SystemExit(f"IfDataValores {am} tipo {ti} relatório {rel} não veio. Nada foi alterado.")
            _grava(tmp, f"valores-{am}-t{ti}-r{rel}", rows)
            manifesto["arquivos"][f"valores-{am}-t{ti}-r{rel}"] = len(rows)
        import datetime as dt
        manifesto["congelado_em"] = dt.datetime.now().strftime("%d/%m/%Y %H:%M")
        (tmp / "manifesto.json").write_text(json.dumps(manifesto, ensure_ascii=False, indent=1),
                                            encoding="utf-8")
        destino = BASE / SUBPASTA_COPIA
        if destino.exists():
            shutil.rmtree(destino)
        tmp.rename(destino)
    finally:
        if tmp.exists():
            shutil.rmtree(tmp, ignore_errors=True)
    tamanho = sum(p.stat().st_size for p in (BASE / SUBPASTA_COPIA).iterdir()) / 1e6
    print(f"IF.data congelado: data-base {db} (YoY {base_yoy}), {len(manifesto['arquivos'])} "
          f"arquivos, {tamanho:.1f} MB em {SUBPASTA_COPIA}")


# ---------------------------------------------------------------------------- copiar
def copiar(destino):
    destino = Path(destino).resolve()
    if BASE in (destino, *destino.parents):
        raise SystemExit("A cópia não pode ficar dentro da pasta da ferramenta.")
    if destino.exists() and any(destino.iterdir()):
        raise SystemExit(f"{destino} já existe e não está vazia.")
    if not (BASE / SUBPASTA_COPIA / "manifesto.json").exists():
        raise SystemExit("Não há IF.data congelado — rode 'congelar' com a API no ar.")
    (destino / "relatorios").mkdir(parents=True, exist_ok=True)
    shutil.copytree(BASE / "codigo", destino / "codigo",
                    ignore=shutil.ignore_patterns("__pycache__"))
    shutil.copytree(BASE / "historico", destino / "historico")
    for nome in ("config.json", "dashboard-bacen.html"):
        if (BASE / nome).exists():
            shutil.copy2(BASE / nome, destino / nome)
    rel = BASE / "relatorios"
    for arq in sorted(rel.glob("mapeamento-bacen-*.xlsx"))[-2:] + sorted(rel.glob("novidades-*.txt"))[-1:]:
        shutil.copy2(arq, destino / "relatorios" / arq.name)
    print(f"Cópia isolada pronta em {destino}")
    return destino


# ---------------------------------------------------------------------------- servir
NAO_E_IFDATA = object()


def servidor(pasta):
    """Função (url, params) -> resposta do IF.data congelado; None se não há cópia daquele
    pedido; NAO_E_IFDATA para as outras fontes (que seguem ao vivo)."""
    copia = Path(pasta) / SUBPASTA_COPIA
    sr_cache = json.loads((Path(pasta) / "historico" / "ifdata-sr-cache.json").read_text(encoding="utf-8"))

    def servir(url, params, para_testes=False):
        if "IFDATA" not in url:
            return NAO_E_IFDATA
        p = params or {}
        am = str(p.get("@AnoMes"))
        if "IfDataCadastro" in url:
            dados = _le(copia, f"cadastro-{am}")
            if dados is None and para_testes and am in sr_cache.get("quarters", {}):
                # só o D7 pede trimestres antigos: devolve o próprio cache (vácuo no ensaio)
                dados = {"value": [{"CodInst": c, "Td": "I", "Sr": s, "CodConglomeradoPrudencial": None}
                                   for c, s in sr_cache["quarters"][am].items()]}
            return dados
        if "IfDataValores" in url:
            ti, rel = p.get("@TipoInstituicao"), str(p.get("@Relatorio")).strip("'")
            return _le(copia, f"valores-{am}-t{ti}-r{rel}")
        return None
    return servir


def _confere_pasta(pasta):
    pasta = Path(pasta).resolve()
    if pasta == BASE:
        raise SystemExit("Rode o ensaio numa CÓPIA (comando 'copiar'), nunca na pasta real.")
    if not (pasta / SUBPASTA_COPIA / "manifesto.json").exists():
        raise SystemExit(f"{pasta} não tem IF.data congelado (historico/copia-ifdata).")
    m = json.loads((pasta / SUBPASTA_COPIA / "manifesto.json").read_text(encoding="utf-8"))
    print(f"(ensaio: IF.data congelado em {m.get('congelado_em')}, data-base {m.get('data_base')})")
    sys.path.insert(0, str(pasta / "codigo"))
    return pasta


def gerador(pasta):
    pasta = _confere_pasta(pasta)
    servir = servidor(pasta)
    import atualizar_mapeamento_bacen as g
    real = g.fetch_json

    def fetch_json(url, params, *a, **k):
        r = servir(url, params)
        return real(url, params, *a, **k) if r is NAO_E_IFDATA else r
    g.fetch_json = fetch_json
    g.main()


def testes(pasta):
    pasta = _confere_pasta(pasta)
    servir = servidor(pasta)
    import requests
    import testes_validacao as tv
    real = tv.fetch

    def fetch(url, params):
        r = servir(url, params, para_testes=True)
        if r is NAO_E_IFDATA:
            return real(url, params)
        if r is None:
            raise requests.HTTPError(f"ensaio: sem IF.data congelado para {params}")
        return r
    tv.fetch = fetch
    tv.main()


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    cmd = sys.argv[1] if len(sys.argv) > 1 else ""
    if cmd == "congelar":
        congelar()
    elif cmd in ("copiar", "gerador", "testes") and len(sys.argv) > 2:
        {"copiar": copiar, "gerador": gerador, "testes": testes}[cmd](sys.argv[2])
    else:
        print(__doc__)
        sys.exit(2)
