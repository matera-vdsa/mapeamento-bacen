# -*- coding: utf-8 -*-
"""Cópia congelada do IF.data em historico/copia-ifdata/ — o insumo do ensaio com a API fora.

Por que existe: de 30/11 a 04/12/2026 a API do IF.data devolveu HTTP 500 em toda consulta de
dados, e a validação só foi possível com uma cópia guardada antes. O gerador renova a cópia
sozinho quando chega trimestre novo (uma vez por trimestre, ~10 chamadas). A leitura da cópia
fica em codigo/ferramentas/ensaio_ifdata.py.

Só substitui a cópia anterior se TODOS os arquivos vierem completos; nunca levanta exceção.
"""
import datetime as dt
import gzip
import json
import shutil
import tempfile
from pathlib import Path

SUBPASTA = Path("historico") / "copia-ifdata"
RELATORIOS_INDICADORES = ("10", "14", "5")      # ifdata_indicadores.py (TipoInstituicao=1)


def anomes_menos(anomes, meses):
    a, m = int(anomes[:4]), int(anomes[4:])
    total = a * 12 + (m - 1) - meses
    return f"{total // 12}{total % 12 + 1:02d}"


def data_base_da_copia(base):
    try:
        return json.loads((Path(base) / SUBPASTA / "manifesto.json").read_text(encoding="utf-8"))["data_base"]
    except (OSError, ValueError, KeyError):
        return ""


def _grava(pasta, nome, linhas):
    with gzip.open(pasta / f"{nome}.json.gz", "wt", encoding="utf-8") as f:
        json.dump({"value": linhas}, f, ensure_ascii=False)


def congela(base, db, fetch_json, olinda, fetch_cadastro):
    """Baixa o que o gerador lê do IF.data para a data-base `db` e a base do YoY.
    -> (ok, mensagem). A cópia anterior só é trocada se tudo vier completo."""
    base = Path(base)
    base_yoy, tri_anterior = anomes_menos(db, 12), anomes_menos(db, 3)
    url_val = (f"{olinda}/IFDATA/versao/v1/odata/IfDataValores("
               f"AnoMes=@AnoMes,TipoInstituicao=@TipoInstituicao,Relatorio=@Relatorio)")
    tmp = None
    try:
        (base / "historico").mkdir(exist_ok=True)
        tmp = Path(tempfile.mkdtemp(prefix="copia-ifdata-", dir=base / "historico"))
        manifesto = {"data_base": db, "base_yoy": base_yoy, "arquivos": {}}
        for am in (db, tri_anterior):            # os 2 trimestres que o histórico revalida
            rows = fetch_cadastro(am)
            if not rows:
                return False, f"cópia do IF.data não renovada: cadastro {am} não veio"
            _grava(tmp, f"cadastro-{am}", rows)
            manifesto["arquivos"][f"cadastro-{am}"] = len(rows)
        pedidos = [(am, 3, "1") for am in (db, base_yoy)] + \
                  [(am, 1, r) for am in (db, base_yoy) for r in RELATORIOS_INDICADORES]
        for am, ti, rel in pedidos:
            data = fetch_json(url_val, {"@AnoMes": am, "@TipoInstituicao": ti, "@Relatorio": f"'{rel}'",
                                        "$format": "json", "$top": 200000})
            rows = data.get("value") if isinstance(data, dict) else None
            if not rows:
                return False, f"cópia do IF.data não renovada: {am} tipo {ti} relatório {rel} não veio"
            _grava(tmp, f"valores-{am}-t{ti}-r{rel}", rows)
            manifesto["arquivos"][f"valores-{am}-t{ti}-r{rel}"] = len(rows)
        manifesto["congelado_em"] = dt.datetime.now().strftime("%d/%m/%Y %H:%M")
        (tmp / "manifesto.json").write_text(json.dumps(manifesto, ensure_ascii=False, indent=1),
                                            encoding="utf-8")
        destino = base / SUBPASTA
        if destino.exists():
            shutil.rmtree(destino)
        tmp.rename(destino)
        tmp = None
        return True, (f"cópia do IF.data renovada para ensaios: data-base {db}, "
                      f"{len(manifesto['arquivos'])} arquivos")
    except Exception as e:                       # noqa: BLE001 - nunca derruba a execução
        return False, f"cópia do IF.data não renovada: {e.__class__.__name__}"
    finally:
        if tmp is not None and tmp.exists():
            shutil.rmtree(tmp, ignore_errors=True)
