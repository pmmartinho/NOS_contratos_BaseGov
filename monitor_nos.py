import io
import json
import os
import re
import zipfile
from datetime import datetime, timezone
import pandas as pd
import requests

DATASET_URL = (
    "https://dados.gov.pt/api/1/datasets/"
    "contratos-publicos-portal-base-impic-contratos-de-2012-a-2026/"
)

NIF_NOS = "502604751"
NIF_CLARANET = "503412031"

NIF_TO_OPERADORA = {
    "502604751": "NOS",
    "504615947": "MEO",
    "502544180": "VODAFONE",
    "503412031": "CLARANET",
}

OPERADORAS_ORDEM = ["NOS", "MEO", "VODAFONE", "CLARANET"]

SEEN_FILE = "contratos_vistos.json"
EXCEL_FILE = "contratos_telecom_2026.xlsx"
DASHBOARD_FILE = "docs/index.html"


def obter_recursos_2026():
    resp = requests.get(DATASET_URL, timeout=60)
    resp.raise_for_status()
    data = resp.json()

    candidatos = []
    for r in data.get("resources", []):
        titulo = (r.get("title") or "").lower()
        formato = (r.get("format") or "").lower()
        url = r.get("url") or ""
        if "2026" in titulo and formato in {"zip", "xlsx", "csv", "json"} and url:
            candidatos.append((r.get("last_modified", ""), formato, url, r.get("title")))

    if not candidatos:
        raise RuntimeError("Não foi encontrado um ficheiro de 2026 no dataset.")

    candidatos.sort(reverse=True)
    return candidatos


def carregar_ficheiro_tabular(url, formato):
    resp = requests.get(url, timeout=180)
    resp.raise_for_status()
    conteudo = io.BytesIO(resp.content)

    def _normalizar_json(raw_bytes):
        texto = raw_bytes.decode("utf-8-sig", errors="replace").strip()
        registos = None

        try:
            data = json.loads(texto)
            if isinstance(data, list):
                registos = data
            elif isinstance(data, dict) and data:
                for chave in ("data", "results", "records", "contratos", "Contratos", "items", "features"):
                    if chave in data and isinstance(data[chave], list):
                        registos = data[chave]
                        break
                if registos is None:
                    for v in data.values():
                        if isinstance(v, list) and len(v) > 0:
                            registos = v
                            break
                if registos is None:
                    primeiro_valor = next(iter(data.values()))
                    if isinstance(primeiro_valor, dict):
                        registos = [
                            {"_id_chave": k, **v} if isinstance(v, dict) else v
                            for k, v in data.items()
                        ]
                    else:
                        registos = [data]
        except Exception:
            linhas_json = []
            for ln in texto.splitlines():
                ln = ln.strip().rstrip(",")
                if not ln or ln in {"[", "]"}:
                    continue
                try:
                    obj = json.loads(ln)
                    if isinstance(obj, dict):
                        linhas_json.append(obj)
                except Exception:
                    continue
            if linhas_json:
                registos = linhas_json

        if not registos:
            print("Amostra do JSON (primeiros 400 chars):", texto[:400])
            return pd.DataFrame()

        df_json = pd.json_normalize(registos)

        for col in df_json.columns:
            if df_json[col].apply(lambda x: isinstance(x, (list, dict))).any():
                def _fmt_complex(val):
                    if isinstance(val, list):
                        partes = []
                        for item in val:
                            if isinstance(item, dict):
                                partes.append("|".join(f"{k}={v}" for k, v in item.items() if v is not None))
                            elif item is not None:
                                partes.append(str(item))
                        return "\n".join(partes)
                    if isinstance(val, dict):
                        return "|".join(f"{k}={v}" for k, v in val.items() if v is not None)
                    return "" if val is None or pd.isna(val) else str(val)

                df_json[col] = df_json[col].apply(_fmt_complex)
            else:
                df_json[col] = df_json[col].apply(lambda x: "" if x is None or pd.isna(x) else str(x))

        return df_json

    def _ler_bytes(raw_bytes, nome_alvo=""):
        baixa = (nome_alvo or "").lower()
        stripped = raw_bytes.lstrip()

        if baixa.endswith(".json") or stripped.startswith((b"{", b"[")):
            return _normalizar_json(raw_bytes)

        if baixa.endswith(".xml") or stripped.startswith((b"<?xml", b"<")):
            try:
                df_xml = pd.read_xml(io.BytesIO(raw_bytes), dtype=str)
                if len(df_xml.columns) > 0:
                    return df_xml
            except Exception:
                pass

        if baixa.endswith(".xlsx") or raw_bytes.startswith(b"PK\x03\x04"):
            try:
                return pd.read_excel(io.BytesIO(raw_bytes), engine="openpyxl", dtype=str)
            except Exception:
                pass

        for enc in ("utf-8-sig", "utf-8", "latin1"):
            for sep in (";", ",", "\t", "|", None):
                try:
                    kwargs = {"dtype": str}
                    if sep is None:
                        kwargs["sep"] = None
                        kwargs["engine"] = "python"
                    else:
                        kwargs["sep"] = sep
                    df_try = pd.read_csv(io.BytesIO(raw_bytes), encoding=enc, **kwargs)
                    if len(df_try.columns) > 1:
                        return df_try
                except Exception:
                    continue

        return pd.read_csv(io.BytesIO(raw_bytes), sep=None, engine="python", dtype=str)

    if formato == "zip":
        with zipfile.ZipFile(conteudo) as zf:
            nomes = [n for n in zf.namelist() if not n.endswith("/")]
            alvo = next(
                (n for n in nomes if n.lower().endswith((".json", ".xlsx", ".xls", ".csv", ".tsv", ".txt", ".xml"))),
                nomes[0],
            )
            print(f"Ficheiro extraído do ZIP: {alvo} (total no ZIP: {len(nomes)})")
            return _ler_bytes(zf.read(alvo), alvo)

    if formato == "csv":
        return _ler_bytes(conteudo.getvalue(), "dados.csv")

    return _ler_bytes(conteudo.getvalue(), "dados.json" if formato == "json" else "dados.xlsx")


def carregar_vistos():
    if os.path.exists(SEEN_FILE):
        with open(SEEN_FILE, "r", encoding="utf-8") as f:
            return set(json.load(f))
    return set()


def guardar_vistos(ids_vistos):
    with open(SEEN_FILE, "w", encoding="utf-8") as f:
        json.dump(sorted(ids_vistos), f, indent=2)


def identificar_operadoras(texto_adjudicatarios):
    if not texto_adjudicatarios:
        return [], []
    nifs_encontrados = []
    ops_encontradas = []
    for nif, op in NIF_TO_OPERADORA.items():
        if nif in texto_adjudicatarios:
            nifs_encontrados.append(nif)
            if op not in ops_encontradas:
                ops_encontradas.append(op)
    return nifs_encontrados, ops_encontradas


def extrair_campo_pipe(texto, chave):
    if not texto or pd.isna(texto):
        return ""
    match = re.search(rf"(?:^|\|){re.escape(chave)}=([^|]+)", str(texto))
    return match.group(1).strip() if match else ""


def extrair_cpv_info(texto_cpv):
    if not texto_cpv or pd.isna(texto_cpv):
        return "", "", ""
    s = str(texto_cpv)
    m_id = re.search(r"cpvID=([^|]+)", s)
    m_desc = re.search(r"cpvdescricao=([^|]+)", s)
    cpv_id = m_id.group(1).strip() if m_id else ""
    cpv_desc = m_desc.group(1).strip() if m_desc else ""
    cpv_div = cpv_id[:2] if len(cpv_id) >= 2 else ""
    return cpv_id, cpv_desc, cpv_div


def classificar_telco_it(cpv_id, cpv_div, cpv_desc, objeto, descritivo):
    txt = f"{objeto or ''} {descritivo or ''} {cpv_desc or ''}".lower()
    cpv_id_s = str(cpv_id or "").strip()
    div_s = str(cpv_div or "").strip()

    is_telco = div_s in {"64", "32"} or cpv_id_s.startswith(("724", "727", "5033"))
    is_it = div_s in {"48", "30"} or (div_s == "72" and not cpv_id_s.startswith(("724", "727")))

    if not is_telco and not is_it:
        if any(
            k in txt
            for k in [
                "telecomunica", "rede móvel", "rede movel", "voz fixa",
                "voz móvel", "voz movel", "sd-wan", "wan", "5g", "iot",
                "m2m", "conectividade",
            ]
        ):
            is_telco = True
        if any(
            k in txt
            for k in [
                "ciberseguran", "cloud", "software", "aplicação",
                "aplicacoes", "data", "inteligência artificial",
                "inteligencia artificial", "ia", "workplace", "itsm",
                "crm", "soc", "mdr",
            ]
        ):
            is_it = True

    if is_telco and is_it:
        return "Misto (Telco+ & IT)"
    if is_telco:
        return "Telco+"
    if is_it:
        return "IT"
    return "Outro / Não classificado"


def classificar_administracao(adjudicante_raw):
    raw = str(adjudicante_raw or "")
    tipo = extrair_campo_pipe(raw, "tipoEntidade").lower()
    nome = (extrair_campo_pipe(raw, "descEntContrato") or raw).lower()
    nif = extrair_campo_pipe(raw, "nifEntContrato").strip()

    if "autoridade local" in tipo:
        return "Administração Pública Local"
    if "administração central" in tipo or "domínio da defesa" in tipo:
        return "Administração Pública Central"
    if "autoridade regional" in tipo:
        return "Administração Regional"

    padroes_local = [
        r"\bmunic[ií]pio\b",
        r"\bc[aâ]mara municipal\b",
        r"\bjunta de freguesia\b",
        r"\bfreguesia de\b",
        r"\bservi[cç]os municipalizados\b",
        r"\bcomunidade intermunicipal\b",
        r"\b[aá]rea metropolitana\b",
        r"\bassocia[cç][aã]o de munic[ií]pios\b",
        r"\bempresa municipal\b",
        r"\beim\b",
        r"\bemt\b",
        r"\b,\s*e\.?m\.?(?:,|\s|$)",
        r"\b,\s*e\.?i\.?m\.?(?:,|\s|$)",
        r"\bpol[ií]cia municipal\b",
        r"\bteatro municipal\b",
    ]
    if any(re.search(p, nome) for p in padroes_local):
        return "Administração Pública Local"

    padroes_central = [
        r"\bminist[eé]rio\b",
        r"\bdire[cç][aã]o[- ]geral\b",
        r"\bdire[cç][aã]o executiva\b",
        r"\bsecretaria[- ]geral\b",
        r"\bautoridade tribut[aá]ria\b",
        r"\bseguran[cç]a social\b",
        r"\binstituto p[uú]blico\b",
        r"\bi\.?p\.?(?:,|\s|$)",
        r"\bunidade local de sa[uú]de\b",
        r"\bcentro hospitalar\b",
        r"\bhospital\b",
        r"\binstituto portugu[eê]s de oncologia\b",
        r"\bipo\b",
        r"\bagrupamento de escolas\b",
        r"\bescola secund[aá]ria\b",
        r"\bescola b[aá]sica\b",
        r"\buniversidade\b",
        r"\binstituto polit[eé]cnico\b",
        r"\bestado[- ]maior\b",
        r"\bex[eé]rcito\b",
        r"\bmarinha\b",
        r"\bfor[cç]a a[eé]rea\b",
        r"\bguarda nacional republicana\b",
        r"\bpol[ií]cia de seguran[cç]a p[uú]blica\b",
        r"\bpol[ií]cia judici[aá]ria\b",
        r"\bcomiss[aã]o de coordena[cç][aã]o e desenvolvimento regional\b",
        r"\bccdr\b",
        r"\bicnf\b",
        r"\binem\b",
        r"\binfarmed\b",
        r"\bspms\b",
        r"\bespap\b",
        r"\bama\b",
        r"\barte\s*-",
        r"\bbanco de portugal\b",
        r"\banacom\b",
        r"\bautoridade nacional de comunica[cç][oõ]es\b",
        r"\binfraestruturas de portugal\b",
        r"\bmuseus e monumentos de portugal\b",
        r"\bconselho superior\b",
        r"\btribunal\b",
        r"\bprocuradoria\b",
        r"\bassembleia da rep[uú]blica\b",
        r"\bpresid[eê]ncia do conselho\b",
    ]
    if nif.startswith("600") or any(re.search(p, nome) for p in padroes_central):
        return "Administração Pública Central"

    if any(k in nome for k in ["região autónoma", "regiao autonoma", "governo regional", "secretaria regional"]):
        return "Administração Regional"

    return "Outra / Não classificada"


def parse_preco(valor):
    if valor is None or pd.isna(valor):
        return None
    s = str(valor).strip().replace("€", "").replace(" ", "")
    if not s or s.lower() in {"nan", "none", "null"}:
        return None
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def encontrar_coluna(colunas, candidatos_exatos, substrings=None):
    mapa_lower = {c.lower(): c for c in colunas}
    for cand in candidatos_exatos:
        if cand.lower() in mapa_lower:
            return mapa_lower[cand.lower()]
    if substrings:
        for sub in substrings:
            encontrada = next((c for c in colunas if sub.lower() in c.lower()), None)
            if encontrada:
                return encontrada
    return None


def avaliar_entidade(texto_adj, texto_conc, nif_alvo, termos_nome):
    adj = str(texto_adj or "")
    conc = str(texto_conc or "")

    ganhou = (nif_alvo in adj) if nif_alvo else False
    if not ganhou and termos_nome:
        ganhou = any(re.search(rf"\b{re.escape(nm)}\b", adj, flags=re.IGNORECASE) for nm in termos_nome)

    concorreu = (nif_alvo in conc) if nif_alvo else False
    if not concorreu and termos_nome:
        concorreu = any(re.search(rf"\b{re.escape(nm)}\b", conc, flags=re.IGNORECASE) for nm in termos_nome)

    participou = "Sim" if (ganhou or concorreu) else "Não"
    estado = (
        "Ganhou" if ganhou
        else ("Concorreu e perdeu" if concorreu else "Não consta em concorrentes")
    )
    return participou, estado


def agregar_para_dashboard(df_vista):
    cols = list(df_vista.columns)
    col_proc_id = encontrar_coluna(cols, ["idprocedimento", "id_procedimento"], ["procedimento"])
    col_id = encontrar_coluna(cols, ["idcontrato", "id", "id_contrato", "ncontrato"])
    col_adj = encontrar_coluna(cols, ["adjudicante"])
    col_preco = encontrar_coluna(
        cols, ["precoContratual", "valorContrato"], ["precocontratual", "contratual", "preco", "valor"]
    )
    col_preco_base = encontrar_coluna(cols, ["precoBaseProcedimento", "precoBase"], ["precobase", "base"])

    if not col_proc_id:
        return df_vista.copy()

    df_tmp = df_vista.copy()
    df_tmp["_chave_agregacao"] = df_tmp.apply(
        lambda r: (
            f"{r.get('operadora', '')}::{str(r[col_proc_id]).strip()}"
            if pd.notna(r[col_proc_id]) and str(r[col_proc_id]).strip()
            else f"{r.get('operadora', '')}::id_{str(r[col_id]).strip() if col_id and pd.notna(r[col_id]) else r.name}"
        ),
        axis=1,
    )
    df_tmp["_preco_num"] = df_tmp[col_preco].apply(parse_preco).fillna(0.0) if col_preco else 0.0
    df_tmp["_base_num"] = df_tmp[col_preco_base].apply(parse_preco).fillna(0.0) if col_preco_base else 0.0

    linhas_agregadas = []
    for _, grp in df_tmp.groupby("_chave_agregacao", sort=False):
        base_row = grp.iloc[0].copy()

        soma_preco = grp["_preco_num"].sum()
        if col_preco and soma_preco > 0:
            base_row[col_preco] = f"{soma_preco:.2f}"

        valores_base_validos = [v for v in grp["_base_num"] if v > 0]
        if col_preco_base and valores_base_validos:
            base_row[col_preco_base] = f"{max(valores_base_validos):.2f}"

        if col_adj:
            valores_ent = {}
            for _, r in grp.iterrows():
                raw_adj = "" if pd.isna(r[col_adj]) else str(r[col_adj]).strip()
                nome_ent = extrair_campo_pipe(raw_adj, "descEntContrato") or raw_adj
                if nome_ent:
                    valores_ent[nome_ent] = valores_ent.get(nome_ent, 0.0) + float(r["_preco_num"])

            ordenadas = sorted(valores_ent.items(), key=lambda x: x[1], reverse=True)
            if len(ordenadas) > 2:
                top2_str = "; ".join(f"{nome} ({val:,.2f} €)" for nome, val in ordenadas[:2])
                extra_cnt = len(ordenadas) - 2
                base_row["_entidade_agregada"] = f"{top2_str} (+ {extra_cnt} entidades adicionais)"
            elif len(ordenadas) == 2:
                base_row["_entidade_agregada"] = "; ".join(f"{nome} ({val:,.2f} €)" for nome, val in ordenadas)
            elif len(ordenadas) == 1:
                base_row["_entidade_agregada"] = ordenadas[0][0]
            else:
                base_row["_entidade_agregada"] = ""
        else:
            base_row["_entidade_agregada"] = ""

        tipos_adm = sorted({str(v).strip() for v in grp.get("tipo_administracao", []) if str(v).strip()})
        if len(tipos_adm) > 1:
            base_row["tipo_administracao"] = "Mista (" + " / ".join(tipos_adm) + ")"
        elif len(tipos_adm) == 1:
            base_row["tipo_administracao"] = tipos_adm[0]

        linhas_agregadas.append(base_row)

    return pd.DataFrame(linhas_agregadas)


def gerar_dashboard_html(df_vista, titulo_origem, data_atualizacao_fonte):
    os.makedirs(os.path.dirname(DASHBOARD_FILE), exist_ok=True)
    df_agg = agregar_para_dashboard(df_vista)
    cols = list(df_agg.columns)

    col_id = encontrar_coluna(cols, ["idcontrato", "id", "id_contrato"])
    col_tipo_contrato = encontrar_coluna(cols, ["tipoContrato"], ["tipocontrato"])
    col_proc = encontrar_coluna(cols, ["tipoprocedimento"], ["procedimento"])
    col_obj = encontrar_coluna(cols, ["objectoContrato", "objetoContrato"], ["objecto", "objeto"])
    col_desc = encontrar_coluna(cols, ["descContrato", "descricaoContrato"], ["desccontrato", "descricao"])
    col_adj = encontrar_coluna(cols, ["adjudicante"])
    col_adjs = encontrar_coluna(cols, ["adjudicatarios"], ["adjudicat"])
    col_conc = encontrar_coluna(cols, ["concorrentes"], ["concorrent"])
    col_preco_base = encontrar_coluna(cols, ["precoBaseProcedimento", "precoBase"], ["precobase", "base"])
    col_preco_contratual = encontrar_coluna(
        cols, ["precoContratual", "valorContrato"], ["precocontratual", "contratual", "preco", "valor"]
    )
    col_data_pub = encontrar_coluna(cols, ["dataPublicacao"], ["publicacao"])
    col_data_cel = encontrar_coluna(cols, ["dataCelebracaoContrato", "dataCelebracao"], ["celebracao"])

    def val_str(row, col, max_len=None):
        if not col or pd.isna(row[col]):
            return ""
        s = str(row[col]).strip()
        if s.lower() in {"nan", "none", "null"}:
            return ""
        return s[:max_len] if max_len else s

    registos = []
    for _, row in df_agg.iterrows():
        adjudicante_raw = val_str(row, col_adj)
        entidade_limpa = extrair_campo_pipe(adjudicante_raw, "descEntContrato") or adjudicante_raw
        entidade_final = str(row.get("_entidade_agregada") or "").strip() or entidade_limpa

        adjs_raw = val_str(row, col_adjs)
        vencedor_limpo = extrair_campo_pipe(adjs_raw, "descEntContrato") or adjs_raw

        registos.append({
            "operadora": str(row.get("operadora", "") or ""),
            "classePortfolio": str(row.get("classe_portefolio", "Outro / Não classificado") or "Outro / Não classificado"),
            "tipoAdmin": str(row.get("tipo_administracao", "Outra / Não classificada") or "Outra / Não classificada"),
            "nosEstado": str(row.get("nos_estado", "") or ""),
            "claranetEstado": str(row.get("claranet_estado", "") or ""),
            "id": val_str(row, col_id),
            "tipoContrato": val_str(row, col_tipo_contrato),
            "procedimento": val_str(row, col_proc),
            "entidade": entidade_final,
            "vencedor": vencedor_limpo,
            "concorrentes": val_str(row, col_conc),
            "objeto": val_str(row, col_obj),
            "descritivo": val_str(row, col_desc),
            "precoBase": parse_preco(row[col_preco_base]) if col_preco_base else None,
            "preco": parse_preco(row[col_preco_contratual]) if col_preco_contratual else None,
            "dataPublicacao": val_str(row, col_data_pub, 10),
            "dataCelebracao": val_str(row, col_data_cel, 10),
            "dataExtracao": str(row.get("data_extracao_utc", "") or "")[:10],
        })

    payload_json = json.dumps(registos, ensure_ascii=False).replace("</", "<\\/")
    gerado_em = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC")

    template = """<!DOCTYPE html>
<html lang="pt">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Contratos Públicos Telecom & IT 2026 — NOS, MEO, Vodafone & Claranet</title>
  <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
  <style>
    :root {
      --bg: #0f172a;
      --card: #1e293b;
      --border: #334155;
      --text: #f8fafc;
      --muted: #94a3b8;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
      background: var(--bg);
      color: var(--text);
      padding: 20px;
    }
    .container { max-width: 1580px; margin: 0 auto; }
    h1 { margin: 0 0 6px; font-size: 1.5rem; }
    .meta { color: var(--muted); font-size: 0.85rem; margin-bottom: 16px; }
    .tabs { display: flex; gap: 8px; margin-bottom: 14px; flex-wrap: wrap; }
    .tab-btn {
      width: auto;
      padding: 9px 14px;
      border-radius: 10px;
      background: var(--card);
      border: 1px solid var(--border);
      color: var(--muted);
      font-weight: 600;
    }
    .tab-btn.active {
      background: #0ea5e9;
      border-color: #38bdf8;
      color: #0f172a;
    }
    .delta-bar {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
      gap: 10px;
      margin-bottom: 18px;
    }
    .delta-pill {
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 10px;
      padding: 10px 12px;
      font-size: 0.82rem;
    }
    .kpis {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(210px, 1fr));
      gap: 14px;
      margin-bottom: 20px;
    }
    .card {
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 12px;
      padding: 16px;
    }
    .kpi-label { color: var(--muted); font-size: 0.8rem; text-transform: uppercase; }
    .kpi-val { font-size: 1.45rem; font-weight: 700; margin-top: 6px; }
    .kpi-sub { color: var(--muted); font-size: 0.8rem; margin-top: 4px; }
    .grid-2 {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(340px, 1fr));
      gap: 16px;
      margin-bottom: 20px;
    }
    .filters {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(185px, 1fr));
      gap: 10px;
      margin-bottom: 14px;
      align-items: end;
    }
    .filter-group {
      display: flex;
      flex-direction: column;
      gap: 4px;
    }
    .filter-group label {
      font-size: 0.72rem;
      color: var(--muted);
      text-transform: uppercase;
      letter-spacing: 0.03em;
    }
    select, input, button {
      background: var(--bg);
      color: var(--text);
      border: 1px solid var(--border);
      border-radius: 8px;
      padding: 8px 10px;
      font-size: 0.85rem;
      width: 100%;
    }
    button { cursor: pointer; background: #334155; font-weight: 600; }
    button:hover { background: #475569; }
    .results-bar { color: var(--muted); font-size: 0.82rem; margin-bottom: 10px; }
    .table-wrap { overflow-x: auto; max-height: 70vh; }
    table { width: 100%; border-collapse: collapse; font-size: 0.82rem; }
    th, td {
      text-align: left;
      padding: 9px 10px;
      border-bottom: 1px solid var(--border);
      vertical-align: top;
    }
    th {
      color: var(--muted);
      font-weight: 600;
      position: sticky;
      top: 0;
      background: var(--card);
      white-space: nowrap;
      z-index: 1;
    }
    .badge {
      display: inline-block;
      padding: 2px 8px;
      border-radius: 999px;
      font-size: 0.74rem;
      font-weight: 600;
      background: #0ea5e933;
      color: #7dd3fc;
      white-space: nowrap;
    }
    .badge-warn { background: #f59e0b33; color: #fcd34d; }
    .badge-ok { background: #22c55e33; color: #86efac; }
    .num { text-align: right; white-space: nowrap; }
    .nowrap { white-space: nowrap; }
    .col-text { min-width: 220px; max-width: 340px; }
  </style>
</head>
<body>
  <div class="container">
    <h1>Contratos Públicos Telecom & IT (2026) — NOS, MEO, Vodafone & Claranet</h1>
    <div class="meta">
      Fonte: __TITULO_ORIGEM__ (atualizado: __DATA_ATUALIZACAO__) · Gerado em: __GERADO_EM__
    </div>

    <div class="tabs" role="tablist">
      <button class="tab-btn active" data-tab="all" type="button">Todos os contratos</button>
      <button class="tab-btn" data-tab="month" type="button">Último mês (30d)</button>
      <button class="tab-btn" data-tab="week" type="button">Última semana (7d)</button>
    </div>
    <div class="delta-bar" id="deltaBar"></div>

    <div class="kpis" id="kpis"></div>

    <div class="grid-2">
      <div class="card">
        <h3 style="margin-top:0">Contratos por Entidade (Filtro Atual)</h3>
        <canvas id="chartContratos"></canvas>
      </div>
      <div class="card">
        <h3 style="margin-top:0">Valor Contratual Total (€) por Entidade (Filtro Atual)</h3>
        <canvas id="chartValor"></canvas>
      </div>
    </div>

    <div class="card" style="margin-bottom: 20px;">
      <h3 style="margin-top:0">Visão Mensal — Contratos por Mês (Filtro Atual)</h3>
      <canvas id="chartMensal"></canvas>
    </div>

    <div class="card">
      <h3 style="margin-top:0">Detalhe de Contratos</h3>
      <div class="filters">
        <div class="filter-group">
          <label for="filtroOp">Entidade / Operadora</label>
          <select id="filtroOp">
            <option value="">Todas</option>
            <option value="NOS">NOS</option>
            <option value="MEO">MEO</option>
            <option value="VODAFONE">VODAFONE</option>
            <option value="CLARANET">CLARANET</option>
          </select>
        </div>

        <div class="filter-group">
          <label for="filtroClasse">Classe Portefólio</label>
          <select id="filtroClasse">
            <option value="">Todas</option>
          </select>
        </div>

        <div class="filter-group">
          <label for="filtroAdmin">Administração Pública</label>
          <select id="filtroAdmin">
            <option value="">Todas</option>
            <option value="Administração Pública Local">Administração Pública Local</option>
            <option value="Administração Pública Central">Administração Pública Central</option>
            <option value="Administração Regional">Administração Regional</option>
            <option value="Outra / Não classificada">Outra / Não classificada</option>
          </select>
        </div>

        <div class="filter-group">
          <label for="filtroNos">Situação NOS</label>
          <select id="filtroNos">
            <option value="">Todas</option>
          </select>
        </div>

        <div class="filter-group">
          <label for="filtroClaranet">Situação Claranet</label>
          <select id="filtroClaranet">
            <option value="">Todas</option>
          </select>
        </div>

        <div class="filter-group">
          <label for="filtroTipoContrato">Tipo de Contrato</label>
          <select id="filtroTipoContrato">
            <option value="">Todos</option>
          </select>
        </div>

        <div class="filter-group">
          <label for="filtroProc">Tipo de Procedimento</label>
          <select id="filtroProc">
            <option value="">Todos</option>
          </select>
        </div>

        <div class="filter-group">
          <label for="pubDe">Data Publicação (De)</label>
          <input id="pubDe" type="date" />
        </div>

        <div class="filter-group">
          <label for="pubAte">Data Publicação (Até)</label>
          <input id="pubAte" type="date" />
        </div>

        <div class="filter-group">
          <label for="celDe">Data Celebração (De)</label>
          <input id="celDe" type="date" />
        </div>

        <div class="filter-group">
          <label for="celAte">Data Celebração (Até)</label>
          <input id="celAte" type="date" />
        </div>

        <div class="filter-group">
          <label for="pesquisa">Pesquisa livre</label>
          <input id="pesquisa" type="search" placeholder="Entidade, vencedor, concorrentes, objeto..." />
        </div>

        <div class="filter-group">
          <label> </label>
          <button id="btnLimpar" type="button">Limpar filtros</button>
        </div>
      </div>

      <div class="results-bar" id="contagemResultados"></div>

      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>Entidade</th>
              <th>Classe Portefólio</th>
              <th>Administração Pública</th>
              <th>Data Publicação</th>
              <th>Data Celebração</th>
              <th>Tipo de Contrato</th>
              <th>Tipo de Procedimento</th>
              <th>Entidade Adjudicante</th>
              <th>Adjudicatário</th>
              <th>Concorrentes</th>
              <th>Objeto</th>
              <th>Descritivo Contrato</th>
              <th class="num">Preço Base (€)</th>
              <th class="num">Preço Contratual (€)</th>
              <th>Situação NOS</th>
              <th>Situação Claranet</th>
            </tr>
          </thead>
          <tbody id="tabelaCorpo"></tbody>
        </table>
      </div>
    </div>
  </div>

  <script>
    const DADOS = __PAYLOAD_JSON__;
    const OPS = ["NOS", "MEO", "VODAFONE", "CLARANET"];
    const fmtEur = new Intl.NumberFormat("pt-PT", { style: "currency", currency: "EUR", maximumFractionDigits: 2 });
    let chartContratos = null;
    let chartValor = null;
    let chartMensal = null;
    let tabAtiva = "all";

    function explodeOp(item) {
      return (item.operadora || "").split("; ").map(s => s.trim()).filter(Boolean);
    }

    function escapeHtml(str) {
      return String(str || "")
        .split("&").join("&")
        .split("<").join("<")
        .split(">").join(">");
    }

    function formatarPreco(val) {
      if (val === null || val === undefined || Number.isNaN(val)) return "—";
      return fmtEur.format(val);
    }

    function popularSelect(idSelect, campo) {
      const valores = [...new Set(DADOS.map(d => d[campo]).filter(Boolean))].sort((a, b) => a.localeCompare(b, "pt"));
      const sel = document.getElementById(idSelect);
      valores.forEach(v => {
        const opt = document.createElement("option");
        opt.value = v;
        opt.textContent = v;
        sel.appendChild(opt);
      });
    }

    function dataRefItem(r) {
      const iso = r.dataCelebracao || r.dataPublicacao || r.dataExtracao || "";
      if (!/^\d{4}-\d{2}-\d{2}$/.test(iso)) return null;
      return new Date(iso + "T00:00:00Z");
    }

    function obterBaseFiltradaSemTab() {
      const opSel = document.getElementById("filtroOp").value;
      const clsSel = document.getElementById("filtroClasse").value;
      const admSel = document.getElementById("filtroAdmin").value;
      const nosSel = document.getElementById("filtroNos").value;
      const claSel = document.getElementById("filtroClaranet").value;
      const tipoSel = document.getElementById("filtroTipoContrato").value;
      const procSel = document.getElementById("filtroProc").value;
      const pubDe = document.getElementById("pubDe").value;
      const pubAte = document.getElementById("pubAte").value;
      const celDe = document.getElementById("celDe").value;
      const celAte = document.getElementById("celAte").value;
      const q = document.getElementById("pesquisa").value.trim().toLowerCase();

      return DADOS.filter(r => {
        if (opSel && !explodeOp(r).includes(opSel)) return false;
        if (clsSel && r.classePortfolio !== clsSel) return false;
        if (admSel && !String(r.tipoAdmin || "").includes(admSel)) return false;
        if (nosSel && r.nosEstado !== nosSel) return false;
        if (claSel && r.claranetEstado !== claSel) return false;
        if (tipoSel && r.tipoContrato !== tipoSel) return false;
        if (procSel && r.procedimento !== procSel) return false;
        if (pubDe && (!r.dataPublicacao || r.dataPublicacao < pubDe)) return false;
        if (pubAte && (!r.dataPublicacao || r.dataPublicacao > pubAte)) return false;
        if (celDe && (!r.dataCelebracao || r.dataCelebracao < celDe)) return false;
        if (celAte && (!r.dataCelebracao || r.dataCelebracao > celAte)) return false;
        if (q) {
          const alvo = `${r.entidade} ${r.classePortfolio} ${r.tipoAdmin} ${r.vencedor} ${r.concorrentes} ${r.objeto} ${r.descritivo} ${r.procedimento} ${r.tipoContrato} ${r.nosEstado} ${r.claranetEstado}`.toLowerCase();
          if (!alvo.includes(q)) return false;
        }
        return true;
      });
    }

    function aplicarTabJanela(baseLista, tab) {
      if (tab === "all") return { lista: baseLista, corteIso: null, maxIso: null };
      const dias = tab === "week" ? 7 : 30;
      const datas = baseLista.map(dataRefItem).filter(Boolean);
      if (!datas.length) return { lista: [], corteIso: null, maxIso: null };
      const maxMs = Math.max(...datas.map(d => d.getTime()));
      const corteMs = maxMs - dias * 24 * 60 * 60 * 1000;
      const lista = baseLista.filter(r => {
        const dt = dataRefItem(r);
        return dt && dt.getTime() >= corteMs;
      });
      return {
        lista,
        corteIso: new Date(corteMs).toISOString().slice(0, 10),
        maxIso: new Date(maxMs).toISOString().slice(0, 10),
      };
    }

    function renderDeltaBar(baseLista, tabLista, info) {
      const el = document.getElementById("deltaBar");
      if (tabAtiva === "all") {
        el.innerHTML = `<div class="delta-pill"><strong>Base ativa:</strong> ${baseLista.length} procedimentos agregados</div>`;
        return;
      }
      const label = tabAtiva === "week" ? "Última semana (7d)" : "Último mês (30d)";
      const janelaTxt = info.corteIso ? `${info.corteIso} → ${info.maxIso}` : "sem datas válidas";
      const cards = OPS.map(op => {
        const bRows = baseLista.filter(d => explodeOp(d).includes(op));
        const tRows = tabLista.filter(d => explodeOp(d).includes(op));
        const bVal = bRows.reduce((a, r) => a + (r.preco || 0), 0);
        const tVal = tRows.reduce((a, r) => a + (r.preco || 0), 0);
        const pctQtd = bRows.length ? ((tRows.length / bRows.length) * 100).toFixed(1) : "0.0";
        return `<div class="delta-pill"><strong>${op}</strong>: +${tRows.length} (${pctQtd}% da base) · ${fmtEur.format(tVal)} <span style="color:var(--muted)">/ ${fmtEur.format(bVal)}</span></div>`;
      }).join("");
      el.innerHTML = `<div class="delta-pill"><strong>${label}</strong><br><span style="color:var(--muted)">Janela: ${janelaTxt} · ${tabLista.length} / ${baseLista.length}</span></div>${cards}`;
    }

    function obterFiltrados() {
      const baseLista = obterBaseFiltradaSemTab();
      const info = aplicarTabJanela(baseLista, tabAtiva);
      renderDeltaBar(baseLista, info.lista, info);
      return info.lista;
    }

    function renderKpis(lista) {
      const el = document.getElementById("kpis");
      el.innerHTML = OPS.map(op => {
        const rows = lista.filter(d => explodeOp(d).includes(op));
        const totalValor = rows.reduce((acc, r) => acc + (r.preco || 0), 0);
        return `
          <div class="card">
            <div class="kpi-label">${op}</div>
            <div class="kpi-val">${rows.length} contratos</div>
            <div class="kpi-sub">Valor contratual: ${fmtEur.format(totalValor)}</div>
          </div>
        `;
      }).join("");
    }

    function renderCharts(lista) {
      const counts = OPS.map(op => lista.filter(d => explodeOp(d).includes(op)).length);
      const values = OPS.map(op => lista.filter(d => explodeOp(d).includes(op)).reduce((a, b) => a + (b.preco || 0), 0));
      const cores = ["#38bdf8", "#a78bfa", "#f87171", "#34d399"];

      if (chartContratos) chartContratos.destroy();
      if (chartValor) chartValor.destroy();

      chartContratos = new Chart(document.getElementById("chartContratos"), {
        type: "bar",
        data: {
          labels: OPS,
          datasets: [{ label: "Nº de contratos", data: counts, backgroundColor: cores }]
        },
        options: { plugins: { legend: { display: false } } }
      });

      chartValor = new Chart(document.getElementById("chartValor"), {
        type: "bar",
        data: {
          labels: OPS,
          datasets: [{ label: "Valor (€)", data: values, backgroundColor: cores }]
        },
        options: { plugins: { legend: { display: false } } }
      });
    }

    function obterMesChave(item) {
      const refData = item.dataCelebracao || item.dataPublicacao || "";
      const m = refData.match(/^(\d{4}-\d{2})/);
      return m ? m[1] : "";
    }

    function renderChartMensal(lista) {
      const contagemMes = {};
      lista.forEach(item => {
        const mes = obterMesChave(item);
        if (mes) {
          contagemMes[mes] = (contagemMes[mes] || 0) + 1;
        }
      });

      const mesesOrdenados = Object.keys(contagemMes).sort();
      const valores = mesesOrdenados.map(m => contagemMes[m]);

      if (chartMensal) chartMensal.destroy();

      chartMensal = new Chart(document.getElementById("chartMensal"), {
        type: "line",
        data: {
          labels: mesesOrdenados,
          datasets: [{
            label: "Nº de contratos",
            data: valores,
            borderColor: "#38bdf8",
            backgroundColor: "#38bdf833",
            tension: 0.25,
            fill: true
          }]
        },
        options: {
          plugins: { legend: { display: false } },
          scales: {
            y: { beginAtZero: true, ticks: { precision: 0 } }
          }
        }
      });
    }

    function badgeEstado(st) {
      if (st === "Ganhou") return `<span class="badge badge-ok">${escapeHtml(st)}</span>`;
      if (st === "Concorreu e perdeu") return `<span class="badge badge-warn">${escapeHtml(st)}</span>`;
      return `<span class="badge">${escapeHtml(st || "—")}</span>`;
    }

    function atualizarVista() {
      const filtrados = obterFiltrados();
      renderKpis(filtrados);
      renderCharts(filtrados);
      renderChartMensal(filtrados);

      const maxMostrar = 500;
      const mostrado = Math.min(filtrados.length, maxMostrar);
      document.getElementById("contagemResultados").textContent =
        `A mostrar ${mostrado} de ${filtrados.length} registos encontrados (total no dashboard: ${DADOS.length}).`;

      const tbody = document.getElementById("tabelaCorpo");
      tbody.innerHTML = filtrados.slice(0, maxMostrar).map(r => `
        <tr>
          <td><span class="badge">${escapeHtml(r.operadora || "—")}</span></td>
          <td><span class="badge">${escapeHtml(r.classePortfolio)}</span></td>
          <td><span class="badge">${escapeHtml(r.tipoAdmin)}</span></td>
          <td class="nowrap">${escapeHtml(r.dataPublicacao)}</td>
          <td class="nowrap">${escapeHtml(r.dataCelebracao)}</td>
          <td>${escapeHtml(r.tipoContrato)}</td>
          <td>${escapeHtml(r.procedimento)}</td>
          <td class="col-text">${escapeHtml(r.entidade)}</td>
          <td class="col-text">${escapeHtml(r.vencedor)}</td>
          <td class="col-text">${escapeHtml(r.concorrentes)}</td>
          <td class="col-text">${escapeHtml(r.objeto)}</td>
          <td class="col-text">${escapeHtml(r.descritivo)}</td>
          <td class="num">${formatarPreco(r.precoBase)}</td>
          <td class="num">${formatarPreco(r.preco)}</td>
          <td>${badgeEstado(r.nosEstado)}</td>
          <td>${badgeEstado(r.claranetEstado)}</td>
        </tr>
      `).join("");
    }

    document.querySelectorAll(".tab-btn").forEach(btn => {
      btn.addEventListener("click", () => {
        document.querySelectorAll(".tab-btn").forEach(b => b.classList.remove("active"));
        btn.classList.add("active");
        tabAtiva = btn.dataset.tab;
        atualizarVista();
      });
    });

    popularSelect("filtroClasse", "classePortfolio");
    popularSelect("filtroNos", "nosEstado");
    popularSelect("filtroClaranet", "claranetEstado");
    popularSelect("filtroTipoContrato", "tipoContrato");
    popularSelect("filtroProc", "procedimento");
    atualizarVista();

    ["filtroOp", "filtroClasse", "filtroAdmin", "filtroNos", "filtroClaranet", "filtroTipoContrato", "filtroProc", "pubDe", "pubAte", "celDe", "celAte", "pesquisa"].forEach(id => {
      document.getElementById(id).addEventListener("input", atualizarVista);
      document.getElementById(id).addEventListener("change", atualizarVista);
    });

    document.getElementById("btnLimpar").addEventListener("click", () => {
      ["filtroOp", "filtroClasse", "filtroAdmin", "filtroNos", "filtroClaranet", "filtroTipoContrato", "filtroProc", "pubDe", "pubAte", "celDe", "celAte", "pesquisa"].forEach(id => {
        document.getElementById(id).value = "";
      });
      atualizarVista();
    });
  </script>
</body>
</html>
"""

    html = (
        template
        .replace("__TITULO_ORIGEM__", str(titulo_origem))
        .replace("__DATA_ATUALIZACAO__", str(data_atualizacao_fonte))
        .replace("__GERADO_EM__", gerado_em)
        .replace("__PAYLOAD_JSON__", payload_json)
    )

    with open(DASHBOARD_FILE, "w", encoding="utf-8") as f:
        f.write(html)


def main():
    recursos = obter_recursos_2026()
    df = pd.DataFrame()
    ultima_mod, formato, url, titulo = "", "", "", ""

    for mod_cand, fmt_cand, url_cand, tit_cand in recursos:
        print(f"A descarregar: {tit_cand} ({fmt_cand}) | Atualizado: {mod_cand}")
        df_cand = carregar_ficheiro_tabular(url_cand, fmt_cand)
        df_cand.columns = [str(c).strip() for c in df_cand.columns]
        if not df_cand.empty and len(df_cand.columns) > 0:
            df = df_cand
            ultima_mod, formato, url, titulo = mod_cand, fmt_cand, url_cand, tit_cand
            break
        print(f"Aviso: recurso '{tit_cand}' veio vazio ({list(df_cand.columns)}).")

    if df.empty or len(df.columns) == 0:
        print("Aviso: nenhum recurso de 2026 devolveu registos nesta execução. A terminar sem erro.")
        return

    col_adjudicatario = encontrar_coluna(list(df.columns), ["adjudicatarios"], ["adjudicat"])
    if not col_adjudicatario:
        raise RuntimeError(f"Coluna de adjudicatário não encontrada. Colunas: {list(df.columns)}")

    col_adjudicante = encontrar_coluna(list(df.columns), ["adjudicante"], ["adjudicante"])
    col_concorrentes = encontrar_coluna(list(df.columns), ["concorrentes"], ["concorrent"])
    col_cpv = encontrar_coluna(list(df.columns), ["CPV", "cpv"], ["cpv"])
    col_obj = encontrar_coluna(list(df.columns), ["objectoContrato", "objetoContrato"], ["objecto", "objeto"])
    col_desc = encontrar_coluna(list(df.columns), ["descContrato", "descricaoContrato"], ["desccontrato", "descricao"])

    nifs_col = []
    ops_col = []
    classe_col = []
    admin_col = []
    nos_part_col = []
    nos_est_col = []
    cla_part_col = []
    cla_est_col = []

    for _, row in df.iterrows():
        val_adj = "" if pd.isna(row[col_adjudicatario]) else str(row[col_adjudicatario])
        val_adjudicante = "" if (not col_adjudicante or pd.isna(row[col_adjudicante])) else str(row[col_adjudicante])
        val_conc = "" if (not col_concorrentes or pd.isna(row[col_concorrentes])) else str(row[col_concorrentes])
        val_cpv = "" if (not col_cpv or pd.isna(row[col_cpv])) else str(row[col_cpv])
        val_obj = "" if (not col_obj or pd.isna(row[col_obj])) else str(row[col_obj])
        val_desc = "" if (not col_desc or pd.isna(row[col_desc])) else str(row[col_desc])

        nifs, ops = identificar_operadoras(val_adj)
        cpv_id, cpv_desc, cpv_div = extrair_cpv_info(val_cpv)
        classe = classificar_telco_it(cpv_id, cpv_div, cpv_desc, val_obj, val_desc)
        tipo_admin = classificar_administracao(val_adjudicante)

        nos_part, nos_est = avaliar_entidade(val_adj, val_conc, NIF_NOS, ["NOS"])
        cla_part, cla_est = avaliar_entidade(val_adj, val_conc, NIF_CLARANET, ["Claranet"])

        nifs_col.append("; ".join(nifs))
        ops_col.append("; ".join(ops))
        classe_col.append(classe)
        admin_col.append(tipo_admin)
        nos_part_col.append(nos_part)
        nos_est_col.append(nos_est)
        cla_part_col.append(cla_part)
        cla_est_col.append(cla_est)

    df_enriquecido = df.copy()
    df_enriquecido.insert(0, "operadora", ops_col)
    df_enriquecido.insert(1, "classe_portefolio", classe_col)
    df_enriquecido.insert(2, "tipo_administracao", admin_col)
    df_enriquecido.insert(3, "nos_participou", nos_part_col)
    df_enriquecido.insert(4, "nos_estado", nos_est_col)
    df_enriquecido.insert(5, "claranet_participou", cla_part_col)
    df_enriquecido.insert(6, "claranet_estado", cla_est_col)
    df_enriquecido.insert(7, "nif_detetado", nifs_col)
    df_enriquecido.insert(8, "data_extracao_utc", datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S"))

    df_vista = df_enriquecido[
        (df_enriquecido["operadora"] != "")
        | (df_enriquecido["nos_participou"] == "Sim")
        | (df_enriquecido["claranet_participou"] == "Sim")
    ].copy()

    col_id = encontrar_coluna(list(df.columns), ["idcontrato", "id", "id_contrato", "ncontrato"])

    vistos = carregar_vistos()
    novos_registos = []

    for idx, row in df_vista.iterrows():
        op_prefixo = (row["operadora"] or row["nos_estado"] or row["claranet_estado"]).replace(" ", "")
        base_id = str(row[col_id]).strip() if col_id and pd.notna(row[col_id]) else f"row-{idx}"
        chave_unica = f"{op_prefixo}:{base_id}"
        if chave_unica not in vistos:
            vistos.add(chave_unica)
            novos_registos.append(row.to_dict())

    guardar_vistos(vistos)

    df_nos_perdeu = df_vista[df_vista["nos_estado"] == "Concorreu e perdeu"].copy()

    with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl") as writer:
        df_vista.to_excel(writer, sheet_name="Todos_Telecom", index=False)
        for op in OPERADORAS_ORDEM:
            df_op = df_vista[df_vista["operadora"].str.contains(rf"\b{op}\b", regex=True)]
            df_op.to_excel(writer, sheet_name=op, index=False)
        df_nos_perdeu.to_excel(writer, sheet_name="NOS_Concorreu_Perdeu", index=False)

    gerar_dashboard_html(df_vista, titulo, ultima_mod)

    print(f"Total de registos linha a linha na vista principal: {len(df_vista)}")
    print(f"NOS 'Concorreu e perdeu': {len(df_nos_perdeu)}")
    print(f"Novos registos detetados desde a última execução: {len(novos_registos)}")


if __name__ == "__main__":
    main()
