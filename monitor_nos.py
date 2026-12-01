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


def obter_url_ficheiro_2026():
    resp = requests.get(DATASET_URL, timeout=60)
    resp.raise_for_status()
    data = resp.json()

    candidatos = []
    for r in data.get("resources", []):
        titulo = (r.get("title") or "").lower()
        formato = (r.get("format") or "").lower()
        url = r.get("url") or ""
        if "2026" in titulo and formato in {"zip", "xlsx", "csv"} and url:
            candidatos.append((r.get("last_modified", ""), formato, url, r.get("title")))

    if not candidatos:
        raise RuntimeError("Não foi encontrado um ficheiro de 2026 no dataset.")

    candidatos.sort(reverse=True)
    return candidatos[0]


def carregar_ficheiro_tabular(url, formato):
    resp = requests.get(url, timeout=180)
    resp.raise_for_status()
    conteudo = io.BytesIO(resp.content)

    if formato == "zip":
        with zipfile.ZipFile(conteudo) as zf:
            nomes = zf.namelist()
            alvo = next((n for n in nomes if n.lower().endswith((".xlsx", ".csv"))), nomes[0])
            dados_internos = io.BytesIO(zf.read(alvo))
            if alvo.lower().endswith(".csv"):
                return pd.read_csv(dados_internos, sep=None, engine="python", dtype=str)
            return pd.read_excel(dados_internos, dtype=str)

    if formato == "csv":
        return pd.read_csv(conteudo, sep=None, engine="python", dtype=str)

    return pd.read_excel(conteudo, dtype=str)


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


def gerar_dashboard_html(df_vista, titulo_origem, data_atualizacao_fonte):
    os.makedirs(os.path.dirname(DASHBOARD_FILE), exist_ok=True)
    cols = list(df_vista.columns)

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
    for _, row in df_vista.iterrows():
        adjudicante_raw = val_str(row, col_adj)
        entidade_limpa = extrair_campo_pipe(adjudicante_raw, "descEntContrato") or adjudicante_raw

        adjs_raw = val_str(row, col_adjs)
        vencedor_limpo = extrair_campo_pipe(adjs_raw, "descEntContrato") or adjs_raw

        data_pub = val_str(row, col_data_pub, 10)
        data_cel = val_str(row, col_data_cel, 10)
        data_ref = data_cel or data_pub
        mes_ref = data_ref[:7] if len(data_ref) >= 7 else ""

        registos.append({
            "operadora": str(row.get("operadora", "") or ""),
            "nosEstado": str(row.get("nos_estado", "") or ""),
            "claranetEstado": str(row.get("claranet_estado", "") or ""),
            "id": val_str(row, col_id),
            "tipoContrato": val_str(row, col_tipo_contrato),
            "procedimento": val_str(row, col_proc),
            "entidade": entidade_limpa,
            "vencedor": vencedor_limpo,
            "concorrentes": val_str(row, col_conc),
            "objeto": val_str(row, col_obj),
            "descritivo": val_str(row, col_desc),
            "precoBase": parse_preco(row[col_preco_base]) if col_preco_base else None,
            "preco": parse_preco(row[col_preco_contratual]) if col_preco_contratual else None,
            "dataPublicacao": data_pub,
            "dataCelebracao": data_cel,
            "mes": mes_ref,
        })

    payload_json = json.dumps(registos, ensure_ascii=False).replace("</", "<\\/")
    gerado_em = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC")

    html = f"""<!DOCTYPE html>
<html lang="pt">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Contratos Públicos Telecom &amp; IT 2026 — NOS, MEO, Vodafone &amp; Claranet</title>
  <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
  <style>
    :root {{
      --bg: #0f172a;
      --card: #1e293b;
      --border: #334155;
      --
