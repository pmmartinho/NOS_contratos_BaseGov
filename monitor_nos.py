import io
import json
import os
import zipfile
import pandas as pd
import requests

DATASET_URL = (
    "https://dados.gov.pt/api/1/datasets/"
    "contratos-publicos-portal-base-impic-contratos-de-2012-a-2026/"
)

# NIF principal da NOS Comunicações, S.A. (502604751).
# Podes acrescentar aqui outros NIFs de empresas do grupo que pretendas monitorizar.
NIFS_NOS = {
    "502604751",
}

SEEN_FILE = "contratos_vistos.json"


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


def main():
    ultima_mod, formato, url, titulo = obter_url_ficheiro_2026()
    print(f"A descarregar: {titulo} ({formato}) | Atualizado: {ultima_mod}")

    df = carregar_ficheiro_tabular(url, formato)
    df.columns = [str(c).strip() for c in df.columns]

    # Localiza colunas relevantes de forma tolerante ao esquema do ficheiro
    col_adjudicatario = next(
        (c for c in df.columns if "adjudicat" in c.lower()), None
    )
    if not col_adjudicatario:
        raise RuntimeError(f"Coluna de adjudicatário não encontrada. Colunas: {list(df.columns)}")

    mascara_nos = df[col_adjudicatario].fillna("").apply(
        lambda val: any(nif in val for nif in NIFS_NOS)
    )
    df_nos = df[mascara_nos].copy()

    col_id = next(
        (c for c in df.columns if c.lower() in {"id", "idcontrato", "id_contrato", "ncontrato"}),
        None,
    )

    vistos = carregar_vistos()
    novos_registos = []

    for idx, row in df_nos.iterrows():
        reg_id = str(row[col_id]).strip() if col_id and pd.notna(row[col_id]) else f"row-{idx}"
        if reg_id not in vistos:
            vistos.add(reg_id)
            novos_registos.append(row.to_dict())

    guardar_vistos(vistos)

    print(f"Total de registos NOS no ficheiro: {len(df_nos)}")
    print(f"Novos contratos detetados desde a última execução: {len(novos_registos)}")

    for item in novos_registos[:20]:
        resumo = {k: v for k, v in item.items() if pd.notna(v) and str(v).strip() != ""}
        print("---")
        for k, v in list(resumo.items())[:10]:
            print(f"  {k}: {v}")


if __name__ == "__main__":
    main()
