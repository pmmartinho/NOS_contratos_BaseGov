import io
import json
import os
import zipfile
from datetime import datetime, timezone
import pandas as pd
import requests

DATASET_URL = (
    "https://dados.gov.pt/api/1/datasets/"
    "contratos-publicos-portal-base-impic-contratos-de-2012-a-2026/"
)

# Mapa NIF -> Operadora (podes adicionar mais NIFs de subsidiárias ao mesmo dicionário)
NIF_TO_OPERADORA = {
    "502604751": "NOS",
    "504615947": "MEO",
    "502544180": "VODAFONE",
}

SEEN_FILE = "contratos_vistos.json"
EXCEL_FILE = "contratos_telecom_2026.xlsx"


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


def main():
    ultima_mod, formato, url, titulo = obter_url_ficheiro_2026()
    print(f"A descarregar: {titulo} ({formato}) | Atualizado: {ultima_mod}")

    df = carregar_ficheiro_tabular(url, formato)
    df.columns = [str(c).strip() for c in df.columns]

    col_adjudicatario = next(
        (c for c in df.columns if "adjudicat" in c.lower()), None
    )
    if not col_adjudicatario:
        raise RuntimeError(f"Coluna de adjudicatário não encontrada. Colunas: {list(df.columns)}")

    nifs_col = []
    ops_col = []
    for val in df[col_adjudicatario].fillna(""):
        nifs, ops = identificar_operadoras(str(val))
        nifs_col.append("; ".join(nifs))
        ops_col.append("; ".join(ops))

    df_filtrado = df.copy()
    df_filtrado.insert(0, "operadora", ops_col)
    df_filtrado.insert(1, "nif_detetado", nifs_col)
    df_filtrado.insert(2, "data_extracao_utc", datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S"))
    df_filtrado = df_filtrado[df_filtrado["operadora"] != ""].copy()

    col_id = next(
        (c for c in df.columns if c.lower() in {"id", "idcontrato", "id_contrato", "ncontrato"}),
        None,
    )

    vistos = carregar_vistos()
    novos_registos = []

    for idx, row in df_filtrado.iterrows():
        op_prefixo = row["operadora"].replace(" ", "")
        base_id = str(row[col_id]).strip() if col_id and pd.notna(row[col_id]) else f"row-{idx}"
        chave_unica = f"{op_prefixo}:{base_id}"
        if chave_unica not in vistos:
            vistos.add(chave_unica)
            novos_registos.append(row.to_dict())

    guardar_vistos(vistos)

    col_proc = next(
        (c for c in df_filtrado.columns if "procedimento" in c.lower()), None
    )

    # Tabela resumo por operadora e tipo de procedimento
    if col_proc:
        resumo_df = (
            df_filtrado.assign(
                operadora_item=df_filtrado["operadora"].str.split("; ")
            )
            .explode("operadora_item")
            .groupby(["operadora_item", col_proc], dropna=False)
            .size()
            .reset_index(name="total_contratos")
            .sort_values(["operadora_item", "total_contratos"], ascending=[True, False])
        )
    else:
        resumo_df = (
            df_filtrado.assign(
                operadora_item=df_filtrado["operadora"].str.split("; ")
            )
            .explode("operadora_item")
            .groupby("operadora_item", dropna=False)
            .size()
            .reset_index(name="total_contratos")
        )

    with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl") as writer:
        resumo_df.to_excel(writer, sheet_name="Resumo", index=False)
        df_filtrado.to_excel(writer, sheet_name="Todos_Telecom", index=False)

        for op in ["NOS", "MEO", "VODAFONE"]:
            df_op = df_filtrado[df_filtrado["operadora"].str.contains(rf"\b{op}\b", regex=True)]
            df_op.to_excel(writer, sheet_name=op, index=False)

    print(f"Total de colunas no Excel (incluindo colunas de apoio): {len(df_filtrado.columns)}")
    print(f"Total de registos telecom exportados para {EXCEL_FILE}: {len(df_filtrado)}")
    print(f"Novos registos detetados desde a última execução: {len(novos_registos)}")
    print(resumo_df.to_string(index=False))


if __name__ == "__main__":
    main()
