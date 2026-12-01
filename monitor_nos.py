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

NIF_TO_OPERADORA = {
    "502604751": "NOS",
    "504615947": "MEO",
    "502544180": "VODAFONE",
}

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
        return 0.0
    s = str(valor).strip().replace("€", "").replace(" ", "")
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def gerar_dashboard_html(df_filtrado, titulo_origem, data_atualizacao_fonte):
    os.makedirs(os.path.dirname(DASHBOARD_FILE), exist_ok=True)

    col_id = next((c for c in df_filtrado.columns if c.lower() in {"id", "idcontrato", "id_contrato"}), None)
    col_proc = next((c for c in df_filtrado.columns if "procedimento" in c.lower()), None)
    col_obj = next((c for c in df_filtrado.columns if "objecto" in c.lower() or "objeto" in c.lower()), None)
    col_adj = next((c for c in df_filtrado.columns if c.lower() == "adjudicante"), None)
    col_preco = next((c for c in df_filtrado.columns if "preco" in c.lower() or "preço" in c.lower() or "valor" in c.lower()), None)
    col_data = next((c for c in df_filtrado.columns if "celebracao" in c.lower() or "publicacao" in c.lower() or "data" in c.lower()), None)

    registos = []
    for _, row in df_filtrado.iterrows():
        adjudicante_raw = str(row[col_adj]) if col_adj and pd.notna(row[col_adj]) else ""
        entidade_limpa = extrair_campo_pipe(adjudicante_raw, "descEntContrato") or adjudicante_raw
        preco_num = parse_preco(row[col_preco]) if col_preco else 0.0

        registos.append({
            "operadora": str(row.get("operadora", "") or ""),
            "id": str(row[col_id]).strip() if col_id and pd.notna(row[col_id]) else "",
            "procedimento": str(row[col_proc]).strip() if col_proc and pd.notna(row[col_proc]) else "",
            "entidade": entidade_limpa,
            "objeto": str(row[col_obj]).strip() if col_obj and pd.notna(row[col_obj]) else "",
            "preco": preco_num,
            "data": str(row[col_data])[:10] if col_data and pd.notna(row[col_data]) else "",
        })

    payload_json = json.dumps(registos, ensure_ascii=False).replace("</", "<\\/")
    gerado_em = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC")

    html = f"""<!DOCTYPE html>
<html lang="pt">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Contratos Públicos Telecom 2026 — NOS, MEO, Vodafone</title>
  <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
  <style>
    :root {{
      --bg: #0f172a;
      --card: #1e293b;
      --border: #334155;
      --text: #f8fafc;
      --muted: #94a3b8;
      --accent: #38bdf8;
    }}
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0;
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
      background: var(--bg);
      color: var(--text);
      padding: 20px;
    }}
    .container {{ max-width: 1280px; margin: 0 auto; }}
    h1 {{ margin: 0 0 6px; font-size: 1.5rem; }}
    .meta {{ color: var(--muted); font-size: 0.85rem; margin-bottom: 20px; }}
    .kpis {{
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
      gap: 14px;
      margin-bottom: 20px;
    }}
    .card {{
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 12px;
      padding: 16px;
    }}
    .kpi-label {{ color: var(--muted); font-size: 0.8rem; text-transform: uppercase; }}
    .kpi-val {{ font-size: 1.5rem; font-weight: 700; margin-top: 6px; }}
    .kpi-sub {{ color: var(--muted); font-size: 0.8rem; margin-top: 4px; }}
    .grid-2 {{
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(340px, 1fr));
      gap: 16px;
      margin-bottom: 20px;
    }}
    .filters {{
      display: flex;
      flex-wrap: wrap;
      gap: 10px;
      margin-bottom: 14px;
    }}
    select, input {{
      background: var(--bg);
      color: var(--text);
      border: 1px solid var(--border);
      border-radius: 8px;
      padding: 9px 12px;
      font-size: 0.9rem;
    }}
    input {{ flex: 1; min-width: 220px; }}
    .table-wrap {{ overflow-x: auto; }}
    table {{ width: 100%; border-collapse: collapse; font-size: 0.85rem; }}
    th, td {{
      text-align: left;
      padding: 10px;
      border-bottom: 1px solid var(--border);
      vertical-align: top;
    }}
    th {{ color: var(--muted); font-weight: 600; position: sticky; top: 0; background: var(--card); }}
    .badge {{
      display: inline-block;
      padding: 2px 8px;
      border-radius: 999px;
      font-size: 0.75rem;
      font-weight: 600;
      background: #0ea5e933;
      color: #7dd3fc;
    }}
    .num {{ text-align: right; white-space: nowrap; }}
  </style>
</head>
<body>
  <div class="container">
    <h1>Contratos Públicos Telecom (2026) — NOS, MEO &amp; Vodafone</h1>
    <div class="meta">
      Fonte: {titulo_origem} (atualizado: {data_atualizacao_fonte}) · Gerado em: {gerado_em}
    </div>

    <div class="kpis" id="kpis"></div>

    <div class="grid-2">
      <div class="card">
        <h3 style="margin-top:0">Contratos por Operadora</h3>
        <canvas id="chartContratos"></canvas>
      </div>
      <div class="card">
        <h3 style="margin-top:0">Valor Contratual Total (€) por Operadora</h3>
        <canvas id="chartValor"></canvas>
      </div>
    </div>

    <div class="card">
      <h3 style="margin-top:0">Detalhe de Contratos</h3>
      <div class="filters">
        <select id="filtroOp">
          <option value="">Todas as operadoras</option>
          <option value="NOS">NOS</option>
          <option value="MEO">MEO</option>
          <option value="VODAFONE">VODAFONE</option>
        </select>
        <select id="filtroProc">
          <option value="">Todos os procedimentos</option>
        </select>
        <input id="pesquisa" type="search" placeholder="Pesquisar entidade ou objeto..." />
      </div>
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>Operadora</th>
              <th>Data</th>
              <th>Procedimento</th>
              <th>Entidade Adjudicante</th>
              <th>Objeto</th>
              <th class="num">Preço (€)</th>
            </tr>
          </thead>
          <tbody id="tabelaCorpo"></tbody>
        </table>
      </div>
    </div>
  </div>

  <script>
    const DADOS = {payload_json};
    const OPS = ["NOS", "MEO", "VODAFONE"];
    const fmtEur = new Intl.NumberFormat("pt-PT", {{ style: "currency", currency: "EUR", maximumFractionDigits: 0 }});

    function explodeOp(item) {{
      return item.operadora.split("; ").map(s => s.trim()).filter(Boolean);
    }}

    function renderKpis() {{
      const el = document.getElementById("kpis");
      el.innerHTML = OPS.map(op => {{
        const rows = DADOS.filter(d => explodeOp(d).includes(op));
        const totalValor = rows.reduce((acc, r) => acc + (r.preco || 0), 0);
        return `
          <div class="card">
            <div class="kpi-label">${{op}}</div>
            <div class="kpi-val">${{rows.length}} contratos</div>
            <div class="kpi-sub">Total: ${{fmtEur.format(totalValor)}}</div>
          </div>
        `;
      }}).join("");
    }}

    function renderCharts() {{
      const counts = OPS.map(op => DADOS.filter(d => explodeOp(d).includes(op)).length);
      const values = OPS.map(op => DADOS.filter(d => explodeOp(d).includes(op)).reduce((a, b) => a + (b.preco || 0), 0));

      new Chart(document.getElementById("chartContratos"), {{
        type: "bar",
        data: {{
          labels: OPS,
          datasets: [{{ label: "Nº de contratos", data: counts, backgroundColor: ["#38bdf8", "#a78bfa", "#f87171"] }}]
        }},
        options: {{ plugins: {{ legend: {{ display: false }} }} }}
      }});

      new Chart(document.getElementById("chartValor"), {{
        type: "bar",
        data: {{
          labels: OPS,
          datasets: [{{ label: "Valor (€)", data: values, backgroundColor: ["#0284c7", "#7c3aed", "#dc2626"] }}]
        }},
        options: {{ plugins: {{ legend: {{ display: false }} }} }}
      }});
    }}

    function popularProcedimentos() {{
      const procs = [...new Set(DADOS.map(d => d.procedimento).filter(Boolean))].sort();
      const sel = document.getElementById("filtroProc");
      procs.forEach(p => {{
        const opt = document.createElement("option");
        opt.value = p;
        opt.textContent = p;
        sel.appendChild(opt);
      }});
    }}

    function renderTabela() {{
      const opSel = document.getElementById("filtroOp").value;
      const procSel = document.getElementById("filtroProc").value;
      const q = document.getElementById("pesquisa").value.trim().toLowerCase();

      const filtrados = DADOS.filter(r => {{
        if (opSel && !explodeOp(r).includes(opSel)) return false;
        if (procSel && r.procedimento !== procSel) return false;
        if (q) {{
          const alvo = `${{r.entidade}} ${{r.objeto}} ${{r.procedimento}}`.toLowerCase();
          if (!alvo.includes(q)) return false;
        }}
        return true;
      }});

      const tbody = document.getElementById("tabelaCorpo");
      tbody.innerHTML = filtrados.slice(0, 300).map(r => `
        <tr>
          <td><span class="badge">${{r.operadora}}</span></td>
          <td style="white-space:nowrap">${{r.data}}</td>
          <td>${{r.procedimento}}</td>
          <td>${{r.entidade}}</td>
          <td>${{r.objeto}}</td>
          <td class="num">${{fmtEur.format(r.preco || 0)}}</td>
        </tr>
      `).join("");
    }}

    renderKpis();
    renderCharts();
    popularProcedimentos();
    renderTabela();

    ["filtroOp", "filtroProc", "pesquisa"].forEach(id => {{
      document.getElementById(id).addEventListener("input", renderTabela);
      document.getElementById(id).addEventListener("change", renderTabela);
    }});
  </script>
</body>
</html>
"""
    with open(DASHBOARD_FILE, "w", encoding="utf-8") as f:
        f.write(html)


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

    with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl") as writer:
        df_filtrado.to_excel(writer, sheet_name="Todos_Telecom", index=False)
        for op in ["NOS", "MEO", "VODAFONE"]:
            df_op = df_filtrado[df_filtrado["operadora"].str.contains(rf"\b{op}\b", regex=True)]
            df_op.to_excel(writer, sheet_name=op, index=False)

    gerar_dashboard_html(df_filtrado, titulo, ultima_mod)

    print(f"Total de registos telecom exportados: {len(df_filtrado)}")
    print(f"Novos registos detetados desde a última execução: {len(novos_registos)}")
    print(f"Dashboard gerado em: {DASHBOARD_FILE}")


if __name__ == "__main__":
    main()
