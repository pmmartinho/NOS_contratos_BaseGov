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


def gerar_dashboard_html(df_filtrado, titulo_origem, data_atualizacao_fonte):
    os.makedirs(os.path.dirname(DASHBOARD_FILE), exist_ok=True)
    cols = list(df_filtrado.columns)

    col_id = encontrar_coluna(cols, ["idcontrato", "id", "id_contrato"])
    col_tipo_contrato = encontrar_coluna(cols, ["tipoContrato"], ["tipocontrato"])
    col_proc = encontrar_coluna(cols, ["tipoprocedimento"], ["procedimento"])
    col_obj = encontrar_coluna(cols, ["objectoContrato", "objetoContrato"], ["objecto", "objeto"])
    col_desc = encontrar_coluna(cols, ["descContrato", "descricaoContrato"], ["desccontrato", "descricao"])
    col_adj = encontrar_coluna(cols, ["adjudicante"])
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
    for _, row in df_filtrado.iterrows():
        adjudicante_raw = val_str(row, col_adj)
        entidade_limpa = extrair_campo_pipe(adjudicante_raw, "descEntContrato") or adjudicante_raw

        registos.append({
            "operadora": str(row.get("operadora", "") or ""),
            "id": val_str(row, col_id),
            "tipoContrato": val_str(row, col_tipo_contrato),
            "procedimento": val_str(row, col_proc),
            "entidade": entidade_limpa,
            "objeto": val_str(row, col_obj),
            "descritivo": val_str(row, col_desc),
            "precoBase": parse_preco(row[col_preco_base]) if col_preco_base else None,
            "preco": parse_preco(row[col_preco_contratual]) if col_preco_contratual else None,
            "dataPublicacao": val_str(row, col_data_pub, 10),
            "dataCelebracao": val_str(row, col_data_cel, 10),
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
    .container {{ max-width: 1480px; margin: 0 auto; }}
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
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(185px, 1fr));
      gap: 10px;
      margin-bottom: 14px;
      align-items: end;
    }}
    .filter-group {{
      display: flex;
      flex-direction: column;
      gap: 4px;
    }}
    .filter-group label {{
      font-size: 0.72rem;
      color: var(--muted);
      text-transform: uppercase;
      letter-spacing: 0.03em;
    }}
    select, input, button {{
      background: var(--bg);
      color: var(--text);
      border: 1px solid var(--border);
      border-radius: 8px;
      padding: 8px 10px;
      font-size: 0.85rem;
      width: 100%;
    }}
    button {{
      cursor: pointer;
      background: #334155;
      font-weight: 600;
    }}
    button:hover {{ background: #475569; }}
    .results-bar {{
      color: var(--muted);
      font-size: 0.82rem;
      margin-bottom: 10px;
    }}
    .table-wrap {{ overflow-x: auto; max-height: 70vh; }}
    table {{ width: 100%; border-collapse: collapse; font-size: 0.82rem; }}
    th, td {{
      text-align: left;
      padding: 9px 10px;
      border-bottom: 1px solid var(--border);
      vertical-align: top;
    }}
    th {{
      color: var(--muted);
      font-weight: 600;
      position: sticky;
      top: 0;
      background: var(--card);
      white-space: nowrap;
      z-index: 1;
    }}
    .badge {{
      display: inline-block;
      padding: 2px 8px;
      border-radius: 999px;
      font-size: 0.74rem;
      font-weight: 600;
      background: #0ea5e933;
      color: #7dd3fc;
      white-space: nowrap;
    }}
    .num {{ text-align: right; white-space: nowrap; }}
    .nowrap {{ white-space: nowrap; }}
    .col-text {{ min-width: 220px; max-width: 340px; }}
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
        <h3 style="margin-top:0">Contratos por Operadora (Filtro Atual)</h3>
        <canvas id="chartContratos"></canvas>
      </div>
      <div class="card">
        <h3 style="margin-top:0">Valor Contratual Total (€) por Operadora (Filtro Atual)</h3>
        <canvas id="chartValor"></canvas>
      </div>
    </div>

    <div class="card">
      <h3 style="margin-top:0">Detalhe de Contratos</h3>
      <div class="filters">
        <div class="filter-group">
          <label for="filtroOp">Operadora</label>
          <select id="filtroOp">
            <option value="">Todas</option>
            <option value="NOS">NOS</option>
            <option value="MEO">MEO</option>
            <option value="VODAFONE">VODAFONE</option>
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
          <input id="pesquisa" type="search" placeholder="Entidade, objeto ou descritivo..." />
        </div>

        <div class="filter-group">
          <label>&nbsp;</label>
          <button id="btnLimpar" type="button">Limpar filtros</button>
        </div>
      </div>

      <div class="results-bar" id="contagemResultados"></div>

      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>Operadora</th>
              <th>Data Publicação</th>
              <th>Data Celebração</th>
              <th>Tipo de Contrato</th>
              <th>Tipo de Procedimento</th>
              <th>Entidade Adjudicante</th>
              <th>Objeto</th>
              <th>Descritivo Contrato</th>
              <th class="num">Preço Base (€)</th>
              <th class="num">Preço Contratual (€)</th>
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
    const fmtEur = new Intl.NumberFormat("pt-PT", {{ style: "currency", currency: "EUR", maximumFractionDigits: 2 }});
    let chartContratos = null;
    let chartValor = null;

    function explodeOp(item) {{
      return item.operadora.split("; ").map(s => s.trim()).filter(Boolean);
    }}

    function escapeHtml(str) {{
      return String(str || "")
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;");
    }}

    function formatarPreco(val) {{
      if (val === null || val === undefined || Number.isNaN(val)) return "—";
      return fmtEur.format(val);
    }}

    function popularSelect(idSelect, campo) {{
      const valores = [...new Set(DADOS.map(d => d[campo]).filter(Boolean))].sort((a, b) => a.localeCompare(b, "pt"));
      const sel = document.getElementById(idSelect);
      valores.forEach(v => {{
        const opt = document.createElement("option");
        opt.value = v;
        opt.textContent = v;
        sel.appendChild(opt);
      }});
    }}

    function obterFiltrados() {{
      const opSel = document.getElementById("filtroOp").value;
      const tipoSel = document.getElementById("filtroTipoContrato").value;
      const procSel = document.getElementById("filtroProc").value;
      const pubDe = document.getElementById("pubDe").value;
      const pubAte = document.getElementById("pubAte").value;
      const celDe = document.getElementById("celDe").value;
      const celAte = document.getElementById("celAte").value;
      const q = document.getElementById("pesquisa").value.trim().toLowerCase();

      return DADOS.filter(r => {{
        if (opSel && !explodeOp(r).includes(opSel)) return false;
        if (tipoSel && r.tipoContrato !== tipoSel) return false;
        if (procSel && r.procedimento !== procSel) return false;
        if (pubDe && (!r.dataPublicacao || r.dataPublicacao < pubDe)) return false;
        if (pubAte && (!r.dataPublicacao || r.dataPublicacao > pubAte)) return false;
        if (celDe && (!r.dataCelebracao || r.dataCelebracao < celDe)) return false;
        if (celAte && (!r.dataCelebracao || r.dataCelebracao > celAte)) return false;
        if (q) {{
          const alvo = `${{r.entidade}} ${{r.objeto}} ${{r.descritivo}} ${{r.procedimento}} ${{r.tipoContrato}}`.toLowerCase();
          if (!alvo.includes(q)) return false;
        }}
        return true;
      }});
    }}

    function renderKpis(lista) {{
      const el = document.getElementById("kpis");
      el.innerHTML = OPS.map(op => {{
        const rows = lista.filter(d => explodeOp(d).includes(op));
        const totalValor = rows.reduce((acc, r) => acc + (r.preco || 0), 0);
        return `
          <div class="card">
            <div class="kpi-label">${{op}}</div>
            <div class="kpi-val">${{rows.length}} contratos</div>
            <div class="kpi-sub">Valor contratual: ${{fmtEur.format(totalValor)}}</div>
          </div>
        `;
      }}).join("");
    }}

    function renderCharts(lista) {{
      const counts = OPS.map(op => lista.filter(d => explodeOp(d).includes(op)).length);
      const values = OPS.map(op => lista.filter(d => explodeOp(d).includes(op)).reduce((a, b) => a + (b.preco || 0), 0));

      if (chartContratos) chartContratos.destroy();
      if (chartValor) chartValor.destroy();

      chartContratos = new Chart(document.getElementById("chartContratos"), {{
        type: "bar",
        data: {{
          labels: OPS,
          datasets: [{{ label: "Nº de contratos", data: counts, backgroundColor: ["#38bdf8", "#a78bfa", "#f87171"] }}]
        }},
        options: {{ plugins: {{ legend: {{ display: false }} }} }}
      }});

      chartValor = new Chart(document.getElementById("chartValor"), {{
        type: "bar",
        data: {{
          labels: OPS,
          datasets: [{{ label: "Valor (€)", data: values, backgroundColor: ["#0284c7", "#7c3aed", "#dc2626"] }}]
        }},
        options: {{ plugins: {{ legend: {{ display: false }} }} }}
      }});
    }}

    function atualizarVista() {{
      const filtrados = obterFiltrados();
      renderKpis(filtrados);
      renderCharts(filtrados);

      const maxMostrar = 500;
      const mostrado = Math.min(filtrados.length, maxMostrar);
      document.getElementById("contagemResultados").textContent =
        `A mostrar ${{mostrado}} de ${{filtrados.length}} contratos encontrados (total no ficheiro: ${{DADOS.length}}).`;

      const tbody = document.getElementById("tabelaCorpo");
      tbody.innerHTML = filtrados.slice(0, maxMostrar).map(r => `
        <tr>
          <td><span class="badge">${{escapeHtml(r.operadora)}}</span></td>
          <td class="nowrap">${{escapeHtml(r.dataPublicacao)}}</td>
          <td class="nowrap">${{escapeHtml(r.dataCelebracao)}}</td>
          <td>${{escapeHtml(r.tipoContrato)}}</td>
          <td>${{escapeHtml(r.procedimento)}}</td>
          <td class="col-text">${{escapeHtml(r.entidade)}}</td>
          <td class="col-text">${{escapeHtml(r.objeto)}}</td>
          <td class="col-text">${{escapeHtml(r.descritivo)}}</td>
          <td class="num">${{formatarPreco(r.precoBase)}}</td>
          <td class="num">${{formatarPreco(r.preco)}}</td>
        </tr>
      `).join("");
    }}

    popularSelect("filtroTipoContrato", "tipoContrato");
    popularSelect("filtroProc", "procedimento");
    atualizarVista();

    ["filtroOp", "filtroTipoContrato", "filtroProc", "pubDe", "pubAte", "celDe", "celAte", "pesquisa"].forEach(id => {{
      document.getElementById(id).addEventListener("input", atualizarVista);
      document.getElementById(id).addEventListener("change", atualizarVista);
    }});

    document.getElementById("btnLimpar").addEventListener("click", () => {{
      ["filtroOp", "filtroTipoContrato", "filtroProc", "pubDe", "pubAte", "celDe", "celAte", "pesquisa"].forEach(id => {{
        document.getElementById(id).value = "";
      }});
      atualizarVista();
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
