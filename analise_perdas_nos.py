import os
import re
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

INPUT_EXCEL = "contratos_telecom_2026.xlsx"
OUTPUT_EXCEL = "nos_concursos_perdidos_analise.xlsx"
NIF_NOS = "502604751"


def extrair_campo_pipe(texto, chave):
    if not texto or pd.isna(texto):
        return ""
    match = re.search(rf"(?:^|\|){re.escape(chave)}=([^|]+)", str(texto))
    return match.group(1).strip() if match else ""


def extrair_todos_cpvs(texto_cpv):
    if not texto_cpv or pd.isna(texto_cpv):
        return []
    linhas = [l.strip() for l in str(texto_cpv).splitlines() if l.strip()]
    resultados = []
    for linha in linhas:
        cpv_id = extrair_campo_pipe(linha, "cpvID")
        cpv_desc = extrair_campo_pipe(linha, "cpvdescricao")
        cpv_val = parse_preco(extrair_campo_pipe(linha, "cpvValor"))
        cpv_obj = extrair_campo_pipe(linha, "CPVObjeto")
        resultados.append({
            "cpv_id": cpv_id,
            "cpv_descricao": cpv_desc,
            "cpv_valor": cpv_val,
            "cpv_tipo": cpv_obj,
        })
    return resultados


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


def contar_concorrentes(texto_conc):
    if not texto_conc or pd.isna(texto_conc):
        return 0
    linhas = [l.strip() for l in str(texto_conc).splitlines() if l.strip()]
    return len(linhas)


def gerar_excel_investigacao(df_source, output_path):
    df = df_source.copy()
    df["preco_contratual_num"] = df["precoContratual"].apply(parse_preco).fillna(0.0)
    df["preco_base_num"] = df["precoBaseProcedimento"].apply(parse_preco).fillna(0.0)

    # Filtrar casos onde a NOS concorreu mas nao ganhou
    if "nos_estado" in df.columns:
        mask_nos_perdeu = df["nos_estado"] == "Concorreu e perdeu"
    else:
        mask_nos_perdeu = (
            df["concorrentes"].astype(str).str.contains(rf"{NIF_NOS}|\bNOS\b", case=False, na=False)
        ) & (~df["operadora"].astype(str).str.contains(r"\bNOS\b", case=False, na=False))

    df_perdeu = df[mask_nos_perdeu].copy()

    # Focar em Concursos Publicos
    df_cp = df_perdeu[
        df_perdeu["tipoprocedimento"].astype(str).str.contains("Concurso público", case=False, na=False)
    ].copy()

    # 1. Resumo por Procedimento (agregado por idprocedimento)
    resumo_rows = []
    for proc_id, grp in df_cp.groupby("idprocedimento", sort=False):
        first = grp.iloc[0]
        vencedor_raw = str(first.get("adjudicatarios", "") or "")
        vencedor_nome = extrair_campo_pipe(vencedor_raw, "descEntContrato") or vencedor_raw

        ents = {}
        for _, r in grp.iterrows():
            adj_raw = str(r.get("adjudicante", "") or "")
            ent_nome = extrair_campo_pipe(adj_raw, "descEntContrato") or adj_raw
            if ent_nome:
                ents[ent_nome] = ents.get(ent_nome, 0.0) + float(r["preco_contratual_num"])
        ents_ord = sorted(ents.items(), key=lambda x: x[1], reverse=True)
        if len(ents_ord) > 2:
            ent_resumo = (
                f"{ents_ord[0][0]}; {ents_ord[1][0]} (+ {len(ents_ord) - 2} entidades adicionais)"
            )
        else:
            ent_resumo = "; ".join(e[0] for e in ents_ord)

        preco_base = grp["preco_base_num"].max()
        preco_adj_total = grp["preco_contratual_num"].sum()
        desconto_eur = (preco_base - preco_adj_total) if preco_base > 0 else None
        desconto_pct = ((preco_base - preco_adj_total) / preco_base) if preco_base > 0 else None

        n_conc = max(contar_concorrentes(v) for v in grp["concorrentes"])
        link_pecas = str(first.get("linkPecasProc", "") or "").strip()
        id_contrato_ref = str(first.get("idcontrato", "") or "").strip()
        link_base = (
            f"https://www.base.gov.pt/Base4/pt/detalhe/?type=contratos&id={id_contrato_ref}"
            if id_contrato_ref
            else ""
        )

        resumo_rows.append({
            "ID Procedimento": str(proc_id),
            "Classe Portefólio": first.get("classe_portefolio", ""),
            "Vencedor (Operadora)": first.get("operadora", ""),
            "Adjudicatário Vencedor": vencedor_nome,
            "Entidade(s) Adjudicante(s)": ent_resumo,
            "Objeto do Concurso": str(first.get("objectoContrato", "") or ""),
            "Nº Contratos / Parcelas": len(grp),
            "Nº Concorrentes": n_conc,
            "Data Publicação": str(first.get("dataPublicacao", "") or "")[:10],
            "Data Celebração": str(first.get("dataCelebracaoContrato", "") or "")[:10],
            "Preço Base (€)": preco_base,
            "Preço Adjudicado Total (€)": preco_adj_total,
            "Diferença vs Base (€)": desconto_eur,
            "Desconto vs Base (%)": desconto_pct,
            "Link Portal BASE": link_base,
            "Link Peças / Plataforma": link_pecas,
            "Concorrentes Listados": str(first.get("concorrentes", "") or ""),
            "Categoria Motivo Perda": "",
            "Detalhe Motivo / Notas": "",
        })

    df_resumo = pd.DataFrame(resumo_rows).sort_values("Preço Adjudicado Total (€)", ascending=False)

    # 2. Detalhe por Contrato e Servico (CPV desdobrado)
    detalhe_rows = []
    for _, r in df_cp.iterrows():
        cpvs = extrair_todos_cpvs(r.get("CPV"))
        if not cpvs:
            cpvs = [{"cpv_id": "", "cpv_descricao": "", "cpv_valor": r["preco_contratual_num"], "cpv_tipo": "Único"}]

        adj_raw = str(r.get("adjudicante", "") or "")
        ent_nome = extrair_campo_pipe(adj_raw, "descEntContrato") or adj_raw
        vencedor_raw = str(r.get("adjudicatarios", "") or "")
        vencedor_nome = extrair_campo_pipe(vencedor_raw, "descEntContrato") or vencedor_raw
        id_c = str(r.get("idcontrato", "") or "").strip()
        link_base = f"https://www.base.gov.pt/Base4/pt/detalhe/?type=contratos&id={id_c}" if id_c else ""

        for idx_cpv, c in enumerate(cpvs, start=1):
            val_servico = c["cpv_valor"] if c["cpv_valor"] is not None else r["preco_contratual_num"]
            detalhe_rows.append({
                "ID Procedimento": str(r.get("idprocedimento", "")),
                "ID Contrato": id_c,
                "Componente #": idx_cpv,
                "Vencedor (Operadora)": r.get("operadora", ""),
                "Adjudicatário Vencedor": vencedor_nome,
                "Entidade Adjudicante": ent_nome,
                "Objeto": str(r.get("objectoContrato", "") or ""),
                "Descritivo": str(r.get("descContrato", "") or ""),
                "CPV ID": c["cpv_id"],
                "Descrição Serviço (CPV)": c["cpv_descricao"],
                "Tipo CPV": c["cpv_tipo"],
                "Valor Serviço CPV (€)": val_servico,
                "Preço Contratual Total (€)": r["preco_contratual_num"],
                "Preço Base Procedimento (€)": r["preco_base_num"],
                "Prazo Execução (dias)": r.get("prazoExecucao", ""),
                "Data Celebração": str(r.get("dataCelebracaoContrato", "") or "")[:10],
                "Link Portal BASE": link_base,
                "Link Peças / Plataforma": str(r.get("linkPecasProc", "") or "").strip(),
            })

    df_detalhe = pd.DataFrame(detalhe_rows).sort_values(
        ["Preço Contratual Total (€)", "ID Procedimento", "ID Contrato", "Componente #"],
        ascending=[False, True, True, True],
    )

    # 3. Tabela modelo para registar precos unitarios extraidos dos PDFs/Relatorios Finais
    df_unitarios = pd.DataFrame(columns=[
        "ID Procedimento",
        "Objeto do Concurso",
        "Serviço / Item Contratado",
        "Unidade (SIM, Circuito, Licença, etc.)",
        "Quantidade",
        "Preço Unitário Vencedor (€)",
        "Preço Total Item Vencedor (€)",
        "Preço Unitário NOS (€)",
        "Diferença (%) NOS vs Vencedor",
        "Fonte Documento (Relatório Final / Contrato)",
        "Observações Técnicas / Critérios",
    ])

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df_resumo.to_excel(writer, sheet_name="Resumo_Concursos_Perdidos", index=False)
        df_detalhe.to_excel(writer, sheet_name="Detalhe_Servicos_CPV", index=False)
        df_unitarios.to_excel(writer, sheet_name="Precos_Unitarios_Manual", index=False)
        df_perdeu.to_excel(writer, sheet_name="Todas_Perdas_NOS_Raw", index=False)

    estilizar_workbook(output_path, len(df_resumo))


def estilizar_workbook(path, n_resumo):
    wb = openpyxl.load_workbook(path)
    header_fill = PatternFill("solid", fgColor="1E293B")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")
    header_font = Font(bold=True, color="FFFFFF", size=10)
    body_font = Font(size=10, color="0F172A")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        if ws.max_row >= 1 and ws.max_column >= 1:
            ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"

        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            cell.border = border
        ws.row_dimensions[1].height = 26

        headers = [c.value for c in ws[1]]
        for r_idx in range(2, ws.max_row + 1):
            for c_idx, h in enumerate(headers, start=1):
                cell = ws.cell(row=r_idx, column=c_idx)
                cell.font = body_font
                cell.border = border
                if r_idx % 2 == 1:
                    cell.fill = zebra_fill
                h_str = str(h or "")
                if "(€)" in h_str:
                    cell.number_format = "#,##0.00 €"
                    cell.alignment = Alignment(horizontal="right", vertical="top")
                elif "(%)" in h_str:
                    cell.number_format = "0.0%"
                    cell.alignment = Alignment(horizontal="right", vertical="top")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

        for c_idx, h in enumerate(headers, start=1):
            col_letter = get_column_letter(c_idx)
            h_str = str(h or "")
            if any(k in h_str for k in ["Objeto", "Descritivo", "Concorrentes", "Entidade", "Notas", "Observações"]):
                ws.column_dimensions[col_letter].width = 42
            elif "Link" in h_str:
                ws.column_dimensions[col_letter].width = 28
            else:
                ws.column_dimensions[col_letter].width = max(16, min(28, len(h_str) + 4))

    # Dropdown de categorias na aba Resumo_Concursos_Perdidos
    if "Resumo_Concursos_Perdidos" in wb.sheetnames and n_resumo > 0:
        ws_res = wb["Resumo_Concursos_Perdidos"]
        dv = DataValidation(
            type="list",
            formula1='"Preço mais alto,Critério técnico / qualidade,Exclusão / não conformidade,Lote / outro adjudicatário,Sem detalhe público"',
            allow_blank=True,
        )
        ws_res.add_data_validation(dv)
        dv.add(f"R2:R{n_resumo + 1}")

    wb.save(path)


def main():
    if not os.path.exists(INPUT_EXCEL):
        raise FileNotFoundError(f"Ficheiro não encontrado: {INPUT_EXCEL}")
    df = pd.read_excel(INPUT_EXCEL, sheet_name="Todos_Telecom")
    gerar_excel_investigacao(df, OUTPUT_EXCEL)
    print(f"Ficheiro de investigação gerado com sucesso: {OUTPUT_EXCEL}")


if __name__ == "__main__":
    main()
