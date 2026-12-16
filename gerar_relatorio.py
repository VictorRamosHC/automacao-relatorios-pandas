"""Pipeline de limpeza, consolidação e geração de relatório Excel automatizado."""

import argparse
import io
from pathlib import Path
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment

COLUNAS_OBRIGATORIAS = {
    "id_chamado",
    "cliente",
    "data_abertura",
    "categoria",
    "status",
    "valor",
}

MANUAL_USO = """
====================================================================
  MANUAL DE FUNCIONAMENTO - AUTOMAÇÃO DE RELATÓRIOS (PANDAS/EXCEL)
====================================================================

1. OBJETIVO
   Transformar planilhas CSV brutas e inconsistentes em um relatório
   executivo em Excel (.xlsx) com 4 abas formatadas e auditoria de limpeza.

2. COLUNAS OBRIGATÓRIAS NO CSV DE ENTRADA
   - id_chamado    : Identificador único do atendimento/registro
   - cliente       : Nome do cliente (aceita nulos e espaços extras)
   - data_abertura : Data em formatos mistos (YYYY-MM-DD, DD/MM/YYYY, DD-MM-YYYY)
   - categoria     : Categoria do atendimento
   - status        : Status atual (ex: Concluído, Em Andamento, Cancelado)
   - valor         : Valor numérico ou monetário (ex: 'R$ 1.250,50')

3. REGRAS DE LIMPEZA APLICADAS
   - Remoção de duplicatas por 'id_chamado' (mantém o primeiro registro).
   - Padronização de nomes de clientes (.strip().title()) e preenchimento
     de nulos com 'Cliente Não Identificado'.
   - Conversão de datas mistas e criação da coluna 'mes_referencia'.
   - Limpeza de valores monetários para formato numérico (float).

4. ABAS GERADAS NO EXCEL DE SAÍDA
   - Resumo_Executivo : KPIs principais e auditoria da limpeza.
   - Por_Categoria    : Quantidade, receita total e ticket médio.
   - Por_Mes_Status   : Evolução mensal agrupada por status.
   - Dados_Tratados   : Base limpa pronta para BI (Power BI / Looker).

5. EXEMPLOS DE USO VIA TERMINAL (CLI)
   - Padrão (usa dados/brutos/atendimentos_brutos.csv):
       python gerar_relatorio.py

   - Especificando entrada e saída:
       python gerar_relatorio.py --entrada minha_base.csv --saida relatorio.xlsx

   - Exibir este manual:
       python gerar_relatorio.py --manual
====================================================================
"""


def limpar_valor(serie: pd.Series) -> pd.Series:
    """Converte valores numéricos e strings monetárias (ex: 'R$ 1.250,50') para float."""

    def _parse(val):
        if pd.isna(val):
            return 0.0
        if isinstance(val, (int, float)):
            return float(val)
        texto = str(val).replace("R$", "").strip().replace(".", "").replace(",", ".")
        try:
            return float(texto)
        except ValueError:
            return 0.0

    return serie.apply(_parse)


def limpar_dataframe(df: pd.DataFrame) -> tuple[pd.DataFrame, dict]:
    """Valida colunas obrigatórias, limpa os dados e retorna o DataFrame tratado e métricas."""
    colunas_faltantes = COLUNAS_OBRIGATORIAS - set(df.columns)
    if colunas_faltantes:
        faltantes = ", ".join(sorted(colunas_faltantes))
        raise ValueError(f"Colunas obrigatórias ausentes no CSV: {faltantes}")

    if df.empty:
        raise ValueError("O arquivo CSV está vazio.")

    df = df.copy()
    total_bruto = len(df)

    # 1. Remover duplicatas pelo ID do chamado
    df = df.drop_duplicates(subset=["id_chamado"], keep="first").copy()
    duplicatas_removidas = total_bruto - len(df)

    # 2. Padronizar nomes de clientes e tratar nulos
    nulos_cliente = int(df["cliente"].isna().sum())
    df["cliente"] = (
        df["cliente"]
        .fillna("Cliente Não Identificado")
        .astype(str)
        .str.strip()
        .str.title()
    )

    # 3. Padronizar datas mistas
    df["data_abertura"] = pd.to_datetime(
        df["data_abertura"], format="mixed", dayfirst=True
    )
    df["mes_referencia"] = df["data_abertura"].dt.to_period("M").astype(str)

    # 4. Converter valores monetários
    df["valor"] = limpar_valor(df["valor"])

    metricas_limpeza = {
        "linhas_brutas": total_bruto,
        "duplicatas_removidas": duplicatas_removidas,
        "clientes_nulos_tratados": nulos_cliente,
        "linhas_finais": len(df),
    }
    return df, metricas_limpeza


def carregar_e_limpar(caminho_entrada: Path) -> tuple[pd.DataFrame, dict]:
    df = pd.read_csv(caminho_entrada)
    return limpar_dataframe(df)


def formatar_planilha(writer: pd.ExcelWriter) -> None:
    """Aplica formatação básica de cabeçalho e largura de colunas no Excel."""
    header_fill = PatternFill(
        start_color="1F4E78", end_color="1F4E78", fill_type="solid"
    )
    header_font = Font(color="FFFFFF", bold=True)

    for sheet_name in writer.sheets:
        ws = writer.sheets[sheet_name]
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")

        for col in ws.columns:
            max_len = max(len(str(c.value or "")) for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 40)


def processar_dataframe_para_excel(df_bruto: pd.DataFrame) -> tuple[bytes, dict]:
    """Processa um DataFrame bruto e retorna os bytes do Excel gerado e o resumo."""
    df, metricas = limpar_dataframe(df_bruto)

    # Resumo por Categoria
    por_categoria = (
        df.groupby("categoria", as_index=False)
        .agg(
            qtd_chamados=("id_chamado", "count"),
            receita_total=("valor", "sum"),
            ticket_medio=("valor", "mean"),
        )
        .sort_values("receita_total", ascending=False)
    )
    por_categoria["receita_total"] = por_categoria["receita_total"].round(2)
    por_categoria["ticket_medio"] = por_categoria["ticket_medio"].round(2)

    # Resumo por Mês e Status
    por_mes_status = (
        df.groupby(["mes_referencia", "status"], as_index=False)
        .agg(qtd=("id_chamado", "count"), valor_total=("valor", "sum"))
        .sort_values(["mes_referencia", "valor_total"], ascending=[True, False])
    )
    por_mes_status["valor_total"] = por_mes_status["valor_total"].round(2)

    receita_total = round(float(df["valor"].sum()), 2)
    ticket_medio = round(float(df["valor"].mean()), 2)

    # Resumo Executivo
    resumo_executivo = pd.DataFrame(
        [
            {"Indicador": "Total de Chamados Válidos", "Valor": metricas["linhas_finais"]},
            {"Indicador": "Duplicatas Removidas", "Valor": metricas["duplicatas_removidas"]},
            {"Indicador": "Receita Total (R$)", "Valor": receita_total},
            {"Indicador": "Ticket Médio Geral (R$)", "Valor": ticket_medio},
        ]
    )

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        resumo_executivo.to_excel(writer, sheet_name="Resumo_Executivo", index=False)
        por_categoria.to_excel(writer, sheet_name="Por_Categoria", index=False)
        por_mes_status.to_excel(writer, sheet_name="Por_Mes_Status", index=False)
        df.to_excel(writer, sheet_name="Dados_Tratados", index=False)
        formatar_planilha(writer)

    resumo = {
        **metricas,
        "receita_total": receita_total,
        "ticket_medio": ticket_medio,
        "por_categoria": por_categoria.to_dict(orient="records"),
    }
    return buffer.getvalue(), resumo


def gerar_relatorio(caminho_entrada: Path, caminho_saida: Path) -> dict:
    df_bruto = pd.read_csv(caminho_entrada)
    excel_bytes, resumo = processar_dataframe_para_excel(df_bruto)

    caminho_saida.parent.mkdir(parents=True, exist_ok=True)
    caminho_saida.write_bytes(excel_bytes)

    print("Relatório gerado com sucesso!")
    print(f"Arquivo: {caminho_saida}")
    print(f"Resumo da limpeza: {resumo}")
    return resumo


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Automação de Relatórios Gerenciais com Python e Pandas.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument(
        "-e",
        "--entrada",
        type=Path,
        default=Path("dados/brutos/atendimentos_brutos.csv"),
        help="Caminho do arquivo CSV bruto de entrada.",
    )
    parser.add_argument(
        "-s",
        "--saida",
        type=Path,
        default=Path("dados/saida/relatorio_gerencial.xlsx"),
        help="Caminho do arquivo Excel (.xlsx) de saída.",
    )
    parser.add_argument(
        "-m",
        "--manual",
        action="store_true",
        help="Exibe o manual completo de funcionamento e exemplos de uso.",
    )

    args = parser.parse_args()
    if args.manual:
        print(MANUAL_USO)
        return

    gerar_relatorio(args.entrada, args.saida)


if __name__ == "__main__":
    main()
