# Automação de Relatórios Gerenciais com Python e Pandas

Projeto prático de **portfólio para Analista de Dados Júnior**, simulando uma rotina real de trabalho: transformar planilhas brutas e inconsistentes em um **relatório executivo em Excel** pronto para tomada de decisão — sem expor dados reais ou confidenciais.

## Problema de Negócio
No dia a dia operacional, é comum receber exportações de sistemas (CSV/Excel) com:
- Registros duplicados
- Datas em formatos mistos (`YYYY-MM-DD`, `DD/MM/YYYY`, `DD-MM-YYYY`)
- Nomes de clientes sem padronização (espaços extras, maiúsculas/minúsculas misturadas, valores nulos)
- Valores monetários misturando números e texto (`R$ 1.250,50`)

Fazer essa limpeza manualmente no Excel toda semana consome tempo e gera risco de erro humano.

## Solução Implementada
Pipeline automatizado em **Python + Pandas + OpenPyXL** que:
1. Lê a base bruta em CSV (`dados/brutos/atendimentos_brutos.csv`).
2. Remove duplicatas, padroniza textos, converte datas mistas e limpa valores monetários.
3. Gera um arquivo Excel (`dados/saida/relatorio_gerencial.xlsx`) com 4 abas formatadas:
   - `Resumo_Executivo`: KPIs principais e auditoria da limpeza.
   - `Por_Categoria`: Volume, receita total e ticket médio por categoria.
   - `Por_Mes_Status`: Evolução mensal por status.
   - `Dados_Tratados`: Base limpa pronta para consumo em BI (Power BI / Looker Studio).

## Como Executar

```bash
pip install -r requirements.txt
python gerar_dados_exemplo.py
python gerar_relatorio.py
```
