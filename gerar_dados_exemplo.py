"""Gera uma base fictícia e 'suja' de atendimentos/vendas para demonstrar a automação."""

from pathlib import Path
import random
import pandas as pd

random.seed(42)

CLIENTES = [
    "  Empresa Alpha Ltda ",
    "empresa alpha ltda",
    "Beta Comércio SA",
    "Gama Serviços ME",
    "Delta Indústria",
    "  Épsilon Tech ",
    "Zeta Logística",
    None,
]

CATEGORIAS = ["Suporte", "Consultoria", "Implementação", "Manutenção"]
STATUS = ["Concluído", "Em Andamento", "Pendente", "Cancelado"]
FORMATOS_DATA = ["%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"]


def gerar_base_suja(destino: Path, linhas: int = 120) -> None:
    registros = []
    for i in range(1, linhas + 1):
        dia = random.randint(1, 28)
        mes = random.randint(1, 3)
        ano = 2026
        fmt = random.choice(FORMATOS_DATA)
        if fmt == "%Y-%m-%d":
            data_str = f"{ano}-{mes:02d}-{dia:02d}"
        elif fmt == "%d/%m/%Y":
            data_str = f"{dia:02d}/{mes:02d}/{ano}"
        else:
            data_str = f"{dia:02d}-{mes:02d}-{ano}"

        valor = round(random.uniform(250, 8500), 2)
        # Simula valores formatados como texto brasileiro ou nulos
        if random.random() < 0.15:
            valor_bruto = f"R$ {valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        elif random.random() < 0.05:
            valor_bruto = None
        else:
            valor_bruto = valor

        registros.append(
            {
                "id_chamado": f"CH-{1000 + i}",
                "data_abertura": data_str,
                "cliente": random.choice(CLIENTES),
                "categoria": random.choice(CATEGORIAS),
                "status": random.choice(STATUS),
                "valor": valor_bruto,
            }
        )

    df = pd.DataFrame(registros)
    # Adiciona duplicatas propositais
    duplicatas = df.sample(n=8, random_state=42)
    df = pd.concat([df, duplicatas], ignore_index=True)

    destino.parent.mkdir(parents=True, exist_ok=True)
    df.to_csv(destino, index=False, encoding="utf-8-sig")
    print(f"Base fictícia gerada em: {destino} ({len(df)} linhas, incluindo duplicatas e ruídos)")


if __name__ == "__main__":
    gerar_base_suja(Path("dados/brutos/atendimentos_brutos.csv"))
