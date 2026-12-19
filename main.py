
import pandas as pd
import os

# Criar pasta de resultados
os.makedirs("resultados", exist_ok=True)

# Ler planilha original
df = pd.read_excel("dados/clientes_exemplo.xlsx")

# Quantidade inicial de registros
total_inicial = len(df)

# Remover espaços extras
for coluna in df.select_dtypes(include="object").columns:
    df[coluna] = df[coluna].str.strip()

# Transformar textos vazios em valores ausentes
df = df.replace(r"^\s*$", pd.NA, regex=True)

# Padronizar nomes e e-mails
df["nome"] = df["nome"].str.title()
df["email"] = df["email"].str.lower()

# Contar campos vazios antes da remoção
campos_vazios = df.isnull().sum()

# Identificar duplicados com e-mail preenchido
duplicados = df[
    df["email"].notna() &
    df.duplicated(subset=["email"], keep="first")
]

total_duplicados = len(duplicados)

# Remover duplicados
df = df.drop(duplicados.index)

# Calcular estatísticas
total_final = len(df)
percentual_removido = (
    total_duplicados / total_inicial * 100
    if total_inicial > 0 else 0
)

# Salvar planilha limpa
df.to_excel(
    "resultados/clientes_organizados.xlsx",
    index=False
)

# Criar relatório
relatorio = pd.DataFrame({
    "Indicador": [
        "Registros analisados",
        "Duplicados removidos",
        "Registros finais",
        "Percentual removido"
    ],
    "Resultado": [
        total_inicial,
        total_duplicados,
        total_final,
        f"{percentual_removido:.2f}%"
    ]
})

# Criar arquivo Excel com duas abas
with pd.ExcelWriter(
    "resultados/relatorio_automatico.xlsx",
    engine="openpyxl"
) as writer:

    relatorio.to_excel(
        writer,
        sheet_name="Resumo",
        index=False
    )

    campos_vazios.to_frame(
        name="Quantidade de campos vazios"
    ).to_excel(
        writer,
        sheet_name="Campos vazios"
    )

print("\n===== RELATÓRIO DA LIMPEZA =====")
print(f"Registros analisados: {total_inicial}")
print(f"Duplicados removidos: {total_duplicados}")
print(f"Registros finais: {total_final}")
print(f"Percentual removido: {percentual_removido:.2f}%")

print("\nCampos vazios por coluna:")
print(campos_vazios)

print("\nArquivos gerados com sucesso!")



