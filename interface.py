import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
import os
from datetime import datetime
import sys
from pathlib import Path

if getattr(sys, "frozen", False):
    PASTA_PROGRAMA = Path(sys.executable).parent
else:
    PASTA_PROGRAMA = Path(__file__).parent

PASTA_RESULTADOS = PASTA_PROGRAMA / "resultados"

def limpar_planilha():
    arquivo = filedialog.askopenfilename(
        title="Selecione uma planilha",
        filetypes=[("Arquivos Excel", "*.xlsx")]
    )

    if not arquivo:
        return

    try:
        df = pd.read_excel(arquivo)

        total_inicial = len(df)

        # Limpeza dos textos
        for coluna in df.select_dtypes(include="object").columns:
            df[coluna] = df[coluna].str.strip()

        df = df.replace(r"^\s*$", pd.NA, regex=True)

        # Padronização
        if "nome" in df.columns:
            df["nome"] = df["nome"].str.title()

        if "email" in df.columns:
            df["email"] = df["email"].str.lower()

        # Identificação de campos vazios
        campos_vazios = df.isnull().sum()

        # Remoção de duplicados por e-mail
        if "email" in df.columns:
            duplicados = df[
                df["email"].notna() &
                df.duplicated(subset=["email"], keep="first")
            ]
            total_duplicados = len(duplicados)
            df = df.drop(duplicados.index)
        else:
            total_duplicados = 0

        total_final = len(df)

        percentual = (
            total_duplicados / total_inicial * 100
            if total_inicial > 0 else 0
        )

        # Criar pasta de resultados
        PASTA_RESULTADOS.mkdir(exist_ok=True)

        data_hora = datetime.now().strftime("%Y%m%d_%H%M%S")

        caminho_saida = str(
         PASTA_RESULTADOS / f"planilha_organizada_{data_hora}.xlsx"
        )

        df.to_excel(caminho_saida, index=False)

        # Gerar relatório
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
                f"{percentual:.2f}%"
            ]
        })

        caminho_relatorio = str(
        PASTA_RESULTADOS / f"relatorio_interface_{data_hora}.xlsx"
        )

        with pd.ExcelWriter(
            caminho_relatorio,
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

        resultado.config(
            text=(
                f"Processamento concluído!\n\n"
                f"Registros analisados: {total_inicial}\n"
                f"Duplicados removidos: {total_duplicados}\n"
                f"Registros finais: {total_final}\n"
                f"Removidos: {percentual:.2f}%\n\n"
                f"Arquivos salvos em: resultados/"
            )
        )

    except Exception as erro:
        messagebox.showerror(
            "Erro",
            f"Não foi possível processar a planilha:\n{erro}"
        )


# Janela principal
janela = tk.Tk()
janela.title("Planilha Fácil - Automatizador")
janela.geometry("500x400")
janela.configure(bg="#F2F6FA")

titulo = tk.Label(
    janela,
    text="PLANILHA FÁCIL",
    font=("Arial", 20, "bold"),
    fg="#142B4A",
    bg="#F2F6FA"
)
titulo.pack(pady=25)

subtitulo = tk.Label(
    janela,
    text="Organize seus dados automaticamente",
    font=("Arial", 11),
    fg="#526174",
    bg="#F2F6FA"
)
subtitulo.pack(pady=5)

botao = tk.Button(
    janela,
    text="Selecionar planilha e organizar",
    command=limpar_planilha,
    font=("Arial", 11, "bold"),
    bg="#246BCE",
    fg="white",
    padx=15,
    pady=10
)
botao.pack(pady=25)

resultado = tk.Label(
    janela,
    text="Aguardando seleção de arquivo...",
    font=("Arial", 10),
    fg="#142B4A",
    bg="#F2F6FA",
    justify="left"
)
resultado.pack(pady=15)

janela.mainloop()
