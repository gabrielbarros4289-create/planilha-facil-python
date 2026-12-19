# Planilha Fácil – Automatizador de Planilhas Excel

Aplicativo desenvolvido em Python para automatizar a limpeza, organização e tratamento de dados em planilhas Excel, por meio de uma interface gráfica simples e intuitiva.

O projeto foi desenvolvido com o objetivo de facilitar tarefas administrativas, reduzir trabalhos manuais e tornar a organização de informações mais rápida e eficiente.

## Funcionalidades

- Importação de arquivos Excel (.xlsx).
- Remoção de espaços desnecessários.
- Padronização de nomes e endereços de e-mail.
- Identificação e remoção de registros duplicados com base no e-mail.
- Identificação de campos vazios.
- Geração automática de planilhas organizadas.
- Criação de relatórios com indicadores do processamento.
- Salvamento automático dos resultados, sem sobrescrever processamentos anteriores.
- Interface gráfica para facilitar a utilização.

## Tecnologias utilizadas

- Python
- Pandas
- OpenPyXL
- Tkinter
- PyInstaller

## Estrutura do projeto

```text
planilha-facil-python/
│
├── dados/
│   └── clientes_exemplo.xlsx
│
├── resultados/
│
├── interface.py
├── main.py
├── requirements.txt
├── README.md
└── .gitignore
```

## Como utilizar

### Executar pelo Python

1. Instale o Python.
2. Clone ou baixe este repositório.
3. Instale as dependências:

```bash
python -m pip install -r requirements.txt
```

4. Execute o programa:

```bash
python interface.py
```

5. Clique em selecionar planilha e escolha um arquivo Excel (.xlsx).
6. Aguarde o processamento.

Os arquivos organizados e os relatórios serão salvos automaticamente na pasta `resultados`.

## Arquivos gerados

O programa gera dois arquivos:

- **Planilha organizada:** contém os dados tratados e sem registros duplicados por e-mail.
- **Relatório automático:** apresenta o resumo do processamento e a quantidade de campos vazios encontrados.

## Demonstração

As imagens da interface e do funcionamento do programa serão adicionadas nesta seção.

## Objetivo do projeto

Este projeto faz parte do meu portfólio de desenvolvimento e demonstra a aplicação de Python na automação de tarefas administrativas e no tratamento de dados.

## Desenvolvedor

Gabriel Barros

GitHub: https://github.com/gabrielbarros4289-create

Projeto: https://github.com/gabrielbarros4289-create/planilha-facil-python