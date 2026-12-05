# TelecomData
Projeto de automação e geração de relatórios utilizando PowerShell e Excel.

## Sobre o projeto

O **TelecomData** é um projeto acadêmico desenvolvido para a disciplina de Sistemas Operacionais II.

Seu objetivo é automatizar a extração, organização, classificação e geração de relatórios de dados de clientes de uma empresa de telecomunicações, utilizando PowerShell e Excel.

## Objetivos

- Automatizar a leitura de planilhas Excel.
- Separar clientes por categorias.
- Identificar registros que precisam de conferência.
- Organizar informações em arquivos CSV.
- Gerar relatórios em Excel.
- Criar um dashboard com indicadores e gráficos.

## Tecnologias utilizadas

- Windows PowerShell
- Microsoft Excel
- Módulo ImportExcel
- Git e GitHub

## Estrutura do projeto

```text
TelecomData/
│
├── Scripts/
│   ├── ExtrairDados.ps1
│   └── GerarExcel.ps1
│
├── Entrada/
│   └── Planilha de dados de entrada
│
├── Relatorios/
│   ├── clientes_ativos.csv
│   ├── clientes_inativos.csv
│   ├── pre_contratos.csv
│   ├── planos_antigos.csv
│   ├── conferir_registros.csv
│   ├── relatorio_geral.txt
│   └── Relatorio_TelecomData.xlsx
│
└── README.md
```

## Funcionamento

### 1. Extração e classificação dos dados

O script `ExtrairDados.ps1` realiza a leitura da planilha Excel, identifica as colunas necessárias e classifica os registros nas seguintes categorias:

- Clientes ativos
- Clientes inativos
- Pré-contratos
- Planos antigos
- Registros para conferência

Ao final, são gerados arquivos CSV e um relatório geral em texto.

### 2. Geração do relatório Excel

O script `GerarExcel.ps1` importa os arquivos CSV gerados na etapa anterior e cria um relatório Excel organizado.

O arquivo contém:

- Dashboard com indicadores.
- Gráfico de distribuição de clientes.
- Gráfico comparativo.
- Abas individuais para cada categoria de registros.

## Como executar

1. Instale o Windows PowerShell.
2. Instale o módulo ImportExcel:

```powershell
Install-Module ImportExcel -Scope CurrentUser
```

3. Coloque a planilha de entrada na pasta `Entrada`.
4. Execute primeiro o script `ExtrairDados.ps1`.
5. Depois execute `GerarExcel.ps1`.
6. Consulte os arquivos gerados na pasta `Relatorios`.

## Resultados esperados

Ao executar os scripts, o sistema realiza a classificação dos dados e gera relatórios organizados, facilitando a análise e a visualização das informações.

## Projeto acadêmico

**Projeto:** TelecomData  
Desenvolvido como atividade acadêmica.
---
## Equipe e identificação acadêmica

**Instituição:** Faculdade de Tecnologia de Jales – Fatec Jales

**Curso:** Análise e Desenvolvimento de Sistemas (ADS)

**Turma:** 4º semestre

**Disciplina:** Sistemas Operacionais II

**Professor:** Prof. Me. Jorge Luís Gregório

### Integrantes

- Nátaly Karolaine Souza Pereira
- Afonso Belchiyors Fernandes Dourado



