
# ======================================================
# TELECOMDATA - GERADOR DE RELATORIO EXCEL
# Cria dashboard, graficos e planilhas organizadas
# ======================================================

# Limpa o terminal antes de iniciar a execucao
Clear-Host

# Define a pasta onde os relatorios CSV foram salvos
$relatorios = Join-Path $PSScriptRoot "..\Relatorios"

# Define o caminho e o nome do arquivo Excel que sera gerado
$arquivoSaida = Join-Path $relatorios "Relatorio_TelecomData.xlsx"

# Importa o modulo ImportExcel, utilizado para criar e formatar planilhas
Import-Module ImportExcel

# Exibe uma mensagem indicando o inicio da geracao do relatorio
Write-Host "GERANDO RELATORIO EXCEL..." -ForegroundColor Cyan

# ======================================================
# 1. IMPORTACAO DOS ARQUIVOS CSV
# ======================================================

# Importa os arquivos CSV gerados pelo primeiro script.
# Cada arquivo contem uma categoria diferente de clientes.
# O delimitador ";" permite separar corretamente as colunas.

$ativos = @(Import-Csv (Join-Path $relatorios "clientes_ativos.csv") -Delimiter ";")
$inativos = @(Import-Csv (Join-Path $relatorios "clientes_inativos.csv") -Delimiter ";")
$preContratos = @(Import-Csv (Join-Path $relatorios "pre_contratos.csv") -Delimiter ";")
$planosAntigos = @(Import-Csv (Join-Path $relatorios "planos_antigos.csv") -Delimiter ";")
$conferir = @(Import-Csv (Join-Path $relatorios "conferir_registros.csv") -Delimiter ";")

# ======================================================
# 2. CRIACAO DA TABELA DE INDICADORES
# ======================================================

# Monta uma lista de indicadores com a quantidade de registros
# encontrados em cada categoria.
# O Count retorna o total de itens de cada lista.

$indicadores = @(
    [PSCustomObject]@{Categoria = "Clientes ativos"; Quantidade = $ativos.Count}
    [PSCustomObject]@{Categoria = "Clientes inativos"; Quantidade = $inativos.Count}
    [PSCustomObject]@{Categoria = "Pre-contratos"; Quantidade = $preContratos.Count}
    [PSCustomObject]@{Categoria = "Planos antigos"; Quantidade = $planosAntigos.Count}
    [PSCustomObject]@{Categoria = "Para conferencia"; Quantidade = $conferir.Count}
)

# ======================================================
# 3. PREPARACAO DOS GRAFICOS
# ======================================================

# Cria um grafico de pizza para representar a distribuicao
# dos clientes por categoria, exibindo percentuais e nomes.

$graficoPizza = New-ExcelChartDefinition `
    -Title "Distribuicao de clientes" `
    -ChartType Pie `
    -XRange "A2:A4" `
    -YRange "B2:B4" `
    -ShowPercent `
    -ShowCategory `
    -Row 7 -Column 0

# Cria um grafico de colunas para comparar visualmente
# a quantidade de clientes entre as categorias selecionadas.

$graficoBarras = New-ExcelChartDefinition `
    -Title "Comparativo de clientes" `
    -ChartType ColumnClustered `
    -XRange "A2:A4" `
    -YRange "B2:B4" `
    -NoLegend `
    -Row 7 -Column 8

# ======================================================
# 4. REMOCAO DO RELATORIO EXCEL ANTERIOR
# ======================================================

# Verifica se ja existe um relatorio Excel com o mesmo nome.
# Se existir, remove somente esse arquivo para gerar uma nova versao.
# Os arquivos CSV e a planilha original permanecem intactos.

if (Test-Path $arquivoSaida) {
    Remove-Item $arquivoSaida -Force
}

# ======================================================
# 5. CRIACAO DA ABA DASHBOARD
# ======================================================

# Exporta a tabela de indicadores para a primeira aba do Excel.
# Tambem aplica formatacao, ajusta as colunas e adiciona os graficos.

$indicadores | Export-Excel `
    -Path $arquivoSaida `
    -WorksheetName "Dashboard" `
    -TableName "Indicadores" `
    -TableStyle Medium2 `
    -AutoSize `
    -FreezeTopRow `
    -BoldTopRow `
    -ExcelChartDefinition @($graficoPizza, $graficoBarras)

# ======================================================
# 6. FUNCAO PARA CRIAR AS ABAS DE DADOS
# ======================================================

# Esta funcao evita repetir o mesmo comando para cada categoria.
# Recebe uma lista de registros, o nome da aba e o nome da tabela.
function Adicionar-Aba {
    param(
        [object[]]$Lista,
        [string]$NomeAba,
        [string]$NomeTabela
    )

    # Se a categoria nao possuir registros, cria uma mensagem
    # informando que nenhum registro foi encontrado.
    if ($Lista.Count -eq 0) {
        $Lista = @(
            [PSCustomObject]@{
                Mensagem = "Nenhum registro encontrado nesta categoria."
            }
        )
    }

    # Exporta os dados para uma nova aba do arquivo Excel.
    # O parametro Append permite adicionar uma aba sem substituir
    # as abas que ja foram criadas anteriormente.

    $Lista | Export-Excel `
        -Path $arquivoSaida `
        -WorksheetName $NomeAba `
        -TableName $NomeTabela `
        -TableStyle Medium4 `
        -AutoSize `
        -AutoFilter `
        -FreezeTopRow `
        -BoldTopRow `
        -Append
}

# ======================================================
# 7. CRIACAO DE TODAS AS ABAS
# ======================================================

# Chama a funcao Adicionar-Aba para criar uma aba
# especifica para cada categoria de registros.

Adicionar-Aba $ativos "Clientes Ativos" "TabelaAtivos"
Adicionar-Aba $inativos "Clientes Inativos" "TabelaInativos"
Adicionar-Aba $preContratos "Pre-Contratos" "TabelaPreContratos"
Adicionar-Aba $planosAntigos "Planos Antigos" "TabelaPlanosAntigos"
Adicionar-Aba $conferir "Conferencia" "TabelaConferencia"

# ======================================================
# 8. FINALIZACAO
# ======================================================

# Exibe mensagens de confirmacao no terminal,
# informando que o relatorio foi criado.

Write-Host ""
Write-Host "======================================" -ForegroundColor Cyan
Write-Host " RELATORIO EXCEL CRIADO COM SUCESSO!" -ForegroundColor Green
Write-Host "======================================" -ForegroundColor Cyan

# Mostra o caminho do arquivo e a quantidade de abas e graficos criados.
Write-Host "Arquivo: $arquivoSaida" -ForegroundColor Yellow
Write-Host "Abas criadas: 6"
Write-Host "Graficos: 2"
Write-Host ""

# Informa que o Excel sera aberto automaticamente.
Write-Host "Abrindo o relatorio..." -ForegroundColor Green

# Abre o arquivo Excel gerado no programa padrao do computador.
Invoke-Item $arquivoSaida
