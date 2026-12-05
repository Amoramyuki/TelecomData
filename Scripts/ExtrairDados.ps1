
# ======================================================
# PROJETO TELECOMDATA
# Analise de clientes e planos de internet
# ======================================================
#
# OBJETIVO:
# Automatizar a leitura de uma planilha Excel,
# classificar os registros dos clientes e gerar
# relatorios separados em arquivos CSV e TXT.
#
# REQUISITOS:
# - PowerShell
# - Modulo ImportExcel
# - Planilha Excel (.xlsx) na pasta Entrada
#
# ======================================================

# Limpa o terminal antes de iniciar a execucao,
# deixando a apresentacao do sistema mais organizada.
Clear-Host

# Exibe o nome do projeto no terminal.
Write-Host "======================================" -ForegroundColor Cyan
Write-Host "             TELECOMDATA" -ForegroundColor Cyan
Write-Host "======================================" -ForegroundColor Cyan


# ======================================================
# 1. CONFIGURACAO DOS CAMINHOS DAS PASTAS
# ======================================================

# Define o caminho da pasta Entrada, onde fica a planilha
# original que sera utilizada pelo sistema.
$entrada = Join-Path $PSScriptRoot "..\Entrada"

# Define o caminho da pasta Relatorios, onde serao
# armazenados os arquivos gerados pelo projeto.
$relatorios = Join-Path $PSScriptRoot "..\Relatorios"


# ======================================================
# 2. IDENTIFICACAO DOS PLANOS ATUAIS
# ======================================================

# Define os IDs dos planos considerados atuais.
# 116 = Giga Essencial
# 117 = Giga Plus
#
# Esses identificadores serao utilizados para verificar
# se os clientes estao vinculados a planos atuais.
$planosAtuais = @("116", "117")


# ======================================================
# 3. VERIFICACAO DAS PASTAS
# ======================================================

# Verifica se a pasta Entrada existe.
# Caso nao exista, exibe uma mensagem de erro e encerra
# a execucao, pois nao sera possivel localizar a planilha.
if (!(Test-Path $entrada)) {
    Write-Host "Pasta Entrada nao encontrada!" -ForegroundColor Red
    exit
}

# Verifica se a pasta Relatorios existe.
# Caso nao exista, cria automaticamente a pasta.
if (!(Test-Path $relatorios)) {
    New-Item -ItemType Directory -Path $relatorios -Force | Out-Null
}


# ======================================================
# 4. VERIFICACAO DO MODULO IMPORTEXCEL
# ======================================================

# Verifica se o modulo ImportExcel esta instalado
# e disponivel no PowerShell.
#
# Esse modulo permite importar planilhas Excel
# sem precisar abrir o Microsoft Excel.
if (!(Get-Module -ListAvailable -Name ImportExcel)) {

    # Informa que o modulo sera instalado.
    Write-Host "Instalando o modulo ImportExcel..." -ForegroundColor Yellow

    try {
        # Instala o modulo para o usuario atual.
        # -Force permite a instalacao sem confirmacoes adicionais.
        # -AllowClobber permite substituir comandos com mesmo nome.
        Install-Module ImportExcel -Scope CurrentUser -Force -AllowClobber
    }
    catch {
        # Captura e apresenta possiveis erros durante a instalacao.
        Write-Host "Erro ao instalar ImportExcel." -ForegroundColor Red
        Write-Host $_.Exception.Message
        exit
    }
}

# Carrega o modulo para disponibilizar seus comandos.
Import-Module ImportExcel


# ======================================================
# 5. LOCALIZACAO DA PLANILHA PRINCIPAL
# ======================================================

# Procura arquivos com extensao .xlsx dentro da pasta Entrada.
# O resultado e armazenado em uma lista.
$arquivos = @(Get-ChildItem -Path $entrada -Filter "*.xlsx" -File)

# Verifica se existe exatamente uma planilha na pasta.
# Essa verificacao evita que o sistema processe arquivos
# incorretos ou mais de uma planilha ao mesmo tempo.
if ($arquivos.Count -ne 1) {
    Write-Host "Coloque somente a planilha principal na pasta Entrada." -ForegroundColor Red
    Write-Host "Planilhas encontradas: $($arquivos.Count)"
    exit
}

# Armazena a planilha encontrada para utilizacao posterior.
$arquivo = $arquivos[0]

# Exibe o nome da planilha localizada.
Write-Host "Planilha encontrada: $($arquivo.Name)" -ForegroundColor Green


# ======================================================
# 6. IMPORTACAO DOS DADOS DO EXCEL
# ======================================================

try {
    # Importa os dados da planilha Excel.
    # Cada linha e convertida em um objeto PowerShell.
    $dados = @(Import-Excel -Path $arquivo.FullName)
}
catch {
    # Captura erros que possam ocorrer durante a leitura.
    Write-Host "Erro ao ler a planilha." -ForegroundColor Red
    Write-Host $_.Exception.Message
    exit
}

# Verifica se a planilha possui registros.
# Se estiver vazia, encerra o processamento.
if ($dados.Count -eq 0) {
    Write-Host "A planilha esta vazia!" -ForegroundColor Red
    exit
}


# ======================================================
# 7. FUNCAO PARA NORMALIZAR TEXTOS
# ======================================================

# Esta funcao padroniza os textos recebidos pelo sistema.
# Ela remove espacos extras, converte letras para minusculas
# e remove acentos.
#
# Isso facilita a comparacao de informacoes que podem estar
# escritas de maneiras diferentes na planilha.
function Normalizar-Texto {

    # Define o parametro que recebera o valor a ser tratado.
    param([object]$Valor)

    # Verifica se o valor recebido esta vazio ou nulo.
    if ($null -eq $Valor) {
        return ""
    }

    # Converte o valor para texto, remove espacos das pontas
    # e transforma todas as letras em minusculas.
    $texto = ([string]$Valor).Trim().ToLowerInvariant()

    # Decompoe os caracteres para separar letras de acentos.
    $texto = $texto.Normalize(
        [System.Text.NormalizationForm]::FormD
    )

    # Remove os sinais de acentuacao.
    $texto = $texto -replace '\p{Mn}', ''

    # Retorna o texto normalizado.
    return $texto.Trim()
}


# ======================================================
# 8. IDENTIFICACAO AUTOMATICA DAS COLUNAS
# ======================================================

# Obtem os nomes das colunas existentes na planilha.
$colunas = @($dados[0].PSObject.Properties.Name)

# Funcao responsavel por localizar uma coluna.
#
# Ela permite reconhecer nomes mesmo quando existem
# diferencas de acentuacao, espacos ou underline.
function Encontrar-Coluna {

    # Recebe a lista de colunas e os nomes aceitos.
    param(
        [string[]]$Colunas,
        [string[]]$NomesAceitos
    )

    # Percorre todas as possibilidades de nomes informadas.
    foreach ($nomeAceito in $NomesAceitos) {

        # Normaliza o nome esperado.
        $nomeNormalizado = Normalizar-Texto $nomeAceito

        # Remove caracteres especiais e separadores.
        $nomeNormalizado = $nomeNormalizado -replace '[^a-z0-9]', ''

        # Percorre as colunas existentes na planilha.
        foreach ($coluna in $Colunas) {

            # Normaliza o nome da coluna encontrada.
            $colunaNormalizada = Normalizar-Texto $coluna

            # Remove caracteres especiais e separadores.
            $colunaNormalizada = $colunaNormalizada -replace '[^a-z0-9]', ''

            # Compara os nomes normalizados.
            if ($colunaNormalizada -eq $nomeNormalizado) {

                # Retorna o nome original da coluna encontrada.
                return $coluna
            }
        }
    }

    # Caso nenhuma coluna corresponda aos nomes procurados,
    # retorna um valor nulo.
    return $null
}


# Localiza as colunas necessarias para o processamento.
# Sao aceitas variacoes de escrita em algumas colunas.
$colunaId = Encontrar-Coluna $colunas @("ID")
$colunaAtivo = Encontrar-Coluna $colunas @("Ativo")
$colunaContratoId = Encontrar-Coluna $colunas @("ID contrato", "ID_Contrato")
$colunaContrato = Encontrar-Coluna $colunas @("Contrato")
$colunaStatus = Encontrar-Coluna $colunas @("Status contrato", "Status_Contrato")
$colunaAcesso = Encontrar-Coluna $colunas @("Status acesso", "Status_Acesso")
$colunaPlano = Encontrar-Coluna $colunas @("Plano (número)", "Plano (numero)", "Plano_ID", "Plano")


# Agrupa as colunas obrigatorias em uma lista.
$obrigatorias = @(
    $colunaId,
    $colunaAtivo,
    $colunaContratoId,
    $colunaContrato,
    $colunaStatus,
    $colunaAcesso,
    $colunaPlano
)

# Verifica se todas as colunas obrigatorias foram encontradas.
if ($obrigatorias -contains $null) {

    # Apresenta uma mensagem de erro caso alguma coluna esteja faltando.
    Write-Host "Uma ou mais colunas nao foram encontradas!" -ForegroundColor Red

    # Mostra os nomes das colunas existentes para facilitar a verificacao.
    Write-Host "Colunas existentes: $($colunas -join ', ')"
    exit
}


# ======================================================
# 9. PREPARACAO DAS LISTAS DE CLASSIFICACAO
# ======================================================

# Cada lista recebera os registros conforme sua classificacao.

# Lista de clientes ativos.
$ativos = @()

# Lista de clientes inativos.
$inativos = @()

# Lista de registros identificados como pre-contratos.
$preContratos = @()

# Lista de clientes ativos vinculados a planos antigos.
$planosAntigos = @()

# Lista de registros que precisam de verificacao manual.
$conferir = @()


# ======================================================
# 10. ANALISE E CLASSIFICACAO DOS REGISTROS
# ======================================================

# Percorre todos os registros importados da planilha.
foreach ($registro in $dados) {

    # Recupera as informacoes de cada cliente.
    # Os nomes das colunas foram identificados anteriormente.
    $id = $registro.PSObject.Properties[$colunaId].Value
    $idContrato = $registro.PSObject.Properties[$colunaContratoId].Value
    $contrato = $registro.PSObject.Properties[$colunaContrato].Value
    $ativo = $registro.PSObject.Properties[$colunaAtivo].Value
    $status = $registro.PSObject.Properties[$colunaStatus].Value
    $acesso = $registro.PSObject.Properties[$colunaAcesso].Value
    $plano = $registro.PSObject.Properties[$colunaPlano].Value

    # Normaliza os valores para facilitar as comparacoes.
    $ativoTexto = Normalizar-Texto $ativo
    $statusTexto = Normalizar-Texto $status

    # Converte o identificador do plano para texto,
    # removendo espacos e o final .0 quando presente.
    # Isso evita diferencas entre valores como 116 e 116.0.
    $planoTexto = ([string]$plano).Trim() -replace '\.0$', ''


    # Monta um objeto com os dados que serao utilizados
    # nos arquivos de relatorio.
    $item = [PSCustomObject]@{
        ID = $id
        ID_Contrato = $idContrato
        Contrato = $contrato
        Ativo = $ativo
        Status_Contrato = $status
        Status_Acesso = $acesso
        Plano_ID = $plano
    }


    # --------------------------------------------------
    # PRIMEIRA CLASSIFICACAO: PRE-CONTRATOS
    # --------------------------------------------------

    # Verifica se o status do contrato contem a identificacao
    # de pre-contrato, aceitando espaco ou hifen.
    if ($statusTexto -match 'pre[\s-]?contrato') {

        # Adiciona o registro a lista de pre-contratos.
        $preContratos += $item

        # Pula para o proximo registro, evitando que ele
        # seja classificado novamente em outra categoria.
        continue
    }


    # --------------------------------------------------
    # SEGUNDA CLASSIFICACAO: CLIENTES ATIVOS
    # --------------------------------------------------

    # Verifica se o campo Ativo possui um valor afirmativo.
    if ($ativoTexto -in @("sim", "s", "yes", "true")) {

        # Adiciona o registro a lista de clientes ativos.
        $ativos += $item

        # Verifica se o plano do cliente esta fora da lista atual.
        if ($planoTexto -notin $planosAtuais) {

            # Adiciona o registro a lista de planos antigos.
            $planosAntigos += $item
        }
    }


    # --------------------------------------------------
    # TERCEIRA CLASSIFICACAO: CLIENTES INATIVOS
    # --------------------------------------------------

    # Verifica se o campo Ativo possui um valor negativo.
    elseif ($ativoTexto -in @("nao", "n", "no", "false")) {

        # Adiciona o registro a lista de clientes inativos.
        $inativos += $item
    }


    # --------------------------------------------------
    # QUARTA CLASSIFICACAO: REGISTROS PARA CONFERENCIA
    # --------------------------------------------------

    # Caso o valor nao corresponda a ativo nem inativo,
    # o registro e encaminhado para verificacao manual.
    else {
        $conferir += $item
    }
}


# ======================================================
# 11. EXPORTACAO DOS RELATORIOS EM CSV
# ======================================================

# Funcao responsavel por exportar as listas classificadas.
#
# Os arquivos sao salvos no formato CSV, utilizando
# ponto e virgula como separador para facilitar a abertura
# e visualizacao no Microsoft Excel.
function Exportar-Relatorio {

    # Recebe a lista de registros e o nome do arquivo.
    param(
        [object[]]$Lista,
        [string]$Nome
    )

    # Monta o caminho completo do arquivo de destino.
    $caminho = Join-Path $relatorios $Nome

    # Verifica se a lista possui registros.
    if ($Lista.Count -gt 0) {

        # Exporta os registros para um arquivo CSV.
        #
        # -NoTypeInformation evita a inclusao de informacoes
        # sobre o tipo dos objetos no arquivo.
        #
        # -Encoding UTF8 define a codificacao do arquivo.
        #
        # -Delimiter ";" utiliza ponto e virgula como separador.
        $Lista | Export-Csv -Path $caminho `
            -NoTypeInformation -Encoding UTF8 -Delimiter ";"
    }
    else {

        # Caso a lista esteja vazia, cria o arquivo CSV
        # contendo somente os nomes das colunas.
        #
        # Dessa forma, todos os relatorios sao gerados,
        # mesmo quando nao existem registros naquela categoria.
        Set-Content -Path $caminho `
            -Value '"ID";"ID_Contrato";"Contrato";"Ativo";"Status_Contrato";"Status_Acesso";"Plano_ID"' `
            -Encoding UTF8
    }
}


# Executa a funcao de exportacao para cada categoria.
# Cada lista gera um arquivo CSV independente.

# Relatorio de clientes ativos.
Exportar-Relatorio -Lista $ativos -Nome "clientes_ativos.csv"

# Relatorio de clientes inativos.
Exportar-Relatorio -Lista $inativos -Nome "clientes_inativos.csv"

# Relatorio de pre-contratos.
Exportar-Relatorio -Lista $preContratos -Nome "pre_contratos.csv"

# Relatorio de clientes vinculados a planos antigos.
Exportar-Relatorio -Lista $planosAntigos -Nome "planos_antigos.csv"

# Relatorio de registros que precisam de conferencia.
Exportar-Relatorio -Lista $conferir -Nome "conferir_registros.csv"


# ======================================================
# 12. GERACAO DO RELATORIO GERAL
# ======================================================

# Calcula a quantidade total de registros importados.
$total = $dados.Count

# Monta o conteudo do relatorio geral.
# O relatorio apresenta a data da analise, a planilha
# utilizada e a quantidade de registros em cada categoria.
$texto = @"
======================================
          RELATORIO TELECOMDATA
======================================

Data da analise: $(Get-Date -Format "dd/MM/yyyy HH:mm")
Planilha: $($arquivo.Name)

TOTAL DE REGISTROS: $total

CLIENTES ATIVOS: $($ativos.Count)
CLIENTES INATIVOS: $($inativos.Count)
PRE-CONTRATOS: $($preContratos.Count)
PLANOS FORA DA LISTA ATUAL: $($planosAntigos.Count)
REGISTROS PARA CONFERENCIA: $($conferir.Count)

PLANOS ATUAIS:
ID 116 - Giga Essencial
ID 117 - Giga Plus

======================================
             FIM DO RELATORIO
======================================
"@

# Salva o conteudo em um arquivo TXT dentro da pasta Relatorios.
# A codificacao UTF-8 permite armazenar corretamente os textos.
$texto | Set-Content `
    -Path (Join-Path $relatorios "relatorio_geral.txt") `
    -Encoding UTF8


# ======================================================
# 13. EXIBICAO DO RESULTADO NO TERMINAL
# ======================================================

# Exibe um resumo da execucao diretamente no PowerShell.
Write-Host ""
Write-Host "========== RESULTADO ==========" -ForegroundColor Cyan

# Quantidade total de registros analisados.
Write-Host "Total: $total"

# Quantidade de clientes ativos.
Write-Host "Ativos: $($ativos.Count)" -ForegroundColor Green

# Quantidade de clientes inativos.
Write-Host "Inativos: $($inativos.Count)" -ForegroundColor Yellow

# Quantidade de pre-contratos.
Write-Host "Pre-contratos: $($preContratos.Count)" -ForegroundColor Cyan

# Quantidade de clientes em planos antigos.
Write-Host "Planos antigos: $($planosAntigos.Count)" -ForegroundColor Magenta

# Quantidade de registros para conferencia.
Write-Host "Para conferencia: $($conferir.Count)" -ForegroundColor Red

# Mensagem final informando que a geracao dos arquivos terminou.
Write-Host ""
Write-Host "Relatorios gerados com sucesso!" -ForegroundColor Green
Write-Host "Confira a pasta Relatorios."
