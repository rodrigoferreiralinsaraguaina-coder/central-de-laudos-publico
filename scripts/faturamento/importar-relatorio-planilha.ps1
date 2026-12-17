<#
  Importa a planilha de pagamento (.xls/.xlsx) que um local manda e grava um CSV sem nome de paciente.

  Uso: .\importar-relatorio-planilha.ps1 -Arquivo <planilha> -Local <código ou nome do local> [-Competencia AAAA-MM] [-Origem exames|consultorio] [-Simular]

  - Os nomes das colunas da planilha vêm de config/planilha-relatorio.csv (campo;coluna). Cada local
    tem o seu formato: ajuste esse arquivo antes do primeiro uso.
  - Lê a planilha pelo Excel (somente leitura) e grava
    faturamento/<local>/<competência>/demonstrativos/relatorio-<origem>-<competência>.csv
  - NÃO grava nome de paciente (nenhuma coluna de nome é lida) nem a planilha original.
    Identificação = nº do atendimento/OS + data + procedimento.
  - Imprime JSON com o resumo (itens, total, total da planilha, por exame, por convênio).
#>
param(
  [Parameter(Mandatory)][string]$Arquivo,
  [string]$Local = '',
  [string]$Competencia = '',
  [ValidateSet('', 'exames', 'consultorio')][string]$Origem = '',
  [switch]$Simular
)
. (Join-Path $PSScriptRoot 'lib.ps1')

if (-not $Local) { throw 'Informe o local (-Local) ou preencha local_planilha_padrao em config/faturamento.csv.' }
$loc = Find-Local $Local
if (-not $loc) { throw "Local '$Local' não está em config/locais.csv." }

# Mapeamento das colunas da planilha (campo da Central -> cabeçalho na planilha do local)
$mapa = @{ data = 'DATA'; atendimento = 'ATENDIMENTO'; procedimento = 'PROCEDIMENTO'; convenio = 'CONVENIO'
           setor = 'SETOR'; valor_apresentado = 'VALOR'; valor_pago = 'VALOR A PAGAR' }
foreach ($l in (Read-Tabela (Join-Path $script:Raiz 'config\planilha-relatorio.csv'))) {
  if ($l.campo -and $mapa.ContainsKey($l.campo)) { $mapa[$l.campo] = ([string]$l.coluna).Trim().ToUpperInvariant() }
}

$Colunas = @('data_exame','hora','atendimento','exame','procedimento','convenio','setor','valor_apresentado',
  'valor_pago','valor_glosado','codigo_glosa','motivo_glosa','data_pagamento','origem')

# Procedimento do local -> código curto usado na Central (mesmos códigos do tipo na agenda do app)
function Get-CodigoExame([string]$p) {
  $k = Get-Chave $p
  if ($k -match 'transesofag') { return 'ETE' }
  if ($k -match 'farmacolog') { return 'EEF' }
  if ($k -match 'stress|estresse') { return 'EEX' }
  if ($k -match 'strain') { return 'ETS' }
  if ($k -match 'ecodopplercardiograma|ecocardiograma') { return 'ETT' }
  if ($k -match '^ecg|eletrocardiograma') { return 'ECG' }
  if ($k -match 'mapa|monitorizacao ambulatorial') { return 'MAPA' }
  if ($k -match 'holter') { return 'HOLTER' }
  if ($k -match 'doppler') { return 'DOPPLER' }
  if ($k -match 'ultrass') { return 'US' }
  if ($k -match 'consulta') { return 'CONSULTA' }
  'OUTRO'
}
function Get-Num($v) {
  if ($null -eq $v) { return $null }
  if ($v -is [double] -or $v -is [decimal] -or $v -is [int]) { return [decimal]$v }
  ConvertTo-Valor ([string]$v)
}

$caminho = (Resolve-Path -LiteralPath $Arquivo).Path
$nomeArq = [IO.Path]::GetFileName($caminho)

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  $wb = $xl.Workbooks.Open($caminho, 0, $true)
  $ws = $wb.Worksheets.Item(1)
  $m = $ws.UsedRange.Value2
  $wb.Close($false)
} finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl); [GC]::Collect() }

$nLin = $m.GetLength(0); $nCol = $m.GetLength(1)
$idx = @{}
for ($j = 1; $j -le $nCol; $j++) { $h = ([string]$m[1, $j]).Trim().ToUpperInvariant(); if ($h) { $idx[$h] = $j } }
function Get-Col([string]$campo) { $c = $mapa[$campo]; if ($c -and $idx.ContainsKey($c)) { $idx[$c] } else { $null } }
foreach ($obr in 'data','procedimento','valor_pago','convenio') {
  if (-not (Get-Col $obr)) { throw "Coluna '$($mapa[$obr])' (campo $obr) não encontrada na planilha. Ajuste config/planilha-relatorio.csv. Colunas: $($idx.Keys -join ', ')" }
}
$cData = Get-Col 'data'; $cProc = Get-Col 'procedimento'; $cPago = Get-Col 'valor_pago'; $cConv = Get-Col 'convenio'
$cOS = Get-Col 'atendimento'; $cValor = Get-Col 'valor_apresentado'; $cSetor = Get-Col 'setor'

$itens = New-Object Collections.ArrayList
$totalPlanilha = $null; $ignoradas = 0
for ($i = 2; $i -le $nLin; $i++) {
  $os = if ($cOS) { ([string]$m[$i, $cOS]).Trim() } else { '' }
  $linhaTxt = (1..$nCol | ForEach-Object { [string]$m[$i, $_] }) -join ' '
  $temItem = if ($cOS) { [bool]$os } else { [bool]([string]$m[$i, $cProc]).Trim() -and $null -ne $m[$i, $cData] }
  if (-not $temItem) {
    if ($linhaTxt -match 'TOTAL') { $totalPlanilha = Get-Num $m[$i, $cPago] }
    elseif ($linhaTxt.Trim()) { $ignoradas++ }
    continue
  }
  if ($os -match '^\d+\.0$') { $os = $os -replace '\.0$', '' }
  $dt = $m[$i, $cData]
  $data = $null
  if ($dt -is [double]) { $data = [datetime]::FromOADate($dt) } else { $data = ConvertTo-Data (([string]$dt).Split(' ')[0]) }
  $proc = ([string]$m[$i, $cProc]).Trim()
  [void]$itens.Add([pscustomobject][ordered]@{
    data_exame = Format-Data $data
    hora = $(if ($data) { $data.ToString('HH:mm') } else { '' })
    atendimento = $os
    exame = Get-CodigoExame $proc
    procedimento = $proc
    convenio = (([string]$m[$i, $cConv]) -replace '\s+', ' ').Trim()
    setor = $(if ($cSetor) { ([string]$m[$i, $cSetor]).Trim() } else { '' })
    valor_apresentado = Format-ValorCsv $(if ($cValor) { Get-Num $m[$i, $cValor] } else { $null })
    valor_pago = Format-ValorCsv (Get-Num $m[$i, $cPago])
    valor_glosado = ''; codigo_glosa = ''; motivo_glosa = ''; data_pagamento = ''
    origem = ''
  })
}
if ($itens.Count -eq 0) { throw 'Nenhum exame encontrado na planilha.' }

# origem e competência
if (-not $Origem) { $Origem = $(if ((Get-Chave $nomeArq) -match 'consult') { 'consultorio' } else { 'exames' }) }
foreach ($it in $itens) { $it.origem = $Origem }
if (-not $Competencia) {
  if ($nomeArq -match '(\d{2})[-_\.](\d{4})') { $Competencia = "$($Matches[2])-$($Matches[1])" }
  else { $Competencia = ($itens | Group-Object { (ConvertTo-Data $_.data_exame).ToString('yyyy-MM') } | Sort-Object Count -Descending | Select-Object -First 1).Name }
}
if ($Competencia -notmatch '^\d{4}-\d{2}$') { throw "Competência inválida: $Competencia (use AAAA-MM)" }

$pasta = Join-Path (Get-PastaFaturamento $loc $Competencia) 'demonstrativos'
$saida = Join-Path $pasta "relatorio-$Origem-$Competencia.csv"
$jaExistia = Test-Path -LiteralPath $saida

$total = ($itens | ForEach-Object { ConvertTo-Valor $_.valor_pago } | Measure-Object -Sum).Sum
$avisos = @()
if ($null -ne $totalPlanilha -and [Math]::Abs([decimal]$total - [decimal]$totalPlanilha) -gt 1) { $avisos += "Soma dos itens ($(Format-Valor $total)) difere do TOTAL da planilha ($(Format-Valor $totalPlanilha))." }
if ($ignoradas) { $avisos += "$ignoradas linha(s) sem exame ignoradas." }
if (-not $cOS) { $avisos += 'Planilha sem nº de atendimento/OS: a conferência casa por data + procedimento.' }
$dup = @($itens | Where-Object { $_.atendimento } | Group-Object atendimento, exame | Where-Object Count -gt 1)
if ($dup.Count) { $avisos += "$($dup.Count) atendimento(s) repetido(s) com o mesmo exame." }
$fora = @($itens | Where-Object { (ConvertTo-Data $_.data_exame).ToString('yyyy-MM') -ne $Competencia }).Count
if ($fora) { $avisos += "$fora exame(s) com data fora do mês $Competencia." }

if (-not $Simular) { Write-Tabela $itens $saida $Colunas }

$datas = $itens | ForEach-Object { ConvertTo-Data $_.data_exame } | Sort-Object
[ordered]@{
  simulado = [bool]$Simular
  local = $loc.local; origem = $Origem; competencia = $Competencia
  arquivo = $(if ($Simular) { '' } else { $saida.Substring($script:Raiz.Length + 1) })
  substituiu_anterior = [bool]($jaExistia -and -not $Simular)
  itens = $itens.Count
  periodo = "$(Format-Data $datas[0]) a $(Format-Data $datas[-1])"
  total_itens = Format-Valor $total
  total_planilha = Format-Valor $totalPlanilha
  por_exame = @($itens | Group-Object exame | Sort-Object Count -Descending | ForEach-Object { [ordered]@{ exame = $_.Name; qtd = $_.Count; valor = Format-Valor (($_.Group | ForEach-Object { ConvertTo-Valor $_.valor_pago } | Measure-Object -Sum).Sum) } })
  por_convenio = @($itens | Group-Object convenio | Sort-Object Count -Descending | ForEach-Object { [ordered]@{ convenio = $_.Name; qtd = $_.Count } })
  avisos = @($avisos)
} | ConvertTo-Json -Depth 4
