<#
  Atualiza a situação do recurso de uma glosa em glosas.csv e envios.csv.
  Uso:
    .\registrar-recurso.ps1 -Local "Local A" -Atendimento A1003 [-Exame ETE] [-Competencia 2026-11] -Situacao recorrido [-Data dd/MM/aaaa] [-Observacao "..."]
    .\registrar-recurso.ps1 ... -Situacao revertido [-ValorRecuperado 900,00]   # padrão: o valor glosado inteiro
    .\registrar-recurso.ps1 ... -Situacao mantido | desistido
#>
param(
  [Parameter(Mandatory)] [string]$Local,
  [Parameter(Mandatory)] [string]$Atendimento,
  [string]$Exame = '',
  [string]$Competencia = '',
  [Parameter(Mandatory)] [ValidateSet('recorrido', 'revertido', 'mantido', 'desistido')] [string]$Situacao,
  [string]$Data = '',
  [string]$ValorRecuperado = '',
  [string]$Observacao = ''
)
. (Join-Path $PSScriptRoot 'lib.ps1')
$loc = Find-Local $Local
if (-not $loc) { throw "Local '$Local' não está em config/locais.csv." }
$comp = if ($Competencia) { ConvertTo-Competencia $Competencia } else { '' }
$g = Find-Glosa $loc $Atendimento $Exame $comp
$dt = ConvertTo-Data $Data; if (-not $dt) { $dt = (Get-Date).Date }
$chave = Get-ChaveExame $g.data_exame $g.atendimento $g.exame

# glosas.csv
$lista = Read-Tabela $g._arquivo
$alvo = $lista | Where-Object { (Get-ChaveExame $_.data_exame $_.atendimento $_.exame) -eq $chave -and (Test-MesmoLocal $loc $_.local) } | Select-Object -First 1
$alvo.situacao_recurso = $Situacao
$nota = "$Situacao em $(Format-Data $dt)"
$rec = $null
if ($Situacao -eq 'revertido') {
  $rec = if ($ValorRecuperado) { ConvertTo-Valor $ValorRecuperado } else { ConvertTo-Valor $g.valor_glosado }
  if ($null -eq $rec) { throw 'Informe -ValorRecuperado (o valor glosado não está preenchido).' }
  $nota += " (recuperado $(Format-Valor $rec))"
}
if ($Observacao) { $nota += " — $Observacao" }
$alvo.observacao = (@($alvo.observacao, $nota) | Where-Object { $_ }) -join '; '
Write-Tabela $lista $g._arquivo $script:ColunasGlosas

# envios.csv
$e = Find-Envio $loc $chave
if ($e) {
  $campos = @{}
  if ($Situacao -eq 'recorrido') { $campos.recurso = 'sim'; $campos.data_recurso = Format-Data $dt }
  if ($Situacao -eq 'desistido') { $campos.recurso = 'não'; $campos.resultado_recurso = 'desistido' }
  if ($Situacao -in @('revertido', 'mantido')) {
    $campos.resultado_recurso = "$Situacao em $(Format-Data $dt)"
    if (-not ($e.PSObject.Properties.Name -contains 'recurso') -or -not $e.recurso) { $campos.recurso = 'sim' }
  }
  if ($Situacao -eq 'revertido') {
    $pagoAntes = ConvertTo-Valor $e.valor_pago; if ($null -eq $pagoAntes) { $pagoAntes = [decimal]0 }
    $novo = $pagoAntes + $rec
    $campos.valor_pago = Format-ValorCsv $novo
    $prev = ConvertTo-Valor $e.valor_previsto
    $campos.situacao_pagamento = if ($null -ne $prev -and $novo -lt $prev) { 'pago a menor' } else { 'pago' }
  }
  Update-EnviosFaturamento @(@{ Arquivo = $e._arquivo; Chave = $chave; Local = $loc; Campos = $campos })
}
[ordered]@{ local = $loc.local; atendimento = $g.atendimento; exame = $g.exame; situacao = $Situacao; recuperado = $(if ($null -ne $rec) { Format-Valor $rec } else { '' }); glosas = $g._arquivo } | ConvertTo-Json
