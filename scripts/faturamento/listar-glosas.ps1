<#
  Lista glosas com os fatos da Central e a sugestão de recurso (sem inventar justificativa clínica).
  Uso: .\listar-glosas.ps1 [-Local "Local A"] [-Competencia 2026-11] [-Situacao "a recorrer"] [-Data dd/MM/aaaa]
#>
param([string]$Local = '', [string]$Competencia = '', [string]$Situacao = 'a recorrer', [string]$Data = '')
. (Join-Path $PSScriptRoot 'lib.ps1')
$hoje = ConvertTo-Data $Data; if (-not $hoje) { $hoje = (Get-Date).Date }
$loc = if ($Local) { Find-Local $Local } else { $null }
if ($Local -and -not $loc) { throw "Local '$Local' não está em config/locais.csv." }
$comp = if ($Competencia) { ConvertTo-Competencia $Competencia } else { '' }
$valores = Get-Valores

$saida = foreach ($g in (Get-Glosas)) {
  if ($loc -and -not (Test-MesmoLocal $loc $g.local)) { continue }
  if ($comp -and $g._competencia -ne $comp) { continue }
  if ($Situacao -and (Get-Chave $Situacao) -ne 'todas' -and (Get-Chave $g.situacao_recurso) -ne (Get-Chave $Situacao)) { continue }
  $l = Find-Local $g.local
  $chave = Get-ChaveExame $g.data_exame $g.atendimento $g.exame
  $e = Find-Envio $l $chave
  $fatos = @(); $argumentos = @(); $faltam = @()
  $mot = Get-Chave $g.codigo_motivo_glosa

  # fatos objetivos
  $dEx = ConvertTo-Data $g.data_exame
  if ($e -and $e.data_envio) {
    $dEn = ConvertTo-Data $e.data_envio
    $dias = if ($dEn -and $dEx) { " ($(($dEn - $dEx).Days) dia(s) após o exame)" } else { '' }
    $fatos += "Laudo enviado em $($e.data_envio)$dias$(if ($e.destinatario) { " para $($e.destinatario)" })."
  } elseif ($e) { $fatos += 'Laudo no histórico sem data de envio registrada.' }
  else { $fatos += 'Laudo não encontrado no histórico.' }
  $envFat = Read-Tabela (Join-Path (Get-PastaFaturamento $l $g._competencia) 'enviados.csv') | Where-Object { $_.chave -eq $chave } | Select-Object -First 1
  if ($envFat) { $fatos += "Consta na relação enviada ao faturamento em $($envFat.enviado_em) ($($envFat.relatorio))." }
  $laudoArq = if ($e) { Find-ArquivoLaudo $l $e.arquivo_laudo } else { $null }
  $fatos += $(if ($laudoArq) { 'Arquivo do laudo localizado (pode ser anexado).' } else { 'Arquivo do laudo NÃO localizado na pasta de laudos.' })

  # tabela vigente x pago
  $tabela = $null
  if ($dEx -and $e) {
    $tipo = if ((Get-Chave $e.tipo_atendimento) -like 'interna*') { 'internação' } else { 'ambulatorial' }
    $tabela = Find-Valor $valores $l $tipo $g.convenio $g.exame $dEx
  }
  $pago = ConvertTo-Valor $g.valor_pago
  if ($null -ne $tabela -and $null -ne $pago -and $pago -lt $tabela) {
    $fatos += "Valor pago ($(Format-Valor $pago)) abaixo da tabela vigente na data do exame ($(Format-Valor $tabela))."
    if ($mot -match 'valor|tabela|pago a menor|preco|honorario') { $argumentos += 'valor de tabela divergente' }
  }
  if ($null -eq $tabela) { $fatos += 'Sem valor de tabela configurado para conferir.' }

  # motivo da glosa x o que a Central tem
  if ($mot -match 'autoriza|guia|senha') { $faltam += 'número da autorização/guia (a Central não guarda esse dado)' }
  if ($mot -match 'prazo|intempest|fora do prazo|atraso') { if ($e -and $e.data_envio) { $argumentos += 'laudo enviado — conferir datas de envio' } }
  if ($mot -match 'laudo|document|ausen|falta|nao enviado|não enviado|sem relatorio') { if ($laudoArq -and $e.data_envio) { $argumentos += 'laudo existe e foi enviado (anexar laudo e comprovante)' } }
  if ($mot -match 'duplic') {
    $mesmos = @(Get-Envios | Where-Object { (Test-MesmoLocal $l $_.local) -and (Get-Chave $_.atendimento) -eq (Get-Chave $g.atendimento) -and -not (Test-Sim $_.retificacao) })
    $fatos += "No histórico há $($mesmos.Count) laudo(s) não retificação com este atendimento."
    if ($mesmos.Count -le 1) { $argumentos += 'histórico tem um único laudo para o atendimento (não há duplicidade)' }
  }
  if ($mot -match 'cid|clinic|indicac|justificativ|pertinen') { $faltam += 'justificativa clínica/indicação (só o profissional pode fornecer; não será redigida pela Central)' }

  $sug = if ($argumentos.Count) { 'cabe recurso' } elseif ($faltam.Count) { 'avaliar — depende de dado que não está na Central' } else { 'avaliar — a Central não tem fato que contradiga a glosa' }
  $pz = ConvertTo-Data $g.prazo_recurso
  $prazoTxt = if (-not $pz) { 'prazo de recurso não configurado' } elseif ($pz -lt $hoje) { "VENCIDO em $($g.prazo_recurso)" } else { "$($g.prazo_recurso) (faltam $(($pz - $hoje).Days) dia(s))" }
  [ordered]@{
    local = $g.local; competencia = $g._competencia; data_exame = $g.data_exame; atendimento = $g.atendimento; exame = $g.exame; convenio = $g.convenio
    valor_previsto = Format-Valor (ConvertTo-Valor $g.valor_previsto); valor_pago = Format-Valor $pago; valor_glosado = Format-Valor (ConvertTo-Valor $g.valor_glosado)
    motivo = $g.codigo_motivo_glosa; prazo = $prazoTxt; situacao = $g.situacao_recurso
    sugestao = $sug; argumentos = @($argumentos); faltam = @($faltam); fatos = @($fatos)
  }
}
ConvertTo-Json -InputObject @($saida) -Depth 4
