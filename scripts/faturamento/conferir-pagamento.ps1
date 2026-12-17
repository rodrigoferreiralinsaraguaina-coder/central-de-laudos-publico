<#
  Confere um demonstrativo de pagamento contra o histórico de laudos.
  Entrada: demonstrativo transcrito pelo Claude para CSV ';' com as colunas (paciente é opcional e só vai para o relatório)
    data_exame;atendimento;paciente;exame;convenio;valor_apresentado;valor_pago;valor_glosado;codigo_glosa;motivo_glosa;data_pagamento
  Uso:
    .\conferir-pagamento.ps1 -Local "Local A" -Competencia 2026-11 -Demonstrativo <csv> [-DataDemonstrativo dd/MM/aaaa] [-DataPagamento dd/MM/aaaa] [-Observacao "..."] [-Simular]
  Casa por nº do atendimento; sem ele, pelas iniciais do paciente + data + exame (o histórico guarda iniciais); senão, data + exame. Nunca estima valor.
  Grava: envios.csv (colunas de faturamento), historico/<competência>/glosas.csv e faturamento/<local>/<competência>/conferencia-<data>.csv e .pdf
  O nome do paciente aparece só no relatório de conferência (CSV/PDF); envios.csv e glosas.csv continuam sem nome.
#>
param(
  [Parameter(Mandatory)] [string]$Local,
  [Parameter(Mandatory)] [string]$Competencia,
  [Parameter(Mandatory)] [string]$Demonstrativo,
  [string]$DataDemonstrativo = '',
  [string]$DataPagamento = '',
  [string]$Observacao = '',
  [switch]$Simular
)
. (Join-Path $PSScriptRoot 'lib.ps1')

$loc = Find-Local $Local
if (-not $loc) { throw "Local '$Local' não está em config/locais.csv." }
$comp = ConvertTo-Competencia $Competencia
$pasta = Get-PastaFaturamento $loc $comp
$dataDem = ConvertTo-Data $DataDemonstrativo; if (-not $dataDem) { $dataDem = (Get-Date).Date }
$dataPagPadrao = ConvertTo-Data $DataPagamento
$valores = Get-Valores
$avisos = New-Object Collections.ArrayList

$dem = @(Read-Tabela $Demonstrativo)
if ($dem.Count -eq 0) { throw "Demonstrativo vazio ou ilegível: $Demonstrativo" }

# ---------- laudos do local (sem retificações) ----------
$todos = foreach ($e in (Get-Envios)) {
  if (-not (Test-MesmoLocal $loc $e.local) -or (Test-Sim $e.retificacao)) { continue }
  $d = ConvertTo-Data $e.data_exame
  if (-not $d) { continue }
  $cf = if ($e.PSObject.Properties.Name -contains 'competencia_faturamento' -and $e.competencia_faturamento) { $e.competencia_faturamento } else { (Get-Competencia $d $loc).Competencia }
  $prev = $null; $prevDoHist = $false
  if ($e.PSObject.Properties.Name -contains 'valor_previsto' -and $e.valor_previsto) { $prev = ConvertTo-Valor $e.valor_previsto; $prevDoHist = $true }
  if ($null -eq $prev) {
    $tipo = if ((Get-Chave $e.tipo_atendimento) -like 'interna*') { 'internação' } else { 'ambulatorial' }
    $prev = Find-Valor $valores $loc $tipo $e.convenio $e.exame $d
  }
  $sit = if ($e.PSObject.Properties.Name -contains 'situacao_pagamento') { [string]$e.situacao_pagamento } else { '' }
  [pscustomobject]@{ Chave = Get-ChaveExame $e.data_exame $e.atendimento $e.exame; Data = $d; Atendimento = ([string]$e.atendimento).Trim()
    Exame = ([string]$e.exame).Trim(); Convenio = ([string]$e.convenio).Trim(); Comp = $cf; Previsto = $prev; PrevistoDoHistorico = $prevDoHist
    Situacao = $sit; DataPagAnterior = $(if ($e.PSObject.Properties.Name -contains 'data_pagamento') { $e.data_pagamento } else { '' }); Arquivo = $e._arquivo }
}
$todos = @($todos)
$alvo = @($todos | Where-Object { $_.Comp -eq $comp })
if ($alvo.Count -eq 0) { [void]$avisos.Add("Nenhum laudo de $($loc.local) na competência $(Format-Competencia $comp) no histórico.") }

# ---------- casamento ----------
$usados = @{}
$resultado = New-Object Collections.ArrayList
$semLaudo = New-Object Collections.ArrayList
$naoCasados = New-Object Collections.ArrayList
foreach ($l in $dem) {
  $at = Get-Chave $l.atendimento; $ex = Get-Chave $l.exame; $dd = ConvertTo-Data $l.data_exame
  $pac = ([string]$l.paciente).Trim(); $porIniciais = $false
  if (-not $at -and $pac) { $at = Get-Chave (Get-Iniciais $pac); $porIniciais = $true }
  $livres = @($todos | Where-Object { -not $usados.ContainsKey($_.Chave) })
  $cand = @()
  if ($at) {
    $cand = @($livres | Where-Object { (Get-Chave $_.Atendimento) -eq $at })
    if ($cand.Count -gt 1 -and $ex) { $c2 = @($cand | Where-Object { (Get-Chave $_.Exame) -eq $ex }); if ($c2.Count) { $cand = $c2 } }
    if ($cand.Count -gt 1 -and $dd) { $c2 = @($cand | Where-Object { $_.Data -eq $dd }); if ($c2.Count) { $cand = $c2 } }
    if ($porIniciais) { $cand = @($cand | Where-Object { (-not $dd -or $_.Data -eq $dd) -and (-not $ex -or (Get-Chave $_.Exame) -eq $ex) }) }
    # iniciais não bateram: só cai para data + exame em laudos cujo atendimento é número (não iniciais), senão é outro paciente
    if ($porIniciais -and $cand.Count -eq 0 -and $dd -and $ex) { $cand = @($livres | Where-Object { $_.Data -eq $dd -and (Get-Chave $_.Exame) -eq $ex -and $_.Atendimento -notmatch '^[A-Za-z]{2,8}$' }) }
  } elseif ($dd -and $ex) {
    $cand = @($livres | Where-Object { $_.Data -eq $dd -and (Get-Chave $_.Exame) -eq $ex })
  }
  if ($cand.Count -gt 1) { $c2 = @($cand | Where-Object { $_.Comp -eq $comp }); if ($c2.Count) { $cand = $c2 } }
  $pago = ConvertTo-Valor $l.valor_pago; if ($null -eq $pago) { $pago = [decimal]0 }
  $glos = ConvertTo-Valor $l.valor_glosado
  $motivo = (@(([string]$l.codigo_glosa).Trim(), ([string]$l.motivo_glosa).Trim()) | Where-Object { $_ }) -join ' — '
  $dataPag = ConvertTo-Data $l.data_pagamento; if (-not $dataPag) { $dataPag = $dataPagPadrao }
  $linhaDem = [pscustomobject]@{ Data = $dd; Atendimento = ([string]$l.atendimento).Trim(); Exame = ([string]$l.exame).Trim(); Convenio = ([string]$l.convenio).Trim(); Pago = $pago; Motivo = $motivo; Paciente = $pac }
  if ($cand.Count -eq 0) { [void]$semLaudo.Add($linhaDem); continue }
  if ($cand.Count -gt 1) { [void]$naoCasados.Add($linhaDem); continue }
  $h = $cand[0]; $usados[$h.Chave] = $true

  $obs = @()
  $temGlosa = ($null -ne $glos -and $glos -gt 0) -or [bool]$motivo
  if ($null -eq $h.Previsto) {
    $sit = if ($temGlosa) { 'glosado' } else { 'pago' }
    $obs += 'sem valor configurado para conferir'
    $dif = $null
  } else {
    $dif = $pago - $h.Previsto
    if ($dif -eq 0 -and -not ($null -ne $glos -and $glos -gt 0)) { $sit = 'pago' }
    elseif ($dif -lt 0 -and $temGlosa) { $sit = 'glosado'; $obs += $(if ($pago -eq 0) { 'glosa total' } else { 'glosa parcial' }) }
    elseif ($dif -lt 0) { $sit = 'pago a menor' }
    elseif ($dif -gt 0) { $sit = 'pago'; $obs += "pago acima do previsto ($(Format-Valor $dif))" }
    else { $sit = 'pago' }
  }
  if ($h.Comp -ne $comp) { $obs += "laudo da competência $(Format-Competencia $h.Comp)" }
  if ($h.Situacao -match '^pago' -and $h.DataPagAnterior) { $obs += "já constava como $($h.Situacao) em $($h.DataPagAnterior)" }
  [void]$resultado.Add([pscustomobject]@{ H = $h; Pago = $pago; Glosado = $glos; Motivo = $motivo; Situacao = $sit; Diferenca = $dif; DataPag = $dataPag; Obs = ($obs -join '; '); Paciente = $pac })
}

# não pagos: laudos da competência fora do demonstrativo que ainda esperavam pagamento
$naoPagos = @($alvo | Where-Object { -not $usados.ContainsKey($_.Chave) -and (@('', 'aguardando', 'nao pago') -contains (Get-Chave $_.Situacao)) })

# ---------- totais ----------
function Get-Soma($itens, [scriptblock]$campo) { $s = [decimal]0; foreach ($i in $itens) { $v = & $campo $i; if ($null -ne $v) { $s += [decimal]$v } }; $s }
$previstoTotal = Get-Soma $alvo { param($x) $x.Previsto }
$pagoCasado = Get-Soma $resultado { param($x) $x.Pago }
$pagoSemLaudo = Get-Soma $semLaudo { param($x) $x.Pago }
$pagoNaoCasado = Get-Soma $naoCasados { param($x) $x.Pago }
$pagoTotal = $pagoCasado + $pagoSemLaudo + $pagoNaoCasado
$semValorAlvo = @($alvo | Where-Object { $null -eq $_.Previsto }).Count

# ---------- prazo de recurso ----------
$prazoDias = 0; $prazoRec = ''
if ([int]::TryParse(([string]$loc.prazo_recurso_dias).Trim(), [ref]$prazoDias) -and $prazoDias -gt 0) { $prazoRec = Format-Data $dataDem.AddDays($prazoDias) }
else { [void]$avisos.Add("Prazo de recurso de $($loc.local) não configurado: glosas lançadas sem prazo.") }

# ---------- arquivo de conferência ----------
$conf = New-Object Collections.ArrayList
foreach ($r in $resultado) {
  [void]$conf.Add([pscustomobject]@{ data_exame = Format-Data $r.H.Data; atendimento = $r.H.Atendimento; paciente = $r.Paciente; exame = $r.H.Exame; convenio = $r.H.Convenio
      valor_previsto = Format-ValorCsv $r.H.Previsto; valor_pago = Format-ValorCsv $r.Pago; diferenca = Format-ValorCsv $r.Diferenca
      situacao = $r.Situacao; motivo = $r.Motivo; observacao = $r.Obs })
}
foreach ($n in $naoPagos) {
  [void]$conf.Add([pscustomobject]@{ data_exame = Format-Data $n.Data; atendimento = $n.Atendimento; paciente = ''; exame = $n.Exame; convenio = $n.Convenio
      valor_previsto = Format-ValorCsv $n.Previsto; valor_pago = ''; diferenca = $(if ($null -ne $n.Previsto) { Format-ValorCsv (-$n.Previsto) } else { '' })
      situacao = 'não pago'; motivo = ''; observacao = 'está no histórico e não veio no demonstrativo' })
}
foreach ($s in $semLaudo) {
  [void]$conf.Add([pscustomobject]@{ data_exame = Format-Data $s.Data; atendimento = $s.Atendimento; paciente = $s.Paciente; exame = $s.Exame; convenio = $s.Convenio
      valor_previsto = ''; valor_pago = Format-ValorCsv $s.Pago; diferenca = ''; situacao = 'pago sem laudo no histórico'; motivo = $s.Motivo; observacao = 'veio no demonstrativo e não está no histórico' })
}
foreach ($s in $naoCasados) {
  [void]$conf.Add([pscustomobject]@{ data_exame = Format-Data $s.Data; atendimento = $s.Atendimento; paciente = $s.Paciente; exame = $s.Exame; convenio = $s.Convenio
      valor_previsto = ''; valor_pago = Format-ValorCsv $s.Pago; diferenca = ''; situacao = 'revisar'; motivo = $s.Motivo; observacao = 'mais de um laudo possível no histórico; não casei automaticamente' })
}

$arqConf = Join-Path $pasta ("conferencia-{0}.csv" -f $dataDem.ToString('yyyy-MM-dd'))
if (-not $Simular) {
  Write-Tabela $conf $arqConf @('data_exame','atendimento','paciente','exame','convenio','valor_previsto','valor_pago','diferenca','situacao','motivo','observacao')
  # relatório de conferência (PDF) — único lugar, junto com o CSV acima, onde o nome do paciente aparece
  $semPrev = ($alvo.Count -gt 0 -and $semValorAlvo -eq $alvo.Count)
  $cfgF = Get-ConfigFaturamento; $medico = if ($cfgF['assinatura']) { $cfgF['assinatura'] } else { 'NOME_DO_PROFISSIONAL' }
  $corSit = @{ 'pago' = ''; 'pago a menor' = 'am'; 'glosado' = 'vm'; 'não pago' = 'vm'; 'pago sem laudo no histórico' = 'az'; 'revisar' = 'am' }
  $linhasH = foreach ($c in $conf) { "<tr class='$($corSit[$c.situacao])'><td>$($c.data_exame)</td><td>$(ConvertTo-Html $c.atendimento)</td><td>$(ConvertTo-Html $c.paciente)</td><td>$(ConvertTo-Html $c.exame)</td><td>$(ConvertTo-Html $c.convenio)</td><td class='v'>$(Format-Valor (ConvertTo-Valor $c.valor_previsto))</td><td class='v'>$(if ($c.valor_pago) { Format-Valor (ConvertTo-Valor $c.valor_pago) } else { '—' })</td><td class='v'>$(if ($c.diferenca) { Format-Valor (ConvertTo-Valor $c.diferenca) } else { '—' })</td><td>$(ConvertTo-Html $c.situacao)</td><td>$(ConvertTo-Html ((@($c.motivo, $c.observacao) | Where-Object { $_ }) -join ' · '))</td></tr>" }
  $htmlC = @"
<!doctype html><html lang="pt-BR"><head><meta charset="utf-8"><title>Conferência de pagamento</title><style>
@page { size: A4 landscape; margin: 12mm; } body { font-family: Arial, sans-serif; font-size: 9pt; color: #111; }
h1 { font-size: 14pt; margin: 0 0 2mm; } .meta { color: #333; margin-bottom: 3mm; line-height: 1.5; }
.obs { border: 2px solid #b8860b; background: #fff8e1; padding: 6px 8px; margin: 3mm 0; font-weight: bold; }
.res { margin: 2mm 0 4mm; } .res span { display: inline-block; margin-right: 14px; }
table { width: 100%; border-collapse: collapse; } th, td { border: 1px solid #bbb; padding: 3px 4px; text-align: left; vertical-align: top; }
th { background: #eee; } .v { text-align: right; white-space: nowrap; } tr.am td { background: #fff3b0; } tr.vm td { background: #fde2e2; } tr.az td { background: #e3eefc; }
</style></head><body>
<h1>Conferência de pagamento — $(ConvertTo-Html $loc.local) — competência $(Format-Competencia $comp)</h1>
<div class="meta"><b>$(ConvertTo-Html $medico)</b> · relatório do local de $(Format-Data $dataDem) · conferido em $(Get-Date -Format 'dd/MM/yyyy')</div>
$(if ($Observacao) { "<div class='obs'>Observação: $(ConvertTo-Html $Observacao)</div>" })
<div class="res"><span>Previsto: <b>$(if ($semPrev) { 'sem valor' } else { Format-Valor $previstoTotal })</b></span><span>Pago no relatório: <b>$(Format-Valor $pagoTotal)</b></span><span>Diferença: <b>$(if ($semPrev) { '—' } else { Format-Valor ($pagoTotal - $previstoTotal) })</b></span><span>Pagos: $(@($resultado | Where-Object Situacao -eq 'pago').Count)</span><span>A menor: $(@($resultado | Where-Object Situacao -eq 'pago a menor').Count)</span><span>Glosados: $(@($resultado | Where-Object Situacao -eq 'glosado').Count)</span><span>Não pagos: $($naoPagos.Count)</span><span>Pagos sem registro: $($semLaudo.Count)</span></div>
<table><tr><th>Data</th><th>Atendimento</th><th>Paciente</th><th>Exame</th><th>Convênio</th><th class="v">Previsto</th><th class="v">Pago</th><th class="v">Diferença</th><th>Situação</th><th>Motivo / observação</th></tr>
$($linhasH -join "`n")
</table></body></html>
"@
  $arqHtmlC = [IO.Path]::ChangeExtension($arqConf, '.html')
  [IO.File]::WriteAllText($arqHtmlC, $htmlC, $script:Utf8B)
  $arqPdfC = [IO.Path]::ChangeExtension($arqConf, '.pdf')
  Convert-HtmlParaPdf $arqHtmlC $arqPdfC; Remove-Item -LiteralPath $arqHtmlC -Force

  # envios.csv (só colunas de faturamento)
  $alter = New-Object Collections.ArrayList
  foreach ($r in $resultado) {
    $campos = @{ valor_pago = Format-ValorCsv $r.Pago; data_pagamento = Format-Data $r.DataPag; situacao_pagamento = $r.Situacao; motivo_glosa = $r.Motivo; competencia_faturamento = $r.H.Comp }
    if (-not $r.H.PrevistoDoHistorico -and $null -ne $r.H.Previsto) { $campos.valor_previsto = Format-ValorCsv $r.H.Previsto }
    [void]$alter.Add(@{ Arquivo = $r.H.Arquivo; Chave = $r.H.Chave; Local = $loc; Campos = $campos })
  }
  foreach ($n in $naoPagos) {
    $campos = @{ situacao_pagamento = 'não pago'; competencia_faturamento = $n.Comp }
    if (-not $n.PrevistoDoHistorico -and $null -ne $n.Previsto) { $campos.valor_previsto = Format-ValorCsv $n.Previsto }
    [void]$alter.Add(@{ Arquivo = $n.Arquivo; Chave = $n.Chave; Local = $loc; Campos = $campos })
  }
  if ($alter.Count) { Update-EnviosFaturamento $alter }

  # glosas.csv (glosas e pagos a menor), por competência do laudo; atualiza a linha se já existir e ainda estiver "a recorrer"
  foreach ($g in (@($resultado | Where-Object { $_.Situacao -in @('glosado', 'pago a menor') }) | Group-Object { $_.H.Comp })) {
    $arqG = Join-Path (Get-PastaHistorico $g.Name) 'glosas.csv'
    $lista = New-Object Collections.ArrayList; foreach ($x in (Read-Tabela $arqG)) { [void]$lista.Add($x) }
    foreach ($r in $g.Group) {
      $k = Get-ChaveExame (Format-Data $r.H.Data) $r.H.Atendimento $r.H.Exame
      $existe = $lista | Where-Object { (Get-ChaveExame $_.data_exame $_.atendimento $_.exame) -eq $k -and (Test-MesmoLocal $loc $_.local) } | Select-Object -First 1
      if ($existe -and (Get-Chave $existe.situacao_recurso) -ne 'a recorrer') { continue }
      $vg = if ($null -ne $r.Glosado -and $r.Glosado -gt 0) { $r.Glosado } elseif ($null -ne $r.Diferenca) { -$r.Diferenca } else { $null }
      $mot = if ($r.Motivo) { $r.Motivo } else { 'Pago a menor — sem motivo no demonstrativo' }
      $obsG = @(); if ($r.Situacao -eq 'pago a menor') { $obsG += 'pago a menor' }; if (-not $prazoRec) { $obsG += 'prazo de recurso não configurado' }
      $obsG += "demonstrativo de $(Format-Data $dataDem)"
      $nova = [pscustomobject]@{ data_exame = Format-Data $r.H.Data; atendimento = $r.H.Atendimento; local = $loc.local; exame = $r.H.Exame; convenio = $r.H.Convenio
        valor_previsto = Format-ValorCsv $r.H.Previsto; valor_pago = Format-ValorCsv $r.Pago; valor_glosado = Format-ValorCsv $vg
        codigo_motivo_glosa = $mot; prazo_recurso = $prazoRec; situacao_recurso = 'a recorrer'; observacao = ($obsG -join '; ') }
      if ($existe) { [void]$lista.Remove($existe) }
      [void]$lista.Add($nova)
    }
    Write-Tabela $lista $arqG $script:ColunasGlosas
  }
}

# ---------- resumo ----------
$conta = { param($s) @($resultado | Where-Object Situacao -eq $s).Count }
[ordered]@{
  local = $loc.local; competencia = $comp; demonstrativo_de = Format-Data $dataDem; simulacao = [bool]$Simular
  previsto = Format-Valor $previstoTotal; pago = Format-Valor $pagoTotal; diferenca = Format-Valor ($pagoTotal - $previstoTotal)
  laudos_na_competencia = $alvo.Count; sem_valor_previsto = $semValorAlvo
  pagos = (& $conta 'pago'); pagos_a_menor = (& $conta 'pago a menor'); glosados = (& $conta 'glosado')
  nao_pagos = $naoPagos.Count; pagos_sem_laudo = $semLaudo.Count; revisar = $naoCasados.Count
  pago_sem_laudo_valor = Format-Valor $pagoSemLaudo
  avisos = @($avisos); observacao = $Observacao; conferencia = $(if ($Simular) { '' } else { $arqConf }); relatorio_pdf = $(if ($Simular) { '' } else { [IO.Path]::ChangeExtension($arqConf, '.pdf') })
} | ConvertTo-Json -Depth 4
