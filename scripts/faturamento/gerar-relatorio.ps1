<#
  Gera o relatório de faturamento de um local/competência.
  Uso:
    .\gerar-relatorio.ps1 -Local "Local A" -Competencia 2026-11 -SoConferir   # só confere pendências e mostra o resumo
    .\gerar-relatorio.ps1 -Local "Local A" -Competencia 2026-11               # gera relatorio-faturamento.pdf/.xlsx
    .\gerar-relatorio.ps1 -Local "Local A" -Competencia 2026-11 -Motivo "..." # competência já enviada: gera relatório complementar
    .\gerar-relatorio.ps1 ... -Nomes <csv temporário>                     # inclui a coluna Paciente no relatório
  -Nomes: CSV ';' data_exame;atendimento;exame;paciente, montado pelo Claude na hora (do arquivo do laudo,
  da agenda ou do relatório do local) e apagado depois. O nome só vai para o relatório (PDF/planilha);
  histórico, JSON e tabelas continuam sem nome (regra da Central). Nunca estima valor.
#>
param(
  [Parameter(Mandatory)] [string]$Local,
  [Parameter(Mandatory)] [string]$Competencia,
  [string]$Motivo = '',
  [string]$Nomes = '',
  [switch]$SoConferir
)
. (Join-Path $PSScriptRoot 'lib.ps1')

$loc = Find-Local $Local
if (-not $loc) { throw "Local '$Local' não está em config/locais.csv." }
$comp = ConvertTo-Competencia $Competencia
$cfg = Get-ConfigFaturamento
$valores = Get-Valores
$pasta = Get-PastaFaturamento $loc $comp
$avisos = New-Object Collections.ArrayList
$mapaNomes = @{}
if ($Nomes) { foreach ($n in (Read-Tabela $Nomes)) { if ($n.paciente) { $mapaNomes[(Get-ChaveExame $n.data_exame $n.atendimento $n.exame)] = ([string]$n.paciente).Trim() } } }
$comNome = $mapaNomes.Count -gt 0

# ---------- 1. laudos do local nesta competência ----------
$linhas = New-Object Collections.ArrayList
$semData = 0
$semFechamento = $false
foreach ($e in (Get-Envios)) {
  if (-not (Test-MesmoLocal $loc $e.local)) { continue }
  $d = ConvertTo-Data $e.data_exame
  if (-not $d) { $semData++; continue }
  $c = Get-Competencia $d $loc
  if ($c.SemFechamento) { $semFechamento = $true }
  if ($c.Competencia -ne $comp) { continue }
  $tipo = if ((Get-Chave $e.tipo_atendimento) -like 'interna*') { 'Internação' } else { 'Ambulatorial' }
  [void]$linhas.Add([pscustomobject]@{
      Chave       = Get-ChaveExame $e.data_exame $e.atendimento $e.exame $e.retificacao
      Data        = $d
      Atendimento = ([string]$e.atendimento).Trim()
      Exame       = ([string]$e.exame).Trim()
      Convenio    = if ([string]::IsNullOrWhiteSpace($e.convenio)) { '(não informado)' } else { ([string]$e.convenio).Trim() }
      Tipo        = $tipo
      Valor       = Find-Valor $valores $loc $tipo $e.convenio $e.exame $d
      Retificacao = Test-Sim $e.retificacao
      Enviado     = -not [string]::IsNullOrWhiteSpace($e.data_envio)
      Arquivo     = $e._arquivo
      Paciente    = $mapaNomes[(Get-ChaveExame $e.data_exame $e.atendimento $e.exame)]
    })
}
if ($semFechamento) { [void]$avisos.Add("Dia de fechamento de $($loc.local) não configurado: usei o mês do exame.") }
if ($semData -gt 0) { [void]$avisos.Add("$semData linha(s) do histórico de $($loc.local) com data do exame inválida ficaram de fora.") }

# ---------- 2. pendências de envio de laudos ----------
$pend = [ordered]@{ sem_data_envio = @($linhas | Where-Object { -not $_.Enviado }).Count; a_assinar = $null; assinados_nao_enviados = $null }
if ($loc.PSObject.Properties.Name -contains 'pasta_laudos' -and $loc.pasta_laudos) {
  $pl = Join-Path (Split-Path $script:Raiz) $loc.pasta_laudos
  if (Test-Path -LiteralPath $pl) {
    $conta = { param($padrao) $n = 0; foreach ($sd in (Get-ChildItem -LiteralPath $pl -Directory | Where-Object { $_.Name -like $padrao })) {
        $n += @(Get-ChildItem -LiteralPath $sd.FullName -File | Where-Object { $_.Name -ne 'desktop.ini' }).Count }; $n }
    $pend.a_assinar = & $conta '*a assinar*'
    $pend.assinados_nao_enviados = & $conta '*assinados*'
  } else { [void]$avisos.Add("Pasta de laudos não encontrada: $pl") }
} else { [void]$avisos.Add("Pasta de laudos de $($loc.local) não configurada (coluna pasta_laudos).") }

# ---------- 3. já enviado? (competência fechada -> complementar) ----------
$arqEnviados = Join-Path $pasta 'enviados.csv'
$jaEnviados = Read-Tabela $arqEnviados
$complementar = $jaEnviados.Count -gt 0
$novos = @(); $correcoes = @()
if ($complementar) {
  $mapa = @{}; foreach ($j in $jaEnviados) { $mapa[$j.chave] = $j }
  $novos = @($linhas | Where-Object { -not $mapa.ContainsKey($_.Chave) })
  foreach ($l in $linhas) {
    if (-not $mapa.ContainsKey($l.Chave)) { continue }
    $antes = ConvertTo-Valor $mapa[$l.Chave].valor
    if ($antes -ne $l.Valor -and $null -ne $l.Valor) {
      $dif = if ($null -eq $antes) { $l.Valor } else { $l.Valor - $antes }
      $correcoes += [pscustomobject]@{ Linha = $l; Antes = $antes; Diferenca = $dif }
    }
  }
  $n = @($jaEnviados | Where-Object { $_.relatorio -like 'relatorio-complementar-*' } | Select-Object -ExpandProperty relatorio -Unique).Count + 1
  $nomeBase = "relatorio-complementar-$n"
} else {
  $novos = @($linhas)
  $nomeBase = 'relatorio-faturamento'
}

$principais = @($novos | Where-Object { -not $_.Retificacao } | Sort-Object Convenio, Data, Atendimento)
$retif = @($novos | Where-Object { $_.Retificacao } | Sort-Object Data, Atendimento)
$semValor = @($principais | Where-Object { $null -eq $_.Valor })
$porConvenio = foreach ($g in ($principais | Group-Object Convenio | Sort-Object Name)) {
  $com = @($g.Group | Where-Object { $null -ne $_.Valor })
  [pscustomobject]@{ Convenio = $g.Name; Quantidade = $g.Count; SemValor = $g.Count - $com.Count
    Total = $(if ($com.Count) { [decimal](($com | Measure-Object Valor -Sum).Sum) } else { $null }) }
}
$porConvenio = @($porConvenio)
$comTotal = @($porConvenio | Where-Object { $null -ne $_.Total })
$totalGeral = if ($comTotal.Count) { [decimal](($comTotal | Measure-Object Total -Sum).Sum) } else { $null }
$totalCorr = [decimal]((@($correcoes) | Measure-Object Diferenca -Sum).Sum + 0)

$formato = Get-Chave $loc.formato_relatorio
if (-not $formato) { [void]$avisos.Add("Formato do relatório de $($loc.local) não configurado: o relatório sai em PDF e planilha."); $formato = 'os dois' }
$querPdf = $formato -match 'pdf|dois|ambos'
$querXlsx = $formato -match 'planilha|xls|excel|dois|ambos'

$resumo = [ordered]@{
  local = $loc.local; codigo = $loc.codigo; competencia = $comp; modo = $loc.modo
  tipo = if ($complementar) { 'complementar' } else { 'inicial' }
  laudos = $principais.Count; retificacoes = $retif.Count; sem_valor = $semValor.Count
  total = Format-Valor $totalGeral
  por_convenio = @($porConvenio | ForEach-Object { [ordered]@{ convenio = $_.Convenio; quantidade = $_.Quantidade; sem_valor = $_.SemValor; total = Format-Valor $_.Total } })
  correcoes = @($correcoes).Count; total_correcoes = Format-Valor $totalCorr
  pendencias = $pend; avisos = @($avisos); arquivos = @()
}

if ($SoConferir -or ($complementar -and $novos.Count -eq 0 -and @($correcoes).Count -eq 0)) {
  if ($complementar -and $novos.Count -eq 0 -and @($correcoes).Count -eq 0) { $resumo.avisos += 'Competência já enviada e não há nada novo para relatório complementar.' }
  $resumo | ConvertTo-Json -Depth 5
  return
}
if ($complementar -and -not $Motivo) { throw 'Competência já enviada: informe -Motivo para gerar o relatório complementar.' }

# ---------- 4. HTML -> PDF ----------
New-Item -ItemType Directory -Force -Path $pasta | Out-Null
$per = Get-Periodo $comp $loc
$titulo = if ($complementar) { "Relatório complementar nº $($nomeBase.Split('-')[-1])" } else { 'Relação de laudos para faturamento' }
$medico = if ($cfg['assinatura']) { $cfg['assinatura'] } else { 'NOME_DO_PROFISSIONAL' }
$sb = New-Object Text.StringBuilder
function Add-Html([string]$s) { [void]$sb.AppendLine($s) }
function Get-LinhaHtml($l) {
  $cls = if ($null -eq $l.Valor) { ' class="sv"' } else { '' }
  $tp = if ($l.Tipo -eq 'Internação') { 'Internação' } else { '' }
  "<tr$cls><td>$(Format-Data $l.Data)</td><td>$(ConvertTo-Html $l.Atendimento)</td>$(if ($comNome) { "<td>$(ConvertTo-Html $l.Paciente)</td>" })<td>$(ConvertTo-Html $l.Exame)</td><td>$(ConvertTo-Html $l.Convenio)</td><td>$tp</td><td class='v'>$(Format-Valor $l.Valor)</td></tr>"
}
$cab = '<tr><th>Data do exame</th><th>Nº atendimento</th>' + $(if ($comNome) { '<th>Paciente</th>' }) + '<th>Exame</th><th>Convênio / particular</th><th>Setor</th><th class="v">Valor</th></tr>'
Add-Html @"
<!doctype html><html lang="pt-BR"><head><meta charset="utf-8"><title>$titulo</title><style>
@page { size: A4; margin: 14mm 12mm; }
body { font-family: Arial, Helvetica, sans-serif; font-size: 10pt; color: #111; }
h1 { font-size: 14pt; margin: 0 0 2mm; } h2 { font-size: 11pt; margin: 6mm 0 2mm; border-bottom: 1px solid #999; }
.meta { color: #333; margin-bottom: 4mm; line-height: 1.5; }
table { width: 100%; border-collapse: collapse; } th, td { border: 1px solid #bbb; padding: 3px 5px; text-align: left; }
th { background: #eee; } .v { text-align: right; white-space: nowrap; } .sub td { background: #f6f6f6; font-weight: bold; }
.tot td { background: #e2e2e2; font-weight: bold; font-size: 11pt; } tr.sv td { background: #fff3b0; }
.nota { font-size: 9pt; color: #444; margin-top: 2mm; } .rodape { margin-top: 8mm; font-size: 9pt; color: #555; }
</style></head><body>
<h1>$titulo</h1>
<div class="meta"><b>$(ConvertTo-Html $medico)</b> · Ecocardiografia<br>
Local: <b>$(ConvertTo-Html $loc.local)</b> · Competência: <b>$(Format-Competencia $comp)</b> · Exames de $(Format-Data $per.Inicio) a $(Format-Data $per.Fim)<br>
Emitido em $(Get-Date -Format 'dd/MM/yyyy')</div>
"@
if ($complementar) { Add-Html "<p><b>Motivo:</b> $(ConvertTo-Html $Motivo)</p>" }

if ($principais.Count -gt 0) {
  Add-Html ('<h2>' + $(if ($complementar) { 'Laudos não incluídos no relatório anterior' } else { 'Laudos da competência' }) + '</h2><table>' + $cab)
  foreach ($g in ($principais | Group-Object Convenio | Sort-Object Name)) {
    foreach ($l in $g.Group) { Add-Html (Get-LinhaHtml $l) }
    $pc = $porConvenio | Where-Object Convenio -eq $g.Name
    $sv = if ($pc.SemValor) { " ($($pc.SemValor) sem valor)" } else { '' }
    Add-Html "<tr class='sub'><td colspan='$(5 + [int]$comNome)'>Total $(ConvertTo-Html $g.Name) — $($pc.Quantidade) laudo(s)$sv</td><td class='v'>$(Format-Valor $pc.Total)</td></tr>"
  }
  Add-Html "<tr class='tot'><td colspan='$(5 + [int]$comNome)'>Total geral — $($principais.Count) laudo(s)</td><td class='v'>$(Format-Valor $totalGeral)</td></tr></table>"
  if ($semValor.Count -gt 0) { Add-Html "<p class='nota'>Linhas destacadas: $($semValor.Count) laudo(s) sem valor configurado, não somados ao total.</p>" }
}

if (@($correcoes).Count -gt 0) {
  Add-Html '<h2>Correções de valor de laudos já enviados</h2><table><tr><th>Data do exame</th><th>Nº atendimento</th><th>Exame</th><th>Convênio</th><th class="v">Valor enviado</th><th class="v">Valor correto</th><th class="v">Diferença</th></tr>'
  foreach ($c in $correcoes) {
    $l = $c.Linha
    Add-Html "<tr><td>$(Format-Data $l.Data)</td><td>$(ConvertTo-Html $l.Atendimento)</td><td>$(ConvertTo-Html $l.Exame)</td><td>$(ConvertTo-Html $l.Convenio)</td><td class='v'>$(Format-Valor $c.Antes)</td><td class='v'>$(Format-Valor $l.Valor)</td><td class='v'>$(Format-Valor $c.Diferenca)</td></tr>"
  }
  Add-Html "<tr class='tot'><td colspan='6'>Total das correções</td><td class='v'>$(Format-Valor $totalCorr)</td></tr></table>"
}

if ($retif.Count -gt 0) {
  Add-Html "<h2>Retificações (não somadas — o exame original já consta)</h2><table>$cab"
  foreach ($l in $retif) { Add-Html (Get-LinhaHtml $l) }
  Add-Html '</table>'
}
Add-Html "<div class='rodape'>$(if ($comNome) { 'Exames identificados por data, número do atendimento, paciente e exame.' } else { 'Exames identificados por data, número do atendimento e exame.' }) $(ConvertTo-Html $medico).</div></body></html>"

$arqHtml = Join-Path $pasta "$nomeBase.html"
[IO.File]::WriteAllText($arqHtml, $sb.ToString(), $script:Utf8B)
if ($querPdf) { $pdf = Join-Path $pasta "$nomeBase.pdf"; Convert-HtmlParaPdf $arqHtml $pdf; $resumo.arquivos += $pdf }

# ---------- 5. planilha ----------
if ($querXlsx) {
  $secoes = New-Object Collections.ArrayList
  $hdr = @(@('Data do exame', 'Nº atendimento') + $(if ($comNome) { @('Paciente') } else { @() }) + @('Exame', 'Convênio / particular', 'Setor', 'Valor'))
  $toRow = { param($l) , @(@((Format-Data $l.Data), $l.Atendimento) + $(if ($comNome) { @([string]$l.Paciente) } else { @() }) + @($l.Exame, $l.Convenio, $(if ($l.Tipo -eq 'Internação') { 'Internação' } else { '' }), $(if ($null -eq $l.Valor) { 'sem valor' } else { [decimal]$l.Valor }))) }
  if ($principais.Count -gt 0) {
    $rows = New-Object Collections.ArrayList
    foreach ($l in $principais) { [void]$rows.Add((& $toRow $l)) }
    [void]$secoes.Add(@{ Titulo = 'Laudos'; Cabecalho = $hdr; Linhas = $rows })
    $rt = New-Object Collections.ArrayList
    $vazioNome = if ($comNome) { @('') } else { @() }
    foreach ($pc in $porConvenio) { [void]$rt.Add(@(@("Total $($pc.Convenio)", "$($pc.Quantidade) laudo(s)", $(if ($pc.SemValor) { "$($pc.SemValor) sem valor" } else { '' }), '', '') + $vazioNome + @($(if ($null -eq $pc.Total) { 'sem valor' } else { [decimal]$pc.Total })))) }
    [void]$rt.Add(@(@('Total geral', "$($principais.Count) laudo(s)", $(if ($semValor.Count) { "$($semValor.Count) sem valor (não somados)" } else { '' }), '', '') + $vazioNome + @($(if ($null -eq $totalGeral) { 'sem valor' } else { [decimal]$totalGeral }))))
    [void]$secoes.Add(@{ Titulo = 'Totais por convênio'; Cabecalho = $null; Linhas = $rt })
  }
  if (@($correcoes).Count -gt 0) {
    $rc = New-Object Collections.ArrayList
    foreach ($c in $correcoes) { [void]$rc.Add(@((Format-Data $c.Linha.Data), $c.Linha.Atendimento, $c.Linha.Exame, $c.Linha.Convenio, $(if ($null -eq $c.Antes) { 'sem valor' } else { [decimal]$c.Antes }), [decimal]$c.Linha.Valor, [decimal]$c.Diferenca)) }
    [void]$rc.Add(@('Total das correções', '', '', '', '', '', [decimal]$totalCorr))
    [void]$secoes.Add(@{ Titulo = 'Correções de valor'; Cabecalho = @('Data do exame', 'Nº atendimento', 'Exame', 'Convênio', 'Valor enviado', 'Valor correto', 'Diferença'); Linhas = $rc })
  }
  if ($retif.Count -gt 0) {
    $rr = New-Object Collections.ArrayList
    foreach ($l in $retif) { [void]$rr.Add((& $toRow $l)) }
    [void]$secoes.Add(@{ Titulo = 'Retificações (não somadas)'; Cabecalho = $hdr; Linhas = $rr })
  }
  $xlsx = Join-Path $pasta "$nomeBase.xlsx"
  $tit = "$titulo — $($loc.local) — competência $(Format-Competencia $comp) — $medico"
  if ($complementar) { $tit += " — Motivo: $Motivo" }
  Write-Planilha $xlsx $tit $secoes
  $resumo.arquivos += $xlsx
}

# ---------- 6. dados para o registro do envio ----------
$dados = [ordered]@{
  local = $loc.local; competencia = $comp; tipo = $resumo.tipo; nome = $nomeBase; motivo = $Motivo
  gerado_em = (Get-Date -Format 'yyyy-MM-dd HH:mm'); total = [string]$totalGeral; total_correcoes = [string]$totalCorr
  laudos = $principais.Count; retificacoes = $retif.Count; sem_valor = $semValor.Count; arquivos = $resumo.arquivos
  linhas = @(@($principais) + @($retif) | ForEach-Object { [ordered]@{ chave = $_.Chave; data_exame = Format-Data $_.Data; atendimento = $_.Atendimento
        exame = $_.Exame; convenio = $_.Convenio; tipo = $_.Tipo; valor = Format-ValorCsv $_.Valor; retificacao = $_.Retificacao; arquivo = $_.Arquivo } })
  correcoes = @(@($correcoes) | ForEach-Object { [ordered]@{ chave = $_.Linha.Chave; data_exame = Format-Data $_.Linha.Data; atendimento = $_.Linha.Atendimento
        exame = $_.Linha.Exame; convenio = $_.Linha.Convenio; valor_antes = Format-ValorCsv $_.Antes; valor = Format-ValorCsv $_.Linha.Valor; arquivo = $_.Linha.Arquivo } })
}
$arqDados = Join-Path $pasta "$nomeBase.json"
[IO.File]::WriteAllText($arqDados, ($dados | ConvertTo-Json -Depth 5), $script:Utf8B)
$resumo.dados = $arqDados
$resumo | ConvertTo-Json -Depth 5
