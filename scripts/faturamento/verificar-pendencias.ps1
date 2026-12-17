<#
  Lembretes do faturamento ao abrir a pasta. Uso: .\verificar-pendencias.ps1 [-Data dd/MM/aaaa]
  Verifica: configuração faltando; pagamento atrasado (prazo após o fechamento sem demonstrativo conferido);
  glosas "a recorrer" com prazo nos próximos 5 dias ou vencido; laudos "não pago" há mais de X dias.
#>
param([string]$Data = '')
. (Join-Path $PSScriptRoot 'lib.ps1')
$hoje = ConvertTo-Data $Data; if (-not $hoje) { $hoje = (Get-Date).Date }
$cfg = Get-ConfigFaturamento
$locais = @(Get-Locais | Where-Object { (Get-Chave $_.ativo) -ne 'nao' })   # locais com ativo = "não" (atendimento encerrado) não geram lembretes

function Get-Int($s) { $n = 0; if ([int]::TryParse(([string]$s).Trim(), [ref]$n)) { $n } else { $null } }
function Get-DataFechamento([string]$comp, $local) {
  $ini = [datetime]::ParseExact("$comp-01", 'yyyy-MM-dd', $script:Inv)
  $dia = Get-DiaFechamento $local; $ult = [datetime]::DaysInMonth($ini.Year, $ini.Month)
  $ini.AddDays([Math]::Min($(if ($dia) { $dia } else { $ult }), $ult) - 1)
}

# 1. configuração
$faltaCfg = New-Object Collections.ArrayList
foreach ($l in $locais) {
  if ($l.PSObject.Properties.Name -contains 'faturado_por' -and $l.faturado_por) { continue }   # faturado junto com outro local (ex.: um convênio faturado por outro local)
  $f = @()
  if (-not $l.email_faturamento) { $f += 'e-mail' }
  if (-not $l.dia_fechamento) { $f += 'fechamento' }
  if (-not $l.prazo_pagamento_dias) { $f += 'prazo de pagamento' }
  if (-not $l.prazo_recurso_dias) { $f += 'prazo de recurso' }
  if (-not $l.formato_relatorio) { $f += 'formato' }
  if (-not @(Get-Valores | Where-Object { Test-MesmoLocal $l $_.local }).Count) { $f += 'valores' }
  if ($f.Count) { [void]$faltaCfg.Add([ordered]@{ local = $l.local; falta = ($f -join ', ') }) }
}
$diasX = Get-Int $cfg['dias_alerta_nao_pago']

# 2. pagamentos atrasados
$atrasados = New-Object Collections.ArrayList
foreach ($l in $locais) {
  $prazo = Get-Int $l.prazo_pagamento_dias
  $base = Join-Path $script:Raiz ("faturamento\" + (Get-NomePasta $l))
  if (-not (Test-Path -LiteralPath $base)) { continue }
  foreach ($p in (Get-ChildItem -LiteralPath $base -Directory | Where-Object { $_.Name -match '^\d{4}-\d{2}$' })) {
    if (-not (Test-Path -LiteralPath (Join-Path $p.FullName 'enviados.csv'))) { continue }
    if (@(Get-ChildItem -LiteralPath $p.FullName -Filter 'conferencia-*.csv').Count) { continue }
    if ($null -eq $prazo) { continue }
    $venc = (Get-DataFechamento $p.Name $l).AddDays($prazo)
    if ($hoje -gt $venc) { [void]$atrasados.Add([ordered]@{ local = $l.local; competencia = $p.Name; vencido_em = Format-Data $venc; dias = ($hoje - $venc).Days }) }
  }
}

# 3. glosas com prazo vencendo
$glosas = New-Object Collections.ArrayList
$hist = Join-Path $script:Raiz 'historico'
if (Test-Path $hist) {
  foreach ($f in (Get-ChildItem $hist -Directory)) {
    foreach ($g in (Read-Tabela (Join-Path $f.FullName 'glosas.csv'))) {
      if ((Get-Chave $g.situacao_recurso) -ne 'a recorrer') { continue }
      $pz = ConvertTo-Data $g.prazo_recurso
      if (-not $pz) { continue }
      $dias = ($pz - $hoje).Days
      if ($dias -le 5) { [void]$glosas.Add([ordered]@{ local = $g.local; data_exame = $g.data_exame; atendimento = $g.atendimento; exame = $g.exame
            valor_glosado = Format-Valor (ConvertTo-Valor $g.valor_glosado); prazo = $g.prazo_recurso; dias = $dias }) }
    }
  }
}

# 4. não pagos há mais de X dias (conta a partir do vencimento do pagamento; sem prazo, a partir do fechamento)
$naoPagos = New-Object Collections.ArrayList
if ($diasX) {
  foreach ($e in (Get-Envios)) {
    if ($e.PSObject.Properties.Name -notcontains 'situacao_pagamento' -or (Get-Chave $e.situacao_pagamento) -ne 'nao pago') { continue }
    $l = $locais | Where-Object { Test-MesmoLocal $_ $e.local } | Select-Object -First 1
    if (-not $l -or -not $e.competencia_faturamento) { continue }
    $ref = Get-DataFechamento $e.competencia_faturamento $l
    $pp = Get-Int $l.prazo_pagamento_dias; if ($null -ne $pp) { $ref = $ref.AddDays($pp) }
    $dias = ($hoje - $ref).Days
    if ($dias -gt $diasX) { [void]$naoPagos.Add([ordered]@{ local = $l.local; data_exame = $e.data_exame; atendimento = $e.atendimento; exame = $e.exame
          valor = Format-Valor (ConvertTo-Valor $e.valor_previsto); dias = $dias }) }
  }
}

# 6. atendimentos marcados "A RECEBER EM dd/mm/aaaa" na agenda que ainda não foram recebidos
$aReceber = New-Object Collections.ArrayList
foreach ($ag in (Read-Tabela (Join-Path $script:Raiz 'consultorio\agenda.csv'))) {
  if ((Get-Chave $ag.recebido) -eq 'sim') { continue }
  if ($ag.observacao -match 'A RECEBER EM (\d{2}/\d{2}/\d{4})') {
    $dv = ConvertTo-Data $matches[1]
    if ($dv -and $dv -le $hoje) { [void]$aReceber.Add([ordered]@{ data = $ag.data; hora = $ag.hora; local = $ag.local; tipo = $ag.tipo; identificacao = $ag.identificacao; previsto_para = $matches[1] }) }
  }
}
# 5. lista de laudos enviados do mês anterior ainda não registrada (laudos feitos no chat)
$mesAnt = $hoje.AddMonths(-1).ToString('yyyy-MM')
$semLista = -not (Test-Path -LiteralPath (Join-Path (Get-PastaHistorico $mesAnt) 'envios.csv'))

# linha-resumo
$partes = @()
if ($aReceber.Count) { $partes += "$($aReceber.Count) atendimento(s) com pagamento combinado para até hoje e ainda não recebido(s)" }
if ($semLista) { $partes += "lista de laudos enviados de $(Format-Competencia $mesAnt) ainda não registrada" }
$gV = @($glosas | Where-Object { $_.dias -lt 0 }).Count; $gP = $glosas.Count - $gV
if ($gP) { $partes += "$gP glosa(s) com prazo de recurso em até 5 dias" }
if ($gV) { $partes += "$gV glosa(s) com prazo de recurso vencido" }
if ($atrasados.Count) { $partes += "$($atrasados.Count) pagamento(s) atrasado(s) sem demonstrativo" }
if ($naoPagos.Count) { $partes += "$($naoPagos.Count) laudo(s) não pago(s) há mais de $diasX dias" }
if ($faltaCfg.Count) { $partes += "configuração incompleta em $($faltaCfg.Count) local(is)" }
if (-not $diasX) { $partes += 'falta definir os dias do alerta de não pago' }
[ordered]@{
  hoje = Format-Data $hoje; lista_envios_pendente = $(if ($semLista) { $mesAnt } else { '' })
  resumo = $(if ($partes.Count) { 'Faturamento: ' + ($partes -join '; ') + '.' } else { '' })
  a_receber = @($aReceber); glosas_vencendo = @($glosas); pagamentos_atrasados = @($atrasados); nao_pagos = @($naoPagos); configuracao = @($faltaCfg)
} | ConvertTo-Json -Depth 4
