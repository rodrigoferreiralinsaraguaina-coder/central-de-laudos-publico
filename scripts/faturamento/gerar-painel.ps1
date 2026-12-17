<#
  Gera o painel financeiro (HTML que abre sem internet) em paineis/, só com os dados de historico/.
  Uso: .\gerar-painel.ps1 [-Competencia 2026-11]
  Nada é estimado: laudo sem valor previsto registrado aparece como "sem valor" e não entra nas somas.
#>
param([string]$Competencia = '')
. (Join-Path $PSScriptRoot 'lib.ps1')
$comp = if ($Competencia) { ConvertTo-Competencia $Competencia } else { '' }
$locais = @(Get-Locais)

function Get-Num($s) { $v = ConvertTo-Valor $s; if ($null -eq $v) { $null } else { [double]$v } }

# glosas por chave+local
$glosas = @{}
foreach ($g in (Get-Glosas)) {
  $l = $locais | Where-Object { Test-MesmoLocal $_ $g.local } | Select-Object -First 1
  $k = "$(if ($l) { $l.codigo } else { Get-Chave $g.local })|$(Get-ChaveExame $g.data_exame $g.atendimento $g.exame)"
  $rec = $null
  if ((Get-Chave $g.situacao_recurso) -eq 'revertido') {
    if ($g.observacao -match 'recuperado R\$\s*([\d\.,]+)') { $rec = Get-Num $matches[1] } else { $rec = Get-Num $g.valor_glosado }
  }
  $glosas[$k] = [ordered]@{ glosado = Get-Num $g.valor_glosado; motivo = [string]$g.codigo_motivo_glosa; recurso = [string]$g.situacao_recurso
    prazo = [string]$g.prazo_recurso; recuperado = $rec; competencia = $g._competencia }
}

# uma linha por laudo (sem retificações)
$linhas = New-Object Collections.ArrayList
foreach ($e in (Get-Envios)) {
  if (Test-Sim $e.retificacao) { continue }
  $l = $locais | Where-Object { Test-MesmoLocal $_ $e.local } | Select-Object -First 1
  $d = ConvertTo-Data $e.data_exame
  $has = { param($n) $e.PSObject.Properties.Name -contains $n }
  $cf = if ((& $has 'competencia_faturamento') -and $e.competencia_faturamento) { $e.competencia_faturamento } elseif ($d) { (Get-Competencia $d $l).Competencia } else { '' }
  $k = "$(if ($l) { $l.codigo } else { Get-Chave $e.local })|$(Get-ChaveExame $e.data_exame $e.atendimento $e.exame)"
  $g = $glosas[$k]
  [void]$linhas.Add([ordered]@{
      competencia = $cf; local = $(if ($l) { $l.local } else { [string]$e.local }); convenio = $(if ($e.convenio) { ([string]$e.convenio).Trim() } else { '(não informado)' })
      exame = [string]$e.exame; data = Format-Data $d; atendimento = [string]$e.atendimento
      previsto = $(if (& $has 'valor_previsto') { Get-Num $e.valor_previsto } else { $null })
      pago = $(if (& $has 'valor_pago') { Get-Num $e.valor_pago } else { $null })
      situacao = $(if ((& $has 'situacao_pagamento') -and $e.situacao_pagamento) { [string]$e.situacao_pagamento } else { '' })
      glosado = $(if ($g) { $g.glosado } else { $null }); motivo = $(if ($g) { $g.motivo } else { '' })
      recurso = $(if ($g) { $g.recurso } else { '' }); recuperado = $(if ($g) { $g.recuperado } else { $null })
    })
}

# pagamentos atrasados (prazo de pagamento após o fechamento, sem demonstrativo conferido)
$pend = & (Join-Path $PSScriptRoot 'verificar-pendencias.ps1') | ConvertFrom-Json
$dados = [ordered]@{
  gerado_em = (Get-Date -Format 'dd/MM/yyyy HH:mm'); competencia = $comp
  linhas = @($linhas); atrasados = @($pend.pagamentos_atrasados)
}
$json = (ConvertTo-Json -InputObject $dados -Depth 5 -Compress) -replace '</', '<\/'

$modelo = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'painel-modelo.html'), [Text.Encoding]::UTF8)
$html = $modelo.Replace('/*__DADOS__*/null', $json)
New-Item -ItemType Directory -Force -Path (Join-Path $script:Raiz 'paineis') | Out-Null
$nome = if ($comp) { "painel-financeiro-$comp.html" } else { 'painel-financeiro.html' }
$arq = Join-Path $script:Raiz "paineis\$nome"
[IO.File]::WriteAllText($arq, $html, $script:Utf8B)

# resumo (mesmas contas do painel) para o Claude dizer em três linhas
$sel = @($linhas | Where-Object { -not $comp -or $_.competencia -eq $comp })
$soma = { param($xs, $c) $s = 0.0; foreach ($x in $xs) { if ($null -ne $x[$c]) { $s += $x[$c] } }; [decimal]$s }
$prev = & $soma $sel 'previsto'; $pago = & $soma $sel 'pago'; $glos = & $soma $sel 'glosado'; $recup = & $soma $sel 'recuperado'
[ordered]@{
  arquivo = $arq; competencia = $(if ($comp) { $comp } else { 'todas' }); laudos = $sel.Count
  previsto = Format-Valor $prev; pago = Format-Valor $pago; diferenca = Format-Valor ($pago - $prev)
  taxa_glosa = $(if ($prev -gt 0) { ([double]($glos / $prev)).ToString('P1', $script:PtBR) } else { 'sem valor' })
  glosado = Format-Valor $glos; recuperado = Format-Valor $recup
  recursos_em_aberto = @($sel | Where-Object { (Get-Chave $_.recurso) -in @('a recorrer', 'recorrido') }).Count
  nao_pagos = @($sel | Where-Object { (Get-Chave $_.situacao) -eq 'nao pago' }).Count
  atrasados = @($pend.pagamentos_atrasados).Count
  sem_valor = @($sel | Where-Object { $null -eq $_.previsto }).Count
} | ConvertTo-Json
