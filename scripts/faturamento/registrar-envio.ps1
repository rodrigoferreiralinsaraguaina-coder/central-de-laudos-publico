<#
  Registra o envio de um relatório de faturamento (depois que o e-mail saiu).
  Uso:
    .\registrar-envio.ps1 -Dados "<caminho do .json gerado>" -Destinatario faturamento@exemplo.invalid [-Copia copia@exemplo.invalid] -Assunto "..." [-Teste]
  Modo teste: só anota em historico/<competência>/fechamento-<local>.md (a competência continua aberta).
  Modo real : anota, fecha a competência (faturamento/<local>/<competência>/enviados.csv) e preenche em envios.csv
              competencia_faturamento, valor_previsto e situacao_pagamento = "aguardando".
#>
param(
  [Parameter(Mandatory)] [string]$Dados,
  [Parameter(Mandatory)] [string]$Destinatario,
  [string]$Copia = '',
  [Parameter(Mandatory)] [string]$Assunto,
  [switch]$Teste
)
. (Join-Path $PSScriptRoot 'lib.ps1')

$d = [IO.File]::ReadAllText($Dados, [Text.Encoding]::UTF8) | ConvertFrom-Json
$loc = Find-Local $d.local
$comp = $d.competencia
$pasta = Get-PastaFaturamento $loc $comp
$agora = Get-Date
$modo = if ($Teste) { 'TESTE' } else { 'REAL' }

# ---------- fechamento-<local>.md ----------
$hist = Get-PastaHistorico $comp
New-Item -ItemType Directory -Force -Path $hist | Out-Null
$md = Join-Path $hist ("fechamento-{0}.md" -f (Get-NomePasta $loc))
if (-not (Test-Path -LiteralPath $md)) {
  [IO.File]::WriteAllText($md, "# Fechamento — $($loc.local) — competência $(Format-Competencia $comp)`r`n`r`nCompetência enviada em modo real não se altera: correção entra como novo registro (relatório complementar).`r`n", $script:Utf8B)
}
$tipo = if ($d.tipo -eq 'complementar') { "Relatório complementar ($($d.nome))" } else { 'Relatório inicial' }
$txt = @"

## $($agora.ToString('dd/MM/yyyy HH:mm')) — $tipo — $modo
- Destinatário: $Destinatario$(if ($Copia) { " · cópia: $Copia" })
- Assunto: $Assunto
- Laudos: $($d.laudos) · retificações (não somadas): $($d.retificacoes) · sem valor: $($d.sem_valor)
- Total enviado: $(Format-Valor (ConvertTo-Valor $d.total))$(if ($d.tipo -eq 'complementar') { " · correções: $(Format-Valor (ConvertTo-Valor $d.total_correcoes))" })
- Arquivos: $((@($d.arquivos) | ForEach-Object { Split-Path $_ -Leaf }) -join ', ')
"@
if ($d.motivo) { $txt += "`r`n- Motivo: $($d.motivo)" }
if ($Teste) { $txt += "`r`n- Envio de teste: a competência continua aberta." }
[IO.File]::AppendAllText($md, $txt + "`r`n", $script:Utf8B)

if ($Teste) { [ordered]@{ registrado = $md; modo = $modo } | ConvertTo-Json; return }

# ---------- modo real: fecha a competência ----------
$arqEnv = Join-Path $pasta 'enviados.csv'
$lista = @(Read-Tabela $arqEnv)
$mapa = @{}; foreach ($e in $lista) { $mapa[$e.chave] = $e }
$alter = New-Object Collections.ArrayList
foreach ($l in @($d.linhas)) {
  if (-not $mapa.ContainsKey($l.chave)) {
    $lista += [pscustomobject]@{ chave = $l.chave; data_exame = $l.data_exame; atendimento = $l.atendimento; exame = $l.exame
      convenio = $l.convenio; tipo = $l.tipo; valor = $l.valor; retificacao = $(if ($l.retificacao) { 'sim' } else { 'nao' })
      relatorio = $d.nome; enviado_em = $agora.ToString('dd/MM/yyyy')
    }
  }
  $campos = @{ competencia_faturamento = $comp }
  if (-not $l.retificacao) { $campos.valor_previsto = $l.valor; $campos.situacao_pagamento = 'aguardando' }
  [void]$alter.Add(@{ Arquivo = $l.arquivo; Chave = $l.chave; Local = $loc; Campos = $campos })
}
foreach ($c in @($d.correcoes)) {
  $lista += [pscustomobject]@{ chave = $c.chave; data_exame = $c.data_exame; atendimento = $c.atendimento; exame = $c.exame
    convenio = $c.convenio; tipo = ''; valor = $c.valor; retificacao = 'nao'
    relatorio = "$($d.nome) (correção: antes $(if ($c.valor_antes) { $c.valor_antes } else { 'sem valor' }))"; enviado_em = $agora.ToString('dd/MM/yyyy')
  }
  [void]$alter.Add(@{ Arquivo = $c.arquivo; Chave = $c.chave; Local = $loc; Campos = @{ valor_previsto = $c.valor } })
}
# Para correções, a última linha da chave vale como valor enviado.
Write-Tabela $lista $arqEnv @('chave','data_exame','atendimento','exame','convenio','tipo','valor','retificacao','relatorio','enviado_em')

# envios.csv: só linhas que ainda não têm situação de pagamento recebem "aguardando"
$todos = Get-Envios
$alterFinal = foreach ($a in $alter) {
  if ($a.Campos.ContainsKey('situacao_pagamento')) {
    $orig = $todos | Where-Object { $_._arquivo -eq $a.Arquivo -and (Get-ChaveExame $_.data_exame $_.atendimento $_.exame $_.retificacao) -eq $a.Chave } | Select-Object -First 1
    if ($orig -and ($orig.PSObject.Properties.Name -contains 'situacao_pagamento') -and $orig.situacao_pagamento) { $a.Campos.Remove('situacao_pagamento') }
  }
  $a
}
Update-EnviosFaturamento @($alterFinal)
[ordered]@{ registrado = $md; modo = $modo; competencia_fechada = $arqEnv; linhas_atualizadas = $alter.Count } | ConvertTo-Json
