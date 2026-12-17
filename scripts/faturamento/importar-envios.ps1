<#
  Registra no histórico a lista de laudos enviados que o profissional passa (laudos feitos no chat).
  Entrada: CSV ';' (transcrito pelo Claude, SEM nome de paciente) com as colunas
    data_envio;data_exame;atendimento;local;tipo_atendimento;exame;convenio;arquivo_laudo;destinatario;retificacao
    (obrigatórias: data_exame, atendimento, local, exame; data_envio vazia = laudo ainda não enviado)
  Uso: .\importar-envios.ps1 -Lista <csv> [-Simular]
  Grava em historico/<mês do envio (ou do exame)>/envios.csv. Não duplica (data + atendimento + exame + local + retificação).
  Só escreve as colunas do fluxo de laudos; não toca nas colunas de faturamento.
#>
param([Parameter(Mandatory)] [string]$Lista, [switch]$Simular)
. (Join-Path $PSScriptRoot 'lib.ps1')

$base = @('data_envio','data_exame','atendimento','local','tipo_atendimento','exame','convenio','arquivo_laudo','destinatario','retificacao','medico')
$entrada = @(Read-Tabela $Lista)
if ($entrada.Count -eq 0) { throw "Lista vazia ou ilegível: $Lista" }
$avisos = New-Object Collections.ArrayList
$proibidas = @($entrada[0].PSObject.Properties.Name | Where-Object { (Get-Chave $_) -match 'paciente|nome' })
if ($proibidas.Count) { [void]$avisos.Add("Coluna(s) ignorada(s) por poder conter nome de paciente: $($proibidas -join ', ').") }

# o que já existe no histórico
$existentes = @{}
foreach ($e in (Get-Envios)) {
  $l = Find-Local $e.local; $cod = if ($l) { $l.codigo } else { Get-Chave $e.local }
  $existentes["$cod|$(Get-ChaveExame $e.data_exame $e.atendimento $e.exame $e.retificacao)"] = $e
}

$novas = @{}; $rejeitadas = New-Object Collections.ArrayList; $duplicadas = 0; $atualizar = New-Object Collections.ArrayList
$i = 1
foreach ($r in $entrada) {
  $i++
  $loc = Find-Local $r.local
  $dEx = ConvertTo-Data $r.data_exame
  $dEn = ConvertTo-Data $r.data_envio
  $problema = @()
  if (-not $loc) { $problema += "local '$($r.local)' não cadastrado" }
  if (-not $dEx) { $problema += "data do exame inválida ('$($r.data_exame)')" }
  if (-not ([string]$r.atendimento).Trim()) { $problema += 'sem nº do atendimento' }
  if (-not ([string]$r.exame).Trim()) { $problema += 'sem exame' }
  if ($r.data_envio -and -not $dEn) { $problema += "data de envio inválida ('$($r.data_envio)')" }
  if ($problema.Count) { [void]$rejeitadas.Add("linha $($i): $($problema -join '; ')"); continue }

  $tipo = if ((Get-Chave $r.tipo_atendimento) -like 'interna*') { 'internação' } else { 'ambulatorial' }
  $ret = if (Test-Sim $r.retificacao) { 'sim' } else { 'nao' }
  $k = "$($loc.codigo)|$(Get-ChaveExame $r.data_exame $r.atendimento $r.exame $ret)"
  if ($existentes.ContainsKey($k)) {
    $ex = $existentes[$k]
    if ($ex -is [bool]) { $duplicadas++; continue }   # repetido dentro da própria lista
    if ($dEn -and -not $ex.data_envio) { [void]$atualizar.Add(@{ Arquivo = $ex._arquivo; Indice = $ex._indice; DataEnvio = Format-Data $dEn; Destinatario = [string]$r.destinatario }) }
    else { $duplicadas++ }
    continue
  }
  $mes = if ($dEn) { $dEn.ToString('yyyy-MM') } else { $dEx.ToString('yyyy-MM') }
  if (-not $novas.ContainsKey($mes)) { $novas[$mes] = New-Object Collections.ArrayList }
  [void]$novas[$mes].Add([pscustomobject][ordered]@{
      data_envio = Format-Data $dEn; data_exame = Format-Data $dEx; atendimento = ([string]$r.atendimento).Trim(); local = $loc.local
      tipo_atendimento = $tipo; exame = ([string]$r.exame).Trim(); convenio = ([string]$r.convenio).Trim()
      arquivo_laudo = ([string]$r.arquivo_laudo).Trim(); destinatario = ([string]$r.destinatario).Trim(); retificacao = $ret; medico = ([string]$r.medico).Trim() })
  $existentes[$k] = $true
}

$porMes = [ordered]@{}
foreach ($m in ($novas.Keys | Sort-Object)) { $porMes[$m] = $novas[$m].Count }
if (-not $Simular) {
  foreach ($m in $novas.Keys) {
    $arq = Join-Path (Get-PastaHistorico $m) 'envios.csv'
    $atuais = @(Read-Tabela $arq)
    $cols = if ($atuais.Count) { @($atuais[0].PSObject.Properties.Name) } else { $base }
    foreach ($c in $base) { if ($cols -notcontains $c) { $cols += $c } }
    $todas = @($atuais) + @($novas[$m])
    foreach ($t in $todas) { foreach ($c in $cols) { Add-Coluna $t $c '' } }
    Write-Tabela $todas $arq $cols
  }
  # laudos que já estavam no histórico sem data de envio e agora foram enviados
  foreach ($g in (@($atualizar) | Group-Object { $_.Arquivo })) {
    $linhas = Read-Tabela $g.Name; $cols = @($linhas[0].PSObject.Properties.Name)
    foreach ($a in $g.Group) { $linhas[$a.Indice].data_envio = $a.DataEnvio; if ($a.Destinatario -and -not $linhas[$a.Indice].destinatario) { $linhas[$a.Indice].destinatario = $a.Destinatario } }
    Write-Tabela $linhas $g.Name $cols
  }
}
[ordered]@{
  simulacao = [bool]$Simular; lidas = $entrada.Count; novas = ($novas.Values | ForEach-Object { $_.Count } | Measure-Object -Sum).Sum
  por_mes = $porMes; data_envio_preenchida = $atualizar.Count; ja_existiam = $duplicadas
  rejeitadas = @($rejeitadas); avisos = @($avisos)
} | ConvertTo-Json -Depth 4
