# lib.ps1 — funções comuns do módulo de FATURAMENTO da Central de Laudos.
# Regras: nunca usar nome de paciente; nunca estimar valor (sem configuração = "sem valor").
$ErrorActionPreference = 'Stop'
$script:Raiz  = (Resolve-Path (Join-Path $PSScriptRoot '..\..')).Path
$script:Inv   = [Globalization.CultureInfo]::InvariantCulture
$script:PtBR  = [Globalization.CultureInfo]::GetCultureInfo('pt-BR')
$script:Utf8B = New-Object Text.UTF8Encoding $true

$script:ColunasFaturamento = @('competencia_faturamento','valor_previsto','valor_pago','data_pagamento',
  'situacao_pagamento','motivo_glosa','recurso','data_recurso','resultado_recurso')
$script:ColunasGlosas = @('data_exame','atendimento','local','exame','convenio','valor_previsto','valor_pago',
  'valor_glosado','codigo_motivo_glosa','prazo_recurso','situacao_recurso','observacao')

function Remove-Acento([string]$s) {
  if ($null -eq $s) { return '' }
  $n = $s.Normalize([Text.NormalizationForm]::FormD)
  $sb = New-Object Text.StringBuilder
  foreach ($c in $n.ToCharArray()) {
    if ([Globalization.CharUnicodeInfo]::GetUnicodeCategory($c) -ne [Globalization.UnicodeCategory]::NonSpacingMark) { [void]$sb.Append($c) }
  }
  $sb.ToString().Normalize([Text.NormalizationForm]::FormC)
}
function Get-Chave([string]$s) { ((Remove-Acento $s).Trim().ToLowerInvariant() -replace '\s+', ' ') }
function Get-Iniciais([string]$nome) {
  $p = (Remove-Acento $nome).ToUpperInvariant() -split '[^A-Z]+' | Where-Object { $_ -and @('DE','DA','DO','DAS','DOS','E') -notcontains $_ }
  (($p | ForEach-Object { $_.Substring(0, 1) }) -join '')
}
function Test-Sim([string]$s) { @('sim','s','x','true','1','yes') -contains (Get-Chave $s) }
function ConvertTo-Html([string]$s) { [System.Net.WebUtility]::HtmlEncode([string]$s) }

# ---------- CSV ----------
function Read-Tabela([string]$caminho) {
  if (-not (Test-Path -LiteralPath $caminho)) { return @() }
  @(Import-Csv -LiteralPath $caminho -Delimiter ';' -Encoding UTF8)
}
function Write-Tabela($linhas, [string]$caminho, [string[]]$colunas) {
  $dir = Split-Path $caminho
  if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
  $linhas = @($linhas)
  if ($linhas.Count -eq 0) {
    [IO.File]::WriteAllText($caminho, (($colunas | ForEach-Object { '"' + $_ + '"' }) -join ';') + "`r`n", $script:Utf8B)
    return
  }
  $linhas | Select-Object -Property $colunas | Export-Csv -LiteralPath $caminho -Delimiter ';' -Encoding UTF8 -NoTypeInformation
}
function Add-Coluna($obj, [string]$nome, $valor = '') {
  if (-not ($obj.PSObject.Properties.Name -contains $nome)) { $obj | Add-Member -NotePropertyName $nome -NotePropertyValue $valor }
}

# ---------- datas e valores ----------
function ConvertTo-Data([string]$s) {
  if ([string]::IsNullOrWhiteSpace($s)) { return $null }
  $fmts = [string[]]@('dd/MM/yyyy','d/M/yyyy','yyyy-MM-dd','dd-MM-yyyy','dd/MM/yy','dd.MM.yyyy')
  $d = [datetime]::MinValue
  if ([datetime]::TryParseExact($s.Trim(), $fmts, $script:Inv, [Globalization.DateTimeStyles]::None, [ref]$d)) { return $d }
  return $null
}
function ConvertTo-Valor([string]$s) {
  if ([string]::IsNullOrWhiteSpace($s)) { return $null }
  $t = ($s -replace 'R\$', '' -replace '\s', '')
  if ($t -match ',') { $t = ($t -replace '\.', '') -replace ',', '.' }
  $v = [decimal]0
  if ([decimal]::TryParse($t, [Globalization.NumberStyles]::Number, $script:Inv, [ref]$v)) { return $v }
  return $null
}
function Format-Valor($v) { if ($null -eq $v) { 'sem valor' } elseif ([decimal]$v -lt 0) { '-R$ ' + ([Math]::Abs([decimal]$v)).ToString('N2', $script:PtBR) } else { 'R$ ' + ([decimal]$v).ToString('N2', $script:PtBR) } }
function Format-ValorCsv($v) { if ($null -eq $v) { '' } else { ([decimal]$v).ToString('0.00', $script:PtBR) } }
function Format-Data($d) { if ($null -eq $d) { '' } else { ([datetime]$d).ToString('dd/MM/yyyy') } }

function ConvertTo-Competencia([string]$s) {
  $s = $s.Trim()
  if ($s -match '^(\d{4})-(\d{1,2})$') { return ('{0}-{1:D2}' -f $matches[1], [int]$matches[2]) }
  if ($s -match '^(\d{1,2})[/-](\d{4})$') { return ('{0}-{1:D2}' -f $matches[2], [int]$matches[1]) }
  throw "Competência inválida: '$s'. Use AAAA-MM ou MM/AAAA."
}
function Format-Competencia([string]$c) { $p = $c.Split('-'); "$($p[1])/$($p[0])" }

# ---------- configuração ----------
function Get-ConfigFaturamento {
  $h = @{}
  foreach ($l in (Read-Tabela (Join-Path $script:Raiz 'config\faturamento.csv'))) { $h[$l.chave] = $l.valor }
  $h
}
function Get-Locais { Read-Tabela (Join-Path $script:Raiz 'config\locais.csv') }
function Get-Valores { Read-Tabela (Join-Path $script:Raiz 'config\valores.csv') }
function Find-Local([string]$nome) {
  $k = Get-Chave $nome
  foreach ($l in (Get-Locais)) { if ((Get-Chave $l.codigo) -eq $k -or (Get-Chave $l.local) -eq $k) { return $l } }
  return $null
}
function Test-MesmoLocal($local, [string]$texto) {
  $k = Get-Chave $texto
  return ($k -ne '' -and ($k -eq (Get-Chave $local.codigo) -or $k -eq (Get-Chave $local.local)))
}
function Get-DiaFechamento($local) {
  $d = 0
  if ($local -and [int]::TryParse(([string]$local.dia_fechamento).Trim(), [ref]$d) -and $d -ge 1 -and $d -le 31) { return $d }
  return $null
}
function Get-NomePasta($local) { (Remove-Acento $local.local).Trim() }
function Get-PastaFaturamento($local, [string]$comp) { Join-Path $script:Raiz ("faturamento\{0}\{1}" -f (Get-NomePasta $local), $comp) }
function Get-PastaHistorico([string]$comp) { Join-Path $script:Raiz "historico\$comp" }

# Competência = mês de fechamento. Exame depois do dia de fechamento entra no mês seguinte.
function Get-Competencia([datetime]$data, $local) {
  $dia = Get-DiaFechamento $local
  if ($dia) {
    $corte = [Math]::Min($dia, [datetime]::DaysInMonth($data.Year, $data.Month))
    $m = if ($data.Day -gt $corte) { $data.AddMonths(1) } else { $data }
    return [pscustomobject]@{ Competencia = $m.ToString('yyyy-MM'); SemFechamento = $false }
  }
  [pscustomobject]@{ Competencia = $data.ToString('yyyy-MM'); SemFechamento = $true }
}
function Get-Periodo([string]$comp, $local) {
  $ini = [datetime]::ParseExact("$comp-01", 'yyyy-MM-dd', $script:Inv)
  $dia = Get-DiaFechamento $local
  if (-not $dia) { return [pscustomobject]@{ Inicio = $ini; Fim = $ini.AddMonths(1).AddDays(-1) } }
  $ant = $ini.AddMonths(-1)
  $corteAnt = [Math]::Min($dia, [datetime]::DaysInMonth($ant.Year, $ant.Month))
  $corte = [Math]::Min($dia, [datetime]::DaysInMonth($ini.Year, $ini.Month))
  [pscustomobject]@{ Inicio = $ant.AddDays($corteAnt); Fim = $ini.AddDays($corte - 1) }
}

# Valor vigente na data do exame. Tipo de atendimento preenchido em valores.csv tem prioridade sobre o vazio.
function Find-Valor($valores, $local, [string]$tipo, [string]$convenio, [string]$exame, [datetime]$data) {
  $kTipo = Get-Chave $tipo; if (-not $kTipo) { $kTipo = 'ambulatorial' }
  $cand = foreach ($v in $valores) {
    if (-not (Test-MesmoLocal $local $v.local)) { continue }
    $vc = Get-Chave $v.convenio   # "todos"/"outros" = vale para qualquer convênio sem linha própria
    $convExato = ($vc -eq (Get-Chave $convenio))
    if (-not $convExato -and $vc -notin @('todos', 'outros')) { continue }
    if ((Get-Chave $v.exame) -ne (Get-Chave $exame)) { continue }
    $vt = Get-Chave $v.tipo_atendimento
    if ($vt -and $vt -ne $kTipo) { continue }
    $desde = ConvertTo-Data $v.vigente_desde
    if (-not $desde -or $desde -gt $data) { continue }
    $valor = ConvertTo-Valor $v.valor
    if ($null -eq $valor) { continue }
    [pscustomobject]@{ Valor = $valor; Desde = $desde; Especifico = [bool]$vt; ConvExato = $convExato }
  }
  $m = @($cand) | Sort-Object @{ e = 'ConvExato'; d = $true }, @{ e = 'Especifico'; d = $true }, @{ e = 'Desde'; d = $true } | Select-Object -First 1
  if ($m) { return $m.Valor } else { return $null }
}

# ---------- histórico ----------
function Get-ChaveExame([string]$data, [string]$atendimento, [string]$exame, [string]$retificacao = '') {
  $d = ConvertTo-Data $data; $ds = if ($d) { $d.ToString('yyyy-MM-dd') } else { Get-Chave $data }
  $k = "$ds|$(Get-Chave $atendimento)|$(Get-Chave $exame)"
  if (Test-Sim $retificacao) { $k += '|retificacao' }
  $k
}
# Lê todos os historico/*/envios.csv (somente leitura das colunas do fluxo de laudos).
function Get-Envios {
  $base = Join-Path $script:Raiz 'historico'
  if (-not (Test-Path $base)) { return @() }
  $res = foreach ($f in (Get-ChildItem $base -Directory | Sort-Object Name)) {
    $arq = Join-Path $f.FullName 'envios.csv'
    $i = 0
    foreach ($l in (Read-Tabela $arq)) {
      $l | Add-Member -NotePropertyName _arquivo -NotePropertyValue $arq -Force
      $l | Add-Member -NotePropertyName _indice -NotePropertyValue $i -Force
      $i++; $l
    }
  }
  @($res)
}
# Atualiza SOMENTE as colunas finais (faturamento) de envios.csv. $alteracoes: lista de @{Arquivo; Chave; Local; Campos=@{}}
function Update-EnviosFaturamento($alteracoes) {
  foreach ($g in (@($alteracoes) | Group-Object { $_.Arquivo })) {
    $arq = $g.Name
    $linhas = Read-Tabela $arq
    if ($linhas.Count -eq 0) { continue }
    $colunas = @($linhas[0].PSObject.Properties.Name)
    foreach ($c in $script:ColunasFaturamento) { if ($colunas -notcontains $c) { $colunas += $c } }
    foreach ($l in $linhas) { foreach ($c in $script:ColunasFaturamento) { Add-Coluna $l $c '' } }
    foreach ($a in $g.Group) {
      foreach ($l in $linhas) {
        if ((Get-ChaveExame $l.data_exame $l.atendimento $l.exame $l.retificacao) -ne $a.Chave) { continue }
        if (-not (Test-MesmoLocal $a.Local $l.local)) { continue }
        foreach ($k in $a.Campos.Keys) {
          if ($script:ColunasFaturamento -notcontains $k) { throw "Coluna '$k' não pertence ao faturamento; o histórico de laudos não pode ser alterado." }
          $l.$k = $a.Campos[$k]
        }
      }
    }
    Write-Tabela $linhas $arq $colunas
  }
}

# ---------- glosas ----------
# Todas as glosas (historico/*/glosas.csv) com o arquivo de origem e a competência.
function Get-Glosas {
  $base = Join-Path $script:Raiz 'historico'
  if (-not (Test-Path $base)) { return @() }
  $res = foreach ($f in (Get-ChildItem $base -Directory | Sort-Object Name)) {
    foreach ($g in (Read-Tabela (Join-Path $f.FullName 'glosas.csv'))) {
      $g | Add-Member -NotePropertyName _arquivo -NotePropertyValue (Join-Path $f.FullName 'glosas.csv') -Force
      $g | Add-Member -NotePropertyName _competencia -NotePropertyValue $f.Name -Force
      $g
    }
  }
  @($res)
}
# Localiza a glosa por local + atendimento (+ exame, + competência). Erro se não achar ou se for ambígua.
function Find-Glosa($local, [string]$atendimento, [string]$exame = '', [string]$comp = '') {
  $c = @(Get-Glosas | Where-Object { (Test-MesmoLocal $local $_.local) -and (Get-Chave $_.atendimento) -eq (Get-Chave $atendimento) })
  if ($exame) { $c = @($c | Where-Object { (Get-Chave $_.exame) -eq (Get-Chave $exame) }) }
  if ($comp) { $c = @($c | Where-Object { $_._competencia -eq $comp }) }
  if ($c.Count -eq 0) { throw "Glosa não encontrada: $($local.local), atendimento $atendimento $exame" }
  if ($c.Count -gt 1) { throw "Mais de uma glosa para $($local.local), atendimento $atendimento — informe -Exame e/ou -Competencia." }
  $c[0]
}
function Find-Envio($local, [string]$chave) {
  Get-Envios | Where-Object { (Test-MesmoLocal $local $_.local) -and -not (Test-Sim $_.retificacao) -and (Get-ChaveExame $_.data_exame $_.atendimento $_.exame) -eq $chave } | Select-Object -First 1
}
function Find-ArquivoLaudo($local, [string]$arquivo) {
  if ([string]::IsNullOrWhiteSpace($arquivo)) { return $null }
  if ([IO.Path]::IsPathRooted($arquivo) -and (Test-Path -LiteralPath $arquivo)) { return $arquivo }
  $cand = Join-Path $script:Raiz $arquivo; if (Test-Path -LiteralPath $cand) { return $cand }
  if ($local.PSObject.Properties.Name -contains 'pasta_laudos' -and $local.pasta_laudos) {
    $pl = Join-Path (Split-Path $script:Raiz) $local.pasta_laudos
    if (Test-Path -LiteralPath $pl) {
      $f = Get-ChildItem -LiteralPath $pl -Recurse -File -Filter (Split-Path $arquivo -Leaf) -ErrorAction SilentlyContinue | Select-Object -First 1
      if ($f) { return $f.FullName }
    }
  }
  return $null
}

# ---------- arquivos ----------
function Get-Edge {
  foreach ($p in @("${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe", "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe")) {
    if (Test-Path $p) { return $p }
  }
  throw 'Microsoft Edge não encontrado (usado para gerar o PDF).'
}
function Convert-HtmlParaPdf([string]$html, [string]$pdf) {
  if (Test-Path -LiteralPath $pdf) { Remove-Item -LiteralPath $pdf -Force }
  $perfil = Join-Path $env:TEMP ('central-pdf-' + [guid]::NewGuid().ToString('N'))
  $url = ([Uri]$html).AbsoluteUri
  $a = @('--headless', '--disable-gpu', '--no-first-run', '--no-pdf-header-footer',
    "--user-data-dir=`"$perfil`"", "--print-to-pdf=`"$pdf`"", "`"$url`"")
  Start-Process -FilePath (Get-Edge) -ArgumentList $a -Wait -WindowStyle Hidden | Out-Null
  for ($i = 0; $i -lt 30 -and -not (Test-Path -LiteralPath $pdf); $i++) { Start-Sleep -Milliseconds 500 }
  Remove-Item -LiteralPath $perfil -Recurse -Force -ErrorAction SilentlyContinue
  if (-not (Test-Path -LiteralPath $pdf)) { throw "Falha ao gerar o PDF: $pdf" }
}
# Planilha a partir de seções: cada seção = @{ Titulo; Cabecalho=@(); Linhas=@(@()); ColunasValor=@(índices 0-based) }
function Write-Planilha([string]$xlsx, [string]$titulo, $secoes) {
  $xl = New-Object -ComObject Excel.Application
  try {
    $xl.Visible = $false; $xl.DisplayAlerts = $false
    $wb = $xl.Workbooks.Add(); $ws = $wb.Worksheets.Item(1); $ws.Name = 'Faturamento'
    $r = 1
    $ws.Cells.Item($r, 1).Value2 = $titulo; $ws.Cells.Item($r, 1).Font.Bold = $true; $ws.Cells.Item($r, 1).Font.Size = 13; $r += 2
    foreach ($s in $secoes) {
      if ($s.Titulo) { $ws.Cells.Item($r, 1).Value2 = $s.Titulo; $ws.Cells.Item($r, 1).Font.Bold = $true; $r++ }
      if ($s.Cabecalho) {
        for ($c = 0; $c -lt $s.Cabecalho.Count; $c++) { $ws.Cells.Item($r, $c + 1).Value2 = $s.Cabecalho[$c] }
        $ws.Range($ws.Cells.Item($r, 1), $ws.Cells.Item($r, $s.Cabecalho.Count)).Font.Bold = $true
        $ws.Range($ws.Cells.Item($r, 1), $ws.Cells.Item($r, $s.Cabecalho.Count)).Interior.Color = 15921906
        $r++
      }
      foreach ($linha in $s.Linhas) {
        for ($c = 0; $c -lt $linha.Count; $c++) {
          $cel = $ws.Cells.Item($r, $c + 1); $v = $linha[$c]
          if ($v -is [decimal]) { $cel.Value2 = [double]$v; $cel.NumberFormat = '"R$" #,##0.00' }
          else { $cel.NumberFormat = '@'; $cel.Value2 = [string]$v }
          if ([string]$v -eq 'sem valor') { $cel.Interior.Color = 10284031 }
        }
        if ($linha.Count -gt 0 -and ([string]$linha[0]).StartsWith('Total')) { $ws.Rows.Item($r).Font.Bold = $true }
        $r++
      }
      $r++
    }
    [void]$ws.Columns.AutoFit()
    if (Test-Path -LiteralPath $xlsx) { Remove-Item -LiteralPath $xlsx -Force }
    $wb.SaveAs($xlsx, 51); $wb.Close($false)
  } finally {
    $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl); [GC]::Collect()
  }
}
