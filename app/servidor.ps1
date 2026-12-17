<#
  Central de Laudos — app local (roda só neste PC, em http://localhost:8765).
  Uso: .\app\servidor.ps1 [-Raiz <pasta com dados>] [-Porta 8765] [-SemNavegador]
  - Lê o histórico de laudos e do faturamento (historico/, config/) sem alterar nada deles.
  - Grava só a agenda, os gastos e os recebimentos em consultorio/agenda.csv, gastos.csv e repasses.csv.
  - Escuta apenas em localhost; cada página recebe um token e a API só responde com ele.
  Regras da Central: sem nome de paciente; nada estimado (valor vazio não entra em soma).
#>
param([string]$Raiz = '', [int]$Porta = 8765, [switch]$SemNavegador)

$RaizPedida  = $Raiz   # lib.ps1 sobrescreve $Raiz (mesma variável de script)
$AppDir      = $PSScriptRoot
$RaizCentral = (Resolve-Path (Join-Path $AppDir '..')).Path
. (Join-Path $RaizCentral 'scripts\faturamento\lib.ps1')
$ErrorActionPreference = 'Stop'
if ($RaizPedida) { $script:Raiz = (Resolve-Path $RaizPedida).Path } else { $script:Raiz = $RaizCentral }
$Demo = ($script:Raiz -ne $RaizCentral)

$ColAgenda = @('id','data','hora','local','tipo','identificacao','convenio','status','valor','recebido','observacao')
$ColGastos = @('id','data','categoria','descricao','valor','forma_pagamento','situacao','recorrente','observacao')
$ColEnvios = @('data_envio','data_exame','atendimento','local','tipo_atendimento','exame','convenio','retificacao','medico') + $script:ColunasFaturamento
# repasses = o que o financeiro pagou ao profissional (valor líquido recebido; a clínica = ×fator_clinica)
$ColRepasses = @('id','data','valor','taxa_cartao','origem','referencia','forma_pagamento','observacao')
$Listas = @{ agenda = $ColAgenda; gastos = $ColGastos; repasses = $ColRepasses }
$Token = [guid]::NewGuid().ToString('N')
$script:CachePend = $null; $script:CachePendEm = [datetime]::MinValue

function Get-CaminhoLista([string]$nome) { Join-Path $script:Raiz "consultorio\$nome.csv" }

function Save-Registro([string]$nome, $obj) {
  $cols = $Listas[$nome]
  $linhas = New-Object Collections.ArrayList
  foreach ($l in (Read-Tabela (Get-CaminhoLista $nome))) { [void]$linhas.Add($l) }
  $novo = [ordered]@{}
  foreach ($c in $cols) {
    $v = ''
    if ($obj.PSObject.Properties.Name -contains $c -and $null -ne $obj.$c) { $v = ([string]$obj.$c) -replace '[\r\n]+', ' ' }
    $novo[$c] = $v.Trim()
  }
  if (-not $novo.data -or -not (ConvertTo-Data $novo.data)) { throw 'Data inválida.' }
  if ($novo.valor -and $null -eq (ConvertTo-Valor $novo.valor)) { throw 'Valor inválido.' }
  if ($novo.valor) { $novo.valor = Format-ValorCsv (ConvertTo-Valor $novo.valor) }
  if (-not $novo.id) { $novo.id = [guid]::NewGuid().ToString('N').Substring(0, 10) }
  $reg = [pscustomobject]$novo
  $i = -1
  for ($k = 0; $k -lt $linhas.Count; $k++) { if ($linhas[$k].id -eq $reg.id) { $i = $k; break } }
  if ($i -ge 0) { $linhas[$i] = $reg } else { [void]$linhas.Add($reg) }
  Write-Tabela $linhas (Get-CaminhoLista $nome) $cols
  $reg
}

function Remove-Registro([string]$nome, [string]$id) {
  $linhas = @(Read-Tabela (Get-CaminhoLista $nome) | Where-Object { $_.id -ne $id })
  Write-Tabela $linhas (Get-CaminhoLista $nome) $Listas[$nome]
}

function Get-Pendencias {
  if ($script:CachePend -and ((Get-Date) - $script:CachePendEm).TotalSeconds -lt 120) { return $script:CachePend }
  $scr = Join-Path $script:Raiz 'scripts\faturamento\verificar-pendencias.ps1'
  if (-not (Test-Path -LiteralPath $scr)) { return $null }
  try {
    $txt = (& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $scr | Out-String)
    $script:CachePend = $txt | ConvertFrom-Json
  } catch { $script:CachePend = [pscustomobject]@{ resumo = 'Não foi possível verificar as pendências do faturamento.' } }
  $script:CachePendEm = Get-Date
  $script:CachePend
}

function Get-PastaAreaTrabalho { Split-Path $RaizCentral }

function Get-Documentos {
  $dm = Join-Path $RaizCentral 'Documento-mestre'
  @(Get-ChildItem -LiteralPath $dm -File -ErrorAction SilentlyContinue | Sort-Object Name | ForEach-Object {
    [ordered]@{ nome = $_.Name; kb = [int]($_.Length / 1KB); alterado = $_.LastWriteTime.ToString('dd/MM/yyyy') }
  })
}

# Pastas de laudos de cada local: só contagem (nomes de arquivo podem ter nome de paciente).
function Get-PastasLaudos {
  @(Get-Locais | ForEach-Object {
    $p = $_.pasta_laudos; $info = [ordered]@{ codigo = $_.codigo; local = $_.local; pasta = $p; existe = $false; pdfs = 0; ultimo = '' }
    if ($p) {
      $cam = if ([IO.Path]::IsPathRooted($p)) { $p } elseif ($p -match '\\') { Join-Path $script:Raiz $p } else { Join-Path (Get-PastaAreaTrabalho) $p }
      if (Test-Path -LiteralPath $cam) {
        $arqs = @(Get-ChildItem -LiteralPath $cam -Recurse -File -Filter *.pdf -ErrorAction SilentlyContinue)
        $info.existe = $true; $info.pdfs = $arqs.Count
        if ($arqs.Count) { $info.ultimo = ($arqs | Sort-Object LastWriteTime -Descending | Select-Object -First 1).LastWriteTime.ToString('dd/MM/yyyy') }
      }
    }
    $info
  })
}

function Get-CaminhoPastaLaudos([string]$codigo) {
  $l = Get-Locais | Where-Object { $_.codigo -eq $codigo } | Select-Object -First 1
  if (-not $l -or -not $l.pasta_laudos) { return $null }
  $p = $l.pasta_laudos
  if ([IO.Path]::IsPathRooted($p)) { $p } elseif ($p -match '\\') { Join-Path $script:Raiz $p } else { Join-Path (Get-PastaAreaTrabalho) $p }
}

# Relatórios de pagamento importados (faturamento/<local>/<comp>/demonstrativos/relatorio-<origem>-<comp>.csv) — sem nomes.
function Get-Relatorios {
  $base = Join-Path $script:Raiz 'faturamento'
  if (-not (Test-Path -LiteralPath $base)) { return @() }
  $res = foreach ($f in (Get-ChildItem -LiteralPath $base -Recurse -File -Filter 'relatorio-*.csv' -ErrorAction SilentlyContinue)) {
    if ($f.Directory.Name -ne 'demonstrativos' -or $f.Name -notmatch '^relatorio-(.+)-(\d{4}-\d{2})\.csv$') { continue }
    $origem = $Matches[1]; $comp = $Matches[2]
    $localPasta = $f.Directory.Parent.Parent.Name
    $l = Get-Locais | Where-Object { (Get-NomePasta $_) -eq $localPasta } | Select-Object -First 1
    $nomeLocal = if ($l) { $l.local } else { $localPasta }
    foreach ($r in (Read-Tabela $f.FullName)) {
      [ordered]@{ local = $nomeLocal; competencia = $comp; origem = $origem; data_exame = $r.data_exame; hora = $r.hora; atendimento = $r.atendimento
        exame = $r.exame; procedimento = $r.procedimento; convenio = $r.convenio; setor = $r.setor; valor_apresentado = $r.valor_apresentado; valor_pago = $r.valor_pago }
    }
  }
  @($res)
}

function Import-RelatorioPlanilha($ctx) {
  $scr = Join-Path $script:Raiz 'scripts\faturamento\importar-relatorio-planilha.ps1'
  if ($Demo -or -not (Test-Path -LiteralPath $scr)) { throw 'Importar planilha não está disponível no modo demonstração.' }
  $nome = [Uri]::UnescapeDataString([string]$ctx.Request.Headers['X-Arquivo'])
  $ext = [IO.Path]::GetExtension($nome).ToLowerInvariant()
  if (@('.xls', '.xlsx') -notcontains $ext) { throw 'Envie a planilha do relatório (.xls ou .xlsx).' }
  # nome do arquivo só para deduzir competência/origem; sem caminho
  $nomeSeguro = ([IO.Path]::GetFileName($nome) -replace '[^\w\-\. ]', '_')
  $dir = Join-Path ([IO.Path]::GetTempPath()) ('central-' + [guid]::NewGuid().ToString('N'))
  New-Item -ItemType Directory -Path $dir | Out-Null
  $tmp = Join-Path $dir $nomeSeguro
  try {
    $fs = [IO.File]::Create($tmp); $ctx.Request.InputStream.CopyTo($fs); $fs.Close()
    $out = Join-Path $dir 'saida.txt'; $err = Join-Path $dir 'erro.txt'
    $p = Start-Process powershell.exe -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$scr`"", '-Arquivo', "`"$tmp`"", '-Local', "`"$((Get-ConfigFaturamento)['local_planilha_padrao'])`"") `
      -RedirectStandardOutput $out -RedirectStandardError $err -NoNewWindow -Wait -PassThru
    $saida = [IO.File]::ReadAllText($out, [Console]::OutputEncoding)
    if ($p.ExitCode -ne 0 -or -not $saida.Trim()) {
      $msg = ([IO.File]::ReadAllText($err, [Console]::OutputEncoding) -split "`n" | Where-Object { $_.Trim() } | Select-Object -First 1)
      throw "Não consegui ler a planilha. $msg"
    }
    $saida | ConvertFrom-Json
  } finally { Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue }   # a planilha (com nomes) não fica no PC
}

function Get-Dados {
  $painel = Get-ChildItem -LiteralPath (Join-Path $script:Raiz 'paineis') -Filter *.html -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1
  [ordered]@{
    demo      = $Demo
    hoje      = (Get-Date).ToString('dd/MM/yyyy')
    locais    = @(Get-Locais | Select-Object codigo, local, modo, dia_fechamento, pasta_laudos, ativo)
    envios    = @(Get-Envios | Select-Object -Property $ColEnvios)
    glosas    = @(Get-Glosas | Select-Object -Property ($script:ColunasGlosas + @(@{ n = 'competencia'; e = { $_._competencia } })))
    agenda    = @(Read-Tabela (Get-CaminhoLista 'agenda') | Select-Object -Property $ColAgenda)
    gastos    = @(Read-Tabela (Get-CaminhoLista 'gastos') | Select-Object -Property $ColGastos)
    repasses  = @(Read-Tabela (Get-CaminhoLista 'repasses') | Select-Object -Property $ColRepasses)
    extratos  = @(Read-Tabela (Get-CaminhoLista 'extratos') | Select-Object id, local, referencia, tipo, nf, valor_bruto, imposto, valor_profissional, observacao)
    fator     = $(try { [int](Get-ConfigFaturamento)['fator_clinica'] } catch { 2 })
    socio     = $(try { [string](Get-ConfigFaturamento)['socio'] } catch { '' }); nome_profissional = $(try { [string](Get-ConfigFaturamento)['nome_profissional'] } catch { '' })
    relatorios = @(Get-Relatorios)
    recebimentos = @(Read-Tabela (Join-Path $script:Raiz 'config\recebimentos.csv') | Select-Object local, origem, pago_ate, dia_pagamento, descricao)
    
    
    painel    = $(if ($painel) { $painel.Name } else { '' })
  }
}

function Open-Alvo($b) {
  switch ([string]$b.tipo) {
    'documento' {
      $doc = Get-Documentos | Where-Object { $_.nome -eq [string]$b.nome } | Select-Object -First 1
      if (-not $doc) { throw 'Documento não encontrado.' }
      Start-Process -FilePath (Join-Path (Join-Path $RaizCentral 'Documento-mestre') $doc.nome)
    }
    'pasta-laudos' {
      $c = Get-CaminhoPastaLaudos ([string]$b.codigo)
      if (-not $c -or -not (Test-Path -LiteralPath $c)) { throw 'Pasta de laudos não encontrada.' }
      Start-Process explorer.exe -ArgumentList "`"$c`""
    }
    'painel' {
      $p = Get-ChildItem -LiteralPath (Join-Path $script:Raiz 'paineis') -Filter *.html -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1
      if (-not $p) { throw 'Nenhum painel financeiro gerado ainda.' }
      Start-Process -FilePath $p.FullName
    }
    'faturamento' { Start-Process explorer.exe -ArgumentList "`"$(Join-Path $script:Raiz 'faturamento')`"" }
    'central'     { Start-Process explorer.exe -ArgumentList "`"$script:Raiz`"" }
    'claude'      { Start-Process 'https://claude.ai/projects' }
    default       { throw 'Ação desconhecida.' }
  }
}

# ---------- HTTP ----------
function Send-Bytes($ctx, [int]$status, [string]$tipo, [byte[]]$bytes) {
  $r = $ctx.Response
  $r.StatusCode = $status; $r.ContentType = $tipo
  $r.Headers['Cache-Control'] = 'no-store'
  $r.Headers['X-Content-Type-Options'] = 'nosniff'
  $r.ContentLength64 = $bytes.Length
  $r.OutputStream.Write($bytes, 0, $bytes.Length)
}
function Send-Json($ctx, $obj, [int]$status = 200) {
  $j = ConvertTo-Json -InputObject $obj -Depth 6 -Compress
  Send-Bytes $ctx $status 'application/json; charset=utf-8' ([Text.Encoding]::UTF8.GetBytes($j))
}
function Read-Corpo($ctx) {
  $sr = New-Object IO.StreamReader($ctx.Request.InputStream, [Text.Encoding]::UTF8)
  $t = $sr.ReadToEnd(); $sr.Close()
  if ($t) { $t | ConvertFrom-Json } else { $null }
}

function Invoke-Rota($ctx) {
  $req = $ctx.Request
  $host_ = ([string]$req.Headers['Host']).ToLowerInvariant()
  if ($host_ -ne "localhost:$Porta" -and $host_ -ne "127.0.0.1:$Porta") { Send-Bytes $ctx 403 'text/plain' ([Text.Encoding]::UTF8.GetBytes('Acesso negado')); return }
  $path = $req.Url.AbsolutePath
  $met = $req.HttpMethod

  if ($path -eq '/' -or $path -eq '/index.html') {
    $html = [IO.File]::ReadAllText((Join-Path $AppDir 'index.html'), [Text.Encoding]::UTF8).Replace('__TOKEN__', $Token)
    Send-Bytes $ctx 200 'text/html; charset=utf-8' ([Text.Encoding]::UTF8.GetBytes($html)); return
  }
  if ($path -match '^/marca/([\w\-]+\.(svg|png))$') {
    $arq = Join-Path (Join-Path $AppDir 'marca') $Matches[1]
    if (Test-Path -LiteralPath $arq) {
      $tipo = if ($Matches[2] -eq 'svg') { 'image/svg+xml' } else { 'image/png' }
      Send-Bytes $ctx 200 $tipo ([IO.File]::ReadAllBytes($arq)); return
    }
  }
  if (-not $path.StartsWith('/api/')) { Send-Bytes $ctx 404 'text/plain' ([Text.Encoding]::UTF8.GetBytes('Não encontrado')); return }
  if ($req.Headers['X-Token'] -ne $Token) { Send-Json $ctx @{ erro = 'Sessão expirada. Recarregue a página.' } 401; return }

  switch -Regex ("$met $path") {
    '^GET /api/dados$'        { Send-Json $ctx (Get-Dados); return }
    '^GET /api/pendencias$'   { Send-Json $ctx @{ pendencias = (Get-Pendencias) }; return }
    '^GET /api/laudos-info$'  { Send-Json $ctx @{ documentos = @(Get-Documentos); pastas = @(Get-PastasLaudos) }; return }
    '^POST /api/(agenda|gastos|repasses)$' {
      $nome = $Matches[1]; $b = Read-Corpo $ctx
      Send-Json $ctx @{ ok = $true; registro = (Save-Registro $nome $b) }; return
    }
    '^DELETE /api/(agenda|gastos|repasses)$' {
      $nome = $Matches[1]; $id = [string]$req.QueryString['id']
      if (-not $id) { throw 'Informe o id.' }
      Remove-Registro $nome $id; Send-Json $ctx @{ ok = $true }; return
    }
    '^POST /api/importar-relatorio$' { Send-Json $ctx @{ ok = $true; resumo = (Import-RelatorioPlanilha $ctx) }; return }
    '^POST /api/abrir$'       { Open-Alvo (Read-Corpo $ctx); Send-Json $ctx @{ ok = $true }; return }
  }
  Send-Json $ctx @{ erro = 'Rota desconhecida.' } 404
}

$url = "http://localhost:$Porta/"
$listener = New-Object Net.HttpListener
$listener.Prefixes.Add($url)
try { $listener.Start() } catch {
  Write-Host "A Central já está aberta (ou a porta $Porta está em uso). Abrindo o navegador..."
  if (-not $SemNavegador) { Start-Process $url }
  exit 0
}

Write-Host ''
Write-Host '  Central de Laudos aberta em' $url -ForegroundColor Cyan
if ($Demo) { Write-Host "  MODO DEMONSTRAÇÃO — dados de: $script:Raiz" -ForegroundColor Yellow }
Write-Host '  Deixe esta janela aberta enquanto usa o app. Para fechar: Ctrl+C ou feche a janela.'
Write-Host ''
if (-not $SemNavegador) { Start-Process $url }

try {
  while ($listener.IsListening) {
    $t = $listener.GetContextAsync()
    while (-not $t.AsyncWaitHandle.WaitOne(300)) { }
    $ctx = $t.GetAwaiter().GetResult()
    try { Invoke-Rota $ctx }
    catch {
      try { Send-Json $ctx @{ erro = $_.Exception.Message } 400 } catch { }
    }
    finally { try { $ctx.Response.Close() } catch { } }
  }
} finally { $listener.Stop(); $listener.Close() }
