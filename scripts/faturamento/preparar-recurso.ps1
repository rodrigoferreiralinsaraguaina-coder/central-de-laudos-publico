<#
  Prepara o recurso de uma glosa: texto (TXT e PDF), cópia do laudo e comprovante de envio (do histórico).
  Uso:
    .\preparar-recurso.ps1 -Local "Local A" -Atendimento A1003 [-Exame ETE] [-Competencia 2026-11] -Contestacao "texto da contestação"
  A contestação é escrita pelo Claude SÓ com fatos da Central ou fornecidos pelo profissional (nada clínico inventado).
  Nada é enviado aqui. Pasta: faturamento/<local>/<competência>/recursos/recurso-<atendimento>-<exame>/
#>
param(
  [Parameter(Mandatory)] [string]$Local,
  [Parameter(Mandatory)] [string]$Atendimento,
  [string]$Exame = '',
  [string]$Competencia = '',
  [Parameter(Mandatory)] [string]$Contestacao
)
. (Join-Path $PSScriptRoot 'lib.ps1')
$loc = Find-Local $Local
if (-not $loc) { throw "Local '$Local' não está em config/locais.csv." }
$comp = if ($Competencia) { ConvertTo-Competencia $Competencia } else { '' }
$g = Find-Glosa $loc $Atendimento $Exame $comp
$comp = $g._competencia
$cfg = Get-ConfigFaturamento
$medico = if ($cfg['assinatura']) { $cfg['assinatura'] } else { 'NOME_DO_PROFISSIONAL' }
$chave = Get-ChaveExame $g.data_exame $g.atendimento $g.exame
$e = Find-Envio $loc $chave
$avisos = New-Object Collections.ArrayList

$seguro = ((Remove-Acento "$($g.atendimento)-$($g.exame)") -replace '[^A-Za-z0-9_-]', '_')
$pasta = Join-Path (Get-PastaFaturamento $loc $comp) "recursos\recurso-$seguro"
New-Item -ItemType Directory -Force -Path $pasta | Out-Null
$anexos = New-Object Collections.ArrayList

# laudo (copiado com nome sem dados do paciente)
$laudo = if ($e) { Find-ArquivoLaudo $loc $e.arquivo_laudo } else { $null }
if ($laudo) {
  $dest = Join-Path $pasta ("laudo-$seguro" + [IO.Path]::GetExtension($laudo))
  Copy-Item -LiteralPath $laudo -Destination $dest -Force
  [void]$anexos.Add($dest)
} else { [void]$avisos.Add('Arquivo do laudo não localizado: anexe manualmente ou informe onde está.') }

# comprovante de envio (gerado a partir do histórico da Central)
$envFat = Read-Tabela (Join-Path (Get-PastaFaturamento $loc $comp) 'enviados.csv') | Where-Object { $_.chave -eq $chave } | Select-Object -First 1
$linhasComp = @()
if ($e) {
  $linhasComp += "<tr><th>Data do exame</th><td>$(ConvertTo-Html $g.data_exame)</td></tr>"
  $linhasComp += "<tr><th>Nº do atendimento</th><td>$(ConvertTo-Html $g.atendimento)</td></tr>"
  $linhasComp += "<tr><th>Exame</th><td>$(ConvertTo-Html $g.exame)</td></tr>"
  $linhasComp += "<tr><th>Local</th><td>$(ConvertTo-Html $loc.local)</td></tr>"
  $linhasComp += "<tr><th>Convênio</th><td>$(ConvertTo-Html $g.convenio)</td></tr>"
  $linhasComp += "<tr><th>Laudo enviado em</th><td>$(if ($e.data_envio) { ConvertTo-Html $e.data_envio } else { 'não registrado' })</td></tr>"
  $linhasComp += "<tr><th>Destinatário do laudo</th><td>$(if ($e.destinatario) { ConvertTo-Html $e.destinatario } else { 'não registrado' })</td></tr>"
  if ($envFat) { $linhasComp += "<tr><th>Incluído na relação de faturamento</th><td>enviada em $(ConvertTo-Html $envFat.enviado_em) ($(ConvertTo-Html $envFat.relatorio)) — competência $(Format-Competencia $comp)</td></tr>" }
  $htmlC = @"
<!doctype html><html lang="pt-BR"><head><meta charset="utf-8"><title>Comprovante de envio</title><style>
@page { size: A4; margin: 18mm; } body { font-family: Arial, sans-serif; font-size: 11pt; }
h1 { font-size: 14pt; } table { border-collapse: collapse; width: 100%; } th, td { border: 1px solid #bbb; padding: 5px 7px; text-align: left; }
th { background: #eee; width: 38%; } .n { font-size: 9pt; color: #555; margin-top: 6mm; }
</style></head><body><h1>Registro de envio do laudo</h1>
<p>$(ConvertTo-Html $medico) · Ecocardiografia</p><table>$($linhasComp -join '')</table>
<p class="n">Extraído do histórico de envios da Central de Laudos em $(Get-Date -Format 'dd/MM/yyyy'). O e-mail original de envio permanece na caixa de enviados.</p>
</body></html>
"@
  $hc = Join-Path $pasta 'comprovante-envio.html'
  [IO.File]::WriteAllText($hc, $htmlC, $script:Utf8B)
  $pc = Join-Path $pasta "comprovante-envio-$seguro.pdf"
  Convert-HtmlParaPdf $hc $pc; Remove-Item -LiteralPath $hc -Force
  [void]$anexos.Add($pc)
  if (-not $e.data_envio) { [void]$avisos.Add('O histórico não tem data de envio deste laudo.') }
} else { [void]$avisos.Add('Laudo não está no histórico: não há comprovante de envio.') }

# texto do recurso
$vg = ConvertTo-Valor $g.valor_glosado
$texto = @"
Ao setor de faturamento — $($loc.local)

Assunto: Recurso de glosa — atendimento $($g.atendimento) — $($g.exame) — competência $(Format-Competencia $comp)

Solicito a revisão da glosa abaixo:

- Nº do atendimento: $($g.atendimento)
- Data do exame: $($g.data_exame)
- Exame: $($g.exame)
- Convênio: $($g.convenio)
- Valor previsto: $(Format-Valor (ConvertTo-Valor $g.valor_previsto))
- Valor pago: $(Format-Valor (ConvertTo-Valor $g.valor_pago))
- Valor glosado: $(Format-Valor $vg)
- Glosa (como consta no demonstrativo): $($g.codigo_motivo_glosa)

Contestação:
$Contestacao

Anexos: $(if ($anexos.Count) { ($anexos | ForEach-Object { Split-Path $_ -Leaf }) -join '; ' } else { 'nenhum' }).

Solicito a reversão da glosa e o pagamento de $(Format-Valor $vg).

Atenciosamente,
$medico
Cardiologista · Ecocardiografia
"@
$txt = Join-Path $pasta "recurso-$seguro.txt"
[IO.File]::WriteAllText($txt, $texto, $script:Utf8B)
$htmlR = "<!doctype html><html lang='pt-BR'><head><meta charset='utf-8'><title>Recurso de glosa</title><style>@page{size:A4;margin:20mm}body{font-family:Arial,sans-serif;font-size:11pt;line-height:1.5;white-space:pre-wrap}</style></head><body>$(ConvertTo-Html $texto)</body></html>"
$hr = Join-Path $pasta 'recurso.html'
[IO.File]::WriteAllText($hr, $htmlR, $script:Utf8B)
$pr = Join-Path $pasta "recurso-$seguro.pdf"
Convert-HtmlParaPdf $hr $pr; Remove-Item -LiteralPath $hr -Force

[ordered]@{
  local = $loc.local; competencia = $comp; atendimento = $g.atendimento; exame = $g.exame; modo = $loc.modo
  assunto = "Recurso de glosa – $($loc.local) – atendimento $($g.atendimento) – $($g.exame) – $medico"
  pasta = $pasta; texto = $txt; pdf = $pr; anexos = @($anexos); avisos = @($avisos)
} | ConvertTo-Json -Depth 4
