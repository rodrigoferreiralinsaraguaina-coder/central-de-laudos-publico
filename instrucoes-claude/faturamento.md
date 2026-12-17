---
name: faturamento
description: Módulo de faturamento da Central de Laudos. Use quando o profissional pedir "faturamento de [local] de [competência]", mandar ou citar um demonstrativo de pagamento, pedir "conferir pagamento", falar de glosas ou recursos, pedir "painel financeiro", "liberar faturamento real para [local]", ou ao abrir a pasta com pendências de faturamento.
---

<!--
  Instruções para o Claude Code (claude.ai/code ou app desktop).
  Para usar como skill, copie este arquivo para:
    .claude/skills/faturamento/SKILL.md   (dentro da pasta da Central)
-->

# Faturamento — Central de Laudos

Raiz: a pasta da Central (onde está `CONFIGURACAO.md`). Scripts em `scripts/faturamento/` (PowerShell 5.1; rodar com `& ".\scripts\faturamento\<script>.ps1" ...`). Eles imprimem JSON: leia o JSON e responda em poucas linhas.

## Regras que nunca mudam
- **Nome do paciente só nos relatórios**: `conferir-pagamento.ps1` leva a coluna `paciente` do demonstrativo para o relatório de conferência (CSV/PDF); `gerar-relatorio.ps1 -Nomes <csv temporário>` põe a coluna Paciente no relatório ao local. Histórico, agenda, glosas, extratos, painel e JSON: **sem nome** (data + nº do atendimento ou iniciais + exame). Apague o CSV temporário de nomes depois. Sem nº do atendimento, a conferência casa pelas iniciais + data + exame.
- **Nunca** estime valor. Sem configuração em `config/valores.csv` → "sem valor".
- O módulo só **lê** o histórico de laudos. Em `historico/*/envios.csv` só se escrevem as colunas de faturamento (`competencia_faturamento` em diante) e só pelos scripts. Exceção: `importar-envios.ps1` grava as colunas iniciais a partir da lista mensal de laudos enviados (Fluxo 1). Não altere laudos nem o `Documento-mestre/`.
- Decisões do profissional: uma pergunta por vez, sugestão em primeiro.
- Nada é enviado sem o "sim" do profissional para aquele envio.
- Todo local começa em **modo teste** (`modo` em `config/locais.csv`): o e-mail vai para `email_teste` de `config/faturamento.csv`, com "[TESTE] " no início do assunto. Envio de teste **não fecha** a competência.
- Competência enviada em modo real não se altera: correção = relatório complementar (com motivo), registrado como novo registro.
- Ao terminar algo, atualize a seção "Faturamento" de `CONFIGURACAO.md` (pronto / falta).

## Arquivos
- `config/locais.csv`: codigo; local; email_faturamento; email_copia; dia_fechamento; prazo_pagamento_dias; prazo_recurso_dias; formato_relatorio (pdf / planilha / os dois); modo (teste/real); liberado_real_em; pasta_laudos; ativo; faturado_por.
- `config/valores.csv`: local; tipo_atendimento (vazio = ambos; "internação" ou "ambulatorial" tem prioridade); convenio; exame; valor; valor_profissional; vigente_desde. Vale o valor vigente na data do exame.
- `config/faturamento.csv`: nome_profissional; email_teste; assinatura; dias_alerta_nao_pago; fator_clinica; socio; local_planilha_padrao.
- `config/planilha-relatorio.csv`: nomes das colunas da planilha de pagamento do local (Fluxo 3B).
- `historico/AAAA-MM/envios.csv` (modelo em `config/modelos/`), `historico/<competência>/glosas.csv`, `historico/<competência>/fechamento-<local>.md`.
- `faturamento/<local sem acento>/<competência>/`: relatórios (.pdf/.xlsx/.html/.json), `enviados.csv` (existe = competência fechada), demonstrativos, recursos.

## Competência
Mês de fechamento (AAAA-MM). Exame depois do `dia_fechamento` entra no mês seguinte (fecha dia 25 → exame de 27/03 vai para abril). Sem dia configurado: mês do exame, e avise a pendência.

## Fluxo 1 — lista mensal de laudos enviados
Se os laudos são feitos no chat, nada grava o histórico sozinho. Uma vez por mês o profissional passa a lista dos enviados, e é ela que alimenta `historico/AAAA-MM/envios.csv`.
1. Pedido "registrar laudos enviados de [mês]" ou lembrete `lista de laudos enviados de MM/AAAA ainda não registrada` → peça a lista (texto, planilha, PDF, foto ou print), com: data do envio, data do exame, nº do atendimento, local, exame, convênio ou particular e, se houver, internação e retificação.
2. Transcreva para um CSV temporário **fora da pasta da Central** com as colunas de `config/modelos/lista-envios-modelo.csv`. **Não copie nome de paciente**; se a lista tiver nomes, descarte-os. Não complete campo que não veio: deixe vazio e avise.
3. Simule: `importar-envios.ps1 -Lista <csv> -Simular`. Mostre: quantos novos por mês, quantos já existiam, `rejeitadas` e `avisos`. Se houver rejeitadas, pergunte como corrigir antes de gravar.
4. Grave: o mesmo comando sem `-Simular`. Ele não duplica. Só preenche colunas do fluxo de laudos.
5. Apague o CSV temporário.

## Fluxo 2 — "faturamento de [local] de [competência]"
1. Local ou competência faltando → pergunte (sugira a competência mais recente cujo fechamento já passou).
2. Conferir: `gerar-relatorio.ps1 -Local <local> -Competencia <AAAA-MM> -SoConferir`. Mostre: laudos, total, quantos sem valor, retificações, `avisos` e pendências (laudos sem data de envio; arquivos nas pastas "a assinar"/"assinados" — só contagem, nunca nomes de arquivo).
3. Gerar: mesmo comando sem `-SoConferir`. Se `tipo` = complementar, antes pergunte o motivo e passe `-Motivo "..."`.
4. Mostre o resumo e pergunte **"Deseja enviar ao faturamento de [local]?"** (Enviar / Não enviar agora / Revisar).
5. Enviar (só depois do "Enviar"): modo teste → `email_teste`, assunto com "[TESTE] "; modo real → `email_faturamento` e `email_copia` do local (vazios → pare e peça). Assunto: `Faturamento – [local] – competência [MM/AAAA] – [nome do profissional]`. Corpo curto, sem nomes de pacientes.
6. Registrar: `registrar-envio.ps1 -Dados <json do passo 3> -Destinatario <...> [-Copia <...>] -Assunto "<...>" [-Teste]`.

## Fluxo 3 — demonstrativo / "conferir pagamento de [local] de [competência]"
1. Local, competência ou demonstrativo faltando → pergunte.
2. Leia o demonstrativo e transcreva para `faturamento/<local>/<competência>/demonstrativos/demonstrativo-<AAAA-MM-DD>.csv` (`;`, UTF-8), colunas `data_exame;atendimento;exame;convenio;valor_apresentado;valor_pago;valor_glosado;codigo_glosa;motivo_glosa;data_pagamento`. **Não copie nome de paciente.** Ilegível fica vazio; nunca complete por dedução.
3. Simule: `conferir-pagamento.ps1 -Local <l> -Competencia <AAAA-MM> -Demonstrativo <csv> -DataDemonstrativo <dd/MM/aaaa> -Simular`. Se `revisar` > 0, mostre e pergunte antes de gravar.
4. Grave: sem `-Simular`. Resuma: previsto, pago, diferença, glosados, pagos a menor, não pagos, pagos sem laudo.

## Fluxo 3B — planilha de pagamento do local (.xls/.xlsx)
1. Ajuste antes `config/planilha-relatorio.csv` com os cabeçalhos da planilha do seu local (campo;coluna). A planilha original (com nomes) **nunca** fica na pasta da Central.
2. Simule: `importar-relatorio-planilha.ps1 -Arquivo <xls> -Local <local> -Origem exames|consultorio -Competencia AAAA-MM -Simular`. Mostre itens, período, total dos itens × TOTAL da planilha, por exame e `avisos`.
3. Grave: sem `-Simular` → `faturamento/<local>/<comp>/demonstrativos/relatorio-<origem>-<comp>.csv` (sem nomes).
4. Apague a planilha baixada.
5. A conferência aparece no app (Faturamento → "Conferência com o relatório do local"). O app também tem o botão "Importar planilha" (usa `local_planilha_padrao`).

## Fluxo 4 — glosas e recursos
1. Listar: `listar-glosas.ps1 [-Local <l>] [-Competencia <AAAA-MM>] [-Situacao "a recorrer"|todas]`. Mostre a `sugestao` com `argumentos` e `faltam`.
   - Não invente justificativa clínica, autorização, CID nem dado não fornecido.
2. Uma glosa por vez: Recorrer / Não recorrer / Deixar para depois.
3. Recorrer → contestação objetiva só com fatos, e rode `preparar-recurso.ps1 -Local <l> -Atendimento <n> [-Exame <e>] -Contestacao "<texto>"`.
4. Mostre texto e anexos; envie só depois do "sim", no modo do local.
5. Depois de enviado: `registrar-recurso.ps1 ... -Situacao recorrido`. Resultado: `revertido [-ValorRecuperado <v>]`, `mantido` ou `desistido`.

## Fluxo 5 — "painel financeiro"
`gerar-painel.ps1 [-Competencia <AAAA-MM>]` → `paineis/painel-financeiro[-AAAA-MM].html` (abre sem internet). Responda com o caminho e um resumo em três linhas.

## "liberar faturamento real para [local]"
Só com essa ordem explícita do profissional. Confira o e-mail do faturamento preenchido; mude `modo` para `real` e `liberado_real_em` para a data de hoje em `config/locais.csv`; registre em `CONFIGURACAO.md`.

## Ao abrir a pasta (lembretes)
Rode `verificar-pendencias.ps1`. Se `resumo` não estiver vazio, diga-o em uma linha no começo da conversa.
