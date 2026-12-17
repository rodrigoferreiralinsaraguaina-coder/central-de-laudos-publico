# Central de Laudos

Kit para organizar **laudos de ecocardiograma feitos com o Claude** e o **faturamento** desses laudos num consultório. Tudo roda no seu próprio computador Windows, sem servidor na internet e sem instalar programas.

> ⚠️ **Aviso importante:** todo laudo gerado com estas instruções é um **rascunho**. Ele só vale depois de **revisado, corrigido e assinado pelo médico responsável**. A ferramenta não substitui o julgamento clínico.

---

## O que tem aqui

| Parte | Para que serve |
|---|---|
| `Documento-mestre/` | Os 4 textos de instruções que você coloca num **Projeto do Claude** (claude.ai) para gerar laudos de ETT, ETE e ecoestresse a partir do ditado e das fotos da tela do aparelho. |
| `app/` | Um painel local (abre no navegador, em `http://localhost:8765`) com Agenda, Laudos, Faturamento e Financeiro. |
| `scripts/faturamento/` | Scripts em PowerShell que registram laudos enviados, geram relatórios de faturamento (PDF/planilha), conferem pagamentos, controlam glosas e recursos e geram o painel financeiro. |
| `instrucoes-claude/faturamento.md` | Roteiro para o **Claude Code** conduzir o faturamento por conversa. |
| `config/` | Seus cadastros: locais, valores, recebimentos e dados do profissional. |
| `demonstracao/` | Dados **100% fictícios** para você ver o app funcionando antes de configurar. |

---

## Requisitos

- Windows 10 ou 11, com o **Windows PowerShell 5.1** (já vem no Windows).
- **Microsoft Edge** (usado para gerar os PDFs dos relatórios).
- **Microsoft Excel** (usado só para gerar planilhas `.xlsx` e ler a planilha de pagamento do local). Sem Excel, o resto funciona.
- Uma conta no **Claude** (claude.ai) para os laudos. O Claude Code é opcional, só para o faturamento por conversa.

---

## Instalação

1. Copie a pasta inteira para um lugar só seu, por exemplo `Documentos\Central de Laudos`.
   **Não** coloque a pasta num local compartilhado: ela vai guardar dados de atendimentos.
2. Pronto: não há nada para instalar.

> **Se você clonou com git:** os CSVs de `config/` e `consultorio/` vêm como modelos em branco. Antes de preenchê-los, rode uma vez, dentro da pasta, para o git nunca enviar os seus dados:
> ```powershell
> git update-index --skip-worktree config/faturamento.csv config/locais.csv config/valores.csv config/recebimentos.csv config/planilha-relatorio.csv consultorio/agenda.csv consultorio/gastos.csv consultorio/repasses.csv consultorio/extratos.csv
> ```
> As pastas `historico/`, `faturamento/` e `paineis/` e os arquivos de laudo, imagem e áudio já são ignorados pelo `.gitignore`.

### Ver a demonstração primeiro
Dê dois cliques em `app\abrir-demonstracao.bat`. O navegador abre em `http://localhost:8766` com dados fictícios. Para fechar, feche a janela preta do PowerShell.

> Se o Windows bloquear o `.bat` ("o Windows protegeu o computador"), clique em **Mais informações → Executar assim mesmo**. Isso acontece com arquivos baixados.

---

## Configuração (uma vez)

Abra os arquivos de `config/` no Bloco de Notas ou no Excel (formato CSV, separado por `;`, codificação UTF-8). Cópias em branco ficam em `config/exemplo/`.

1. **`config/faturamento.csv`**
   - `nome_profissional`: troque `NOME_DO_PROFISSIONAL` pelo seu nome (aparece na saudação do app).
   - `assinatura`: troque `NOME_DO_PROFISSIONAL · CRM_AQUI` pelo seu nome e CRM (aparece nos relatórios de faturamento).
   - `email_teste`: seu e-mail. No **modo teste**, todo envio vai só para ele.
   - `fator_clinica`: `1` se você trabalha sozinho; `2` se divide meio a meio com um sócio (a visão "Clínica" multiplica a sua parte).
   - `socio`: nome do sócio, se houver (opcional).
   - `local_planilha_padrao`: código do local cuja planilha de pagamento você importa pelo app (opcional).
2. **`config/locais.csv`**: uma linha por local onde você faz exames (código de 3 letras, nome, e-mail do faturamento, dia de fechamento, prazos, modo `teste`/`real`, pasta dos laudos).
3. **`config/valores.csv`**: quanto cada exame vale por local e convênio, a partir de uma data. **Valor vazio = "sem valor"** (nada é estimado).
4. **`config/planilha-relatorio.csv`**: só se o local mandar planilha de pagamento. Escreva o nome de cada coluna como aparece na planilha.
5. **`Documento-mestre/01_REGRAS_COMUNS_E_INSTRUCOES.txt`**: preencha a PARTE B, seções 1 a 4 (seu nome, CRM, RQE, locais, pastas, formato de entrega). No arquivo 03, a "CONFIGURAÇÃO DO MÉDICO" também tem campos `[ ]` para preencher.
6. Veja também `CONFIGURACAO.exemplo.md`, um checklist do que falta.

---

## Uso

### Laudos (no Claude)
1. Em claude.ai, crie um **Projeto** (ex.: "Laudos de ecocardiograma").
2. Envie os 4 arquivos de `Documento-mestre/` para os arquivos do Projeto.
3. Cole a PARTE A do arquivo 01 no campo **Instruções** do Projeto.
4. Numa conversa do Projeto, mande o ditado e as fotos da tela do aparelho. O Claude lista as pendências, você responde e ele gera o laudo.
5. **Revise tudo** antes de assinar.

### Painel (app)
Dê dois cliques em `Abrir Central de Laudos.bat`. O app só funciona neste computador (`localhost`) e grava apenas a agenda, as despesas e os recebimentos em `consultorio/`.

### Faturamento (scripts ou Claude Code)
- Com o Claude Code: copie `instrucoes-claude/faturamento.md` para `.claude/skills/faturamento/SKILL.md` dentro da pasta e peça, por exemplo, "faturamento do local AAA de 2026-12".
- Sem o Claude Code: rode os scripts direto no PowerShell. Cada um explica o uso nas primeiras linhas, por exemplo:
  ```powershell
  .\scripts\faturamento\gerar-relatorio.ps1 -Local "Local Exemplo A" -Competencia 2026-12 -SoConferir
  ```
- Todo local começa em **modo teste**. Só mude para `real` quando tiver conferido os relatórios.

---

## Personalização

- **Cores do app:** no início de `app/index.html` (variáveis `--accent`, `--bg` etc.).
- **Logotipo:** troque `app/marca/logo-claro.svg`, `logo-escuro.svg` e `icone.svg` pelos seus (mesmos nomes).
- **Regras dos laudos:** edite os arquivos do `Documento-mestre/` e envie de novo ao Projeto do Claude. Registre as decisões novas nas seções "NOVAS DECISÕES".
- **Tipos de exame/convênios:** listas no `app/index.html` (`TIPOS`, `CONVENIOS`) e em `config/valores.csv`.

---

## Cuidados com dados de pacientes (LGPD)

- **Nunca** compartilhe as pastas `config/`, `consultorio/`, `historico/`, `faturamento/`, `paineis/` nem as pastas de laudos. O `.gitignore` já bloqueia essas pastas e os formatos de laudo, imagem e áudio, caso você use git.
- O app e os scripts foram feitos para **não gravar nome de paciente** no histórico (usam nº do atendimento ou iniciais). Só os relatórios enviados ao local podem trazer o nome, quando você pede.
- Os **nomes dos arquivos de laudo** têm o nome e a data de nascimento do paciente: mantenha essas pastas protegidas.
- Ao usar o Claude, siga a política da sua instituição sobre envio de dados de pacientes a serviços de IA.
- Planilhas de pagamento com nomes são lidas e descartadas. Não as guarde dentro da pasta da Central.
- Faça backup criptografado. Não use pastas sincronizadas e compartilhadas com outras pessoas.

---

## Licença e conteúdo de terceiros

**Nenhuma licença foi escolhida ainda.** Sem uma licença, outras pessoas não têm permissão formal para reutilizar o código. Escolha uma antes de publicar.

Pontos de atenção antes de redistribuir:
- `Documento-mestre/02_ETT_TRANSTORACICO_COMPLETO.txt`, **PARTE B**: é um **modelo-base genérico**, escrito do zero para esta versão a partir de diretrizes publicadas (ASE/EACVI, ESC/ERS). Os cortes e as frases marcadas `[MODELO]` precisam ser conferidos pelo médico antes do uso.
- Os textos clínicos seguem diretrizes publicadas (ASE/EACVI, ESC 2024, SBC). As frases são de redação própria, mas confira se nada foi copiado literalmente de material com direitos reservados.
- O template HTML do ecoestresse (arquivo 04, PARTE B) usa a fonte **Inter** (licença SIL Open Font License) por nome. Nenhum arquivo de fonte vai junto.
- "Philips", "GE", "Affiniti", "Vivid", "Adobe Acrobat", "Microsoft Excel/Edge" e "Claude" são marcas dos seus donos e aparecem só como referência.
