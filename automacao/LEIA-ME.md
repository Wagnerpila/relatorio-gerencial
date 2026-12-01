# Automação Power BI → Relatório Gerencial GMA

A planilha principal fica no **SharePoint** (OneDrive de w.mendes) e continua **.xlsx** (sem macros).
O botão **ATUALIZAR DADOS POWER BI** (aba Capa) é um link `gma-atualizar:executar`: no computador onde
a automação está instalada, o clique roda `executar.py`, que busca os dados no Power BI em **segundo plano**
e grava direto na planilha. O OneDrive/AutoSave envia ao SharePoint.

Como a planilha é localizada (em ordem):
1. já aberta no Excel desktop deste PC → grava nela;
2. cópia sincronizada pelo OneDrive (o link é convertido na pasta local automaticamente);
3. `planilha_local` em `local.json` (caminho manual, se precisar);
4. o próprio link https (exige Office conectado à conta Klabin).

Antes de gravar é salvo um backup em `backups\` (guarda os 15 últimos).

## Instalação (uma vez em cada computador que vai rodar)
Requisitos: Python 3.10+, Excel desktop **ativado**, acesso aos relatórios Power BI.
1. Copie a pasta `automacao` para o PC (ex.: `C:\AutomacaoGMA`). Se mudar a pasta depois, rode o INSTALAR de novo.
2. Execute `INSTALAR.bat`:
   - instala as bibliotecas e o navegador da automação;
   - **login único** da Microsoft: conta Klabin e **Sim** em *"Continuar conectado?"*;
   - pede o **link da planilha no SharePoint** e pergunta se cria o botão
     (**S** no primeiro PC; **N** nos outros, porque o botão já está na planilha).
3. No outro PC, a planilha precisa estar acessível: sincronize a pasta pelo OneDrive
   (*Adicionar atalho a Meus arquivos* + sincronizar) ou deixe o Office conectado à conta Klabin.

## Uso
Abra a planilha no **Excel desktop** (no SharePoint: *Abrir no aplicativo da área de trabalho*) e clique no botão.
O Excel pode mostrar um aviso de segurança sobre o link: clique **Sim**. Confirme o período; ao final aparece a mensagem com o resumo.
No Excel pela web o navegador pergunta se pode abrir o aplicativo: permita (só funciona num PC com a automação instalada). O período é calculado pelo dia do clique:

| Clique | Período capturado | Grava em |
|---|---|---|
| Terça a domingo | 01 do mês 00:00 → agora | coluna do mês |
| Segunda-feira | 01 do mês 00:00 → domingo anterior 23:59 (fecha a semana) | coluna do mês |
| Semana que cruza meses | mês anterior completo + mês novo até o fim do período | cada parte na coluna do seu mês |

A coluna do mês guarda o **acumulado do mês** até o fim da semana (mesmo critério já usado na planilha).
Datas manuais podem ser postas na aba **Automação** (B4/B5); valem para **uma** execução.

O resultado de cada aba (OK / PENDENTE / SEM_ACESSO / ERRO) fica registrado na aba **Automação**.

## O que é atualizado automaticamente (41 regras)
- **Disponibilidade** (relatório Disponibilidade): PMAD COMUM, L1–L7, DIG. HW/SW, BRANQ. HW/SW, BCTMP,
  DIG./L KRAFT 1-2, EVAP., CDR, CAUST., FORNO CAL, CDF, TG, ETA, ETE, Dióxido, Gaseificação,
  Ácido Sulfúrico, Sulfato de Potássio, Tall Oil → linha REAL.
- **Gestão Notas** (relatório Notas): emitidas e encerradas por área (MFIP = MFIP + PMAD).
- **Notas Pendentes** (relatório Pendentes MII): pendentes por área × aprovador.

## Pendentes (configurados, mas sem regra automática ainda)
Ver `config.json` → regras com `"pendente": true` e o campo `obs`:
Acidentes, Ações no Plak, Treinamentos, Histórico de equipamentos, RI, Backlog (recorte por área),
Desvio de ponto (**sem acesso** nesta conta), Horas Extras e Custos (sem link Power BI), Card's (Power Apps).

## Completar as regras no computador do colaborador (que tem todos os acessos)
1. `DESCOBRIR.bat` → vasculha todos os relatórios e salva tudo em `descoberta\`.
2. `python mapear.py "planilha.xlsx" NOV` → cruza os valores já preenchidos com os dados capturados
   e sugere relatório/visual/medida/categoria de cada linha (`descoberta\mapeamento.txt`).
3. Acrescente as regras em `gerar_config.py` e rode `python gerar_config.py "planilha.xlsx"`.

## Problemas comuns
- **SEM_ACESSO – execute LOGIN.bat**: a sessão Microsoft expirou → rode `LOGIN.bat`.
- **Sem permissão**: a conta não tem acesso ao relatório (o robô nunca clica em "Solicitar acesso").
- **Tempo esgotado**: veja o print salvo em `prints\`.
- Log da última execução: `ultimo_log.txt`.
- **Clique no botão não faz nada**: rode o INSTALAR.bat neste PC (registra o protocolo). Teste: `start gma-atualizar:ping` cria `ping.txt`.
- **Não consegui abrir a planilha**: confira se o OneDrive está sincronizando o arquivo ou ajuste `planilha_local` em `local.json`.

## Arquivos
| Arquivo | Função |
|---|---|
| `pbi_engine.py` | Motor: navegador oculto, captura das consultas do Power BI e reescrita do período |
| `atualizar.py` | Executa as regras do `config.json` e gera o resultado para a macro |
| `config.json` / `gerar_config.py` | Regras aba → relatório → visual → linha |
| `descobrir.py` / `mapear.py` | Vasculhar relatórios e mapear automaticamente |
| `executar.py` | Ação do botão: período, captura, backup, gravação na planilha e mensagens |
| `planilha.py` | Localiza/abre a planilha do SharePoint e grava os valores (Excel COM) |
| `instalar_botao.py` | Registra o protocolo `gma-atualizar:` no PC e cria o botão na planilha |
| `local.json` | Link da planilha neste PC |
| `AtualizacaoPowerBI.bas` | (antigo, não usado) macro da versão .xlsm |
| `login.py` / `LOGIN.bat` | Login único |

## Painel GMA (apresentação)

- A cada clique em **ATUALIZAR DADOS POWER BI**, a automação também gera `Painel GMA <ano>.html`
  na mesma pasta da planilha (OneDrive sincronizado → SharePoint) e uma cópia em `automacao/painel/`.
- Na Capa, o botão **ABRIR PAINEL GMA (APRESENTAÇÃO)** aponta para o painel no SharePoint.
- Gerar manualmente: `python painel.py "<planilha.xlsx>" "<saida.html>"`.
- Layout: `painel_modelo.html` (dados entram no marcador `/*__DADOS__*/`).
- No painel: escolher mês e área (GMA/MFIP/MREC/MUPQ/TURNO), marcar os slides que entram na
  apresentação, editar títulos e comentários (ficam salvos no navegador), ajustar metas,
  ▶ Apresentar (tela cheia, ← →), PDF e "Salvar cópia" (HTML já com as edições).

### Interatividade e slides personalizados (28/11/2026)
- Clique numa barra/ponto/mês de qualquer gráfico: o painel inteiro passa a mostrar aquele mês.
  Clique na legenda: mostra/oculta a série. Tabela do RI: clique na área. Mapa de disponibilidade:
  clique na célula (máquina + mês).
- **＋ Novo slide** (barra lateral): slide em grade (1–4 colunas × 1–3 linhas) com blocos de
  Texto, Imagem/print (Ctrl+V cola o print), Vídeo (YouTube/Stream/SharePoint/.mp4), Power BI,
  Gráfico da planilha, Indicador (KPI com meta) e Página web.
- Bloco **Power BI**: "ao vivo" (relatório interativo embutido; precisa abrir o painel no
  navegador, não na pré-visualização do SharePoint) ou "dados lidos pela automação": o link é lido
  na próxima atualização e você escolhe o visual/tabela e se mostra como tabela ou barras.
- **Layout ▾ › Salvar layout** grava `painel_layout.json`. Salve na pasta "OneDrive - Klabin" (a do
  painel): a automação publica seus slides no painel do SharePoint e lê os links de Power BI colados.
- Dados extras fixos (config `extras_painel`): qualidade do registro de notas do Turno (MRC) e lista
  de notas sem RI. Ficam em `painel_extras.json`.

### RI (aba RI)
- Regra `ri`: por área (filtro CTM.ÁREA), % semanal = 1 − notas encerradas sem retorno de informação
  ÷ notas encerradas (semana do Power BI, domingo a sábado), arredondado a 1%; mês = média das semanas.


## Painel – novidades (28/11/2026)
- **Botões da Capa** agora são células com link (M18 e M21): funcionam no Excel desktop e no Excel web
  (no web, formas só eram selecionadas). O ATUALIZAR só roda no PC com a automação instalada.
- **Power BI › Print atualizado pela automação** (padrão): relatórios de apps (/apps/) não aceitam ser
  embutidos ("Solicitar acesso" mesmo com permissão). A cada atualização a automação abre o relatório com o
  login do PC e grava um print (`painel_extras.json`, campo `print`). Clique no print abre o relatório.
- **Indicador (KPI) › Estilo**: medidor, velocímetro com faixas, anel, anel segmentado, número grande + meta +
  meses, total com barra de progresso, comparar áreas (mini-anéis, clicáveis).
- **Gráfico da planilha**: colunas, empilhadas, linha, área, barras horizontais (ranking do mês: máquinas na
  Disponibilidade, séries ou áreas), rosca (composição do mês), tabela.
- **PDF (página)**: escolhe o arquivo e a página; vira imagem no painel. Usa pdf.js da internet (jsdelivr/unpkg)
  só no momento da edição. PDFs ≤ 2,5 MB ficam guardados para trocar a página depois.
- `extras_painel` inclui a Matriz de Conhecimento (id `pbi_f127b85d_34707ecf024364a20c19`, o mesmo id que um
  bloco com esse link gera).
- **Página web interativa**: dentro do slide dá para clicar, rolar e navegar (zoom 50–100%); “⤢ Tela grande”
  abre a página interativa sobre o painel; “Abrir ↗” abre em nova aba. Modo “Cartão com print”: mostra um print
  (imagem escolhida ou print tirado pela automação: id `web_<djb2 da url>`) e abre interativa ao clicar.
  Sites que proíbem ser embutidos (Google, Microsoft 365 etc.) só abrem pelo “Abrir ↗”.
- **O painel é aberto sempre pelo navegador** (file:///…/OneDrive - Klabin/Painel GMA 2026.html), não pelo
  visualizador do SharePoint. Botão da Capa M21 = `gma-atualizar:painel` → `executar.py` abre o arquivo
  sincronizado no navegador padrão (funciona no Excel desktop e web, no PC com a automação instalada).
- **Salvar layout automático**: no 1º “Layout ▸ Salvar layout” escolha `painel_layout.json` na pasta
  “OneDrive - Klabin”; o navegador lembra o arquivo (IndexedDB) e cada edição é gravada sozinha. Ao reabrir o
  painel, o 1º clique em “Salvar layout” reautoriza a gravação.
- **HTML do OneDrive (interativo)**: caminho do .html (Shift+clique direito › Copiar como caminho). Pelo navegador
  abre o próprio arquivo (sempre a versão atual, links internos funcionam). A automação também embute uma cópia
  gzip (`<script id="htmls">`, procura pelo nome nas pastas OneDrive*, a mais recente) para outros PCs.
