# ImportaExcel

Ferramenta em Delphi XE7 para importar planilhas (Excel ou CSV) para a base Firebird do **ADMERP**. Cada linha da planilha é validada antes de ser gravada. A gravação pode ser feita direto no banco `.FDB` ou num script `.SQL`/`.TXT` para executar depois.

## Tipos de importação

| Tipo | Tabela principal | Observação |
|---|---|---|
| Clie/Forn | `CLIEFORN` | Cadastra também o grupo de cliente (`GRUPO_CLIENTE`) quando informado pela descrição |
| Transportadoras | `TRAN` | Cadastro principal e placas; a aba de adicionais CT-e/MDF-e não é importada |
| Grupos | `GRUP_PROD` | |
| SubGrupos | `SUB_GRUP_PROD` | |
| Marcas | `MARCA` | |
| Produtos | `PROD` | Inclui tributos (`PROD_TRIBUTOS`), custos e estoque |
| Grades | `GRADE`, `GRADE_LINHA`, `GRADE_COLUNA` | Liga o produto à grade e lança o estoque por tamanho/cor (`GRADE_LANCAMENTO`, `GRADE_ESTOQUE`, ajuste em `GRAD_AJUS` e `PROD_AJUS`). Os produtos precisam ter sido importados antes |
| Títulos a Pagar | `TITUP` | Inclui baixas (`BTITUP`); pode cadastrar o fornecedor quando não existir |
| Títulos a Receber | `TITUR` | Inclui baixas (`BTITUR`); pode cadastrar o cliente quando não existir |
| CUSTOM | informada na tela | Importa colunas com o mesmo nome dos campos da tabela informada em **Nome tabela CUSTOM** |

As colunas aceitas por cada tipo, na ordem recomendada, aparecem em **Carregar > Colunas**. Na lista, `Ctrl+C` copia o nome da coluna selecionada.

## Como usar

1. Em **Dados Origem**, selecione a planilha (`.xlsx`, `.xls` ou `.csv`). A primeira linha precisa ser o cabeçalho com os nomes das colunas.
2. Em **Dados Destino**, informe a base `.FDB` ou um arquivo `.SQL`/`.TXT`. O botão **Usar caminho padrão** aponta para `C:\ADMERP\DADOS.FDB`.
3. Escolha o tipo de importação.
4. Confira e ajuste os dados na grade, se precisar (menu **Editar** e clique direito na grade).
5. Clique em **Importar**.

### Validação e erros

- A importação é linha a linha, a partir de **Iniciar da linha**.
- Se uma linha tiver valor inválido, a importação para nela e mostra todos os problemas da linha de uma vez. As linhas anteriores ficam gravadas.
- O campo **Iniciar da linha** fica na linha que parou: corrija o valor e clique em **Importar** de novo para continuar dali, sem duplicar as anteriores.
- Colunas com nome não reconhecido geram um aviso antes de começar, com a opção de continuar ignorando essas colunas. Na grade, o nome dessas colunas fica em vermelho e aparece na barra de status; **Carregar > Reconhecer nomes das colunas** (`Ctrl+R`) troca nomes comuns pelo nome aceito (ex.: `Descrição` → `DESCR`, `EAN` → `CODI_BARRA`, `Razão Social` → `NOME`, `Vencimento` → `VENC`) e sugere o nome parecido quando há erro de digitação (ex.: `CODI_BARRA67` → `CODI_BARRA`), sempre pedindo confirmação.
- **Editar > Validar planilha** (`F9`) confere todas as linhas sem gravar nada (a importação roda num script temporário, sem backup) e lista todos os erros de uma vez. As linhas com erro ficam destacadas; no relatório, **Ir para a linha** (ou duplo clique) leva à linha na grade.
- Ao final, o generator da tabela é ajustado para o maior código existente (no script, o comando vai no final do arquivo).

### Modo Update

Para alterar cadastros existentes em vez de incluir novos, clique com o botão direito no cabeçalho da coluna que será a chave e escolha **Update**. A coluna fica em azul e aparece em **Colunas Update**. Cada linha altera os registros que correspondem à chave; as demais colunas são os campos atualizados.

### Grades

Uma planilha só, com uma linha por combinação do produto (tamanho, ou tamanho e cor):

| Coluna | Uso |
|---|---|
| PROD | Código do produto (obrigatória) |
| EMPR | Empresa onde o estoque aparece (padrão 1) |
| GRADE | Código ou descrição da grade. Pela descrição, a grade é cadastrada se não existir |
| TIT_LINHA / TIT_COLUNA | Títulos usados ao cadastrar a grade (ex.: TAMANHO e COR) |
| LINHA | Tamanho (obrigatória) |
| COLUNA | Cor (opcional). Sem ela, a grade é de uma dimensão e usa a coluna UNICO |
| QTD ou EST / MAX | Saldo final da combinação: QTD vale para o estoque fiscal e o físico; EST só fiscal e MAX só físico |

- O importador lança só a diferença até o saldo da planilha: reimportar a mesma planilha não duplica o estoque. Quantidade vazia não mexe no estoque e negativo é aceito.
- O estoque entra como um ajuste (um `GRAD_AJUS` e um `PROD_AJUS` por importação), e o estoque total do produto é a soma da grade.
- Produto sem grade que já tem estoque é barrado (zere o estoque antes de vincular a grade); produto ligado a outra grade também.
- Tamanho ou cor novos são cadastrados na grade, e todos os produtos da grade ganham a combinação com estoque zero.
- Não usa colunas Update. No script, as linhas que o banco `.FDB` barraria não alteram nada.

### Destino: FDB ou script

| | Banco `.FDB` | Script `.SQL` / `.TXT` |
|---|---|---|
| Gravação | Direto na base, linha a linha | Gera os comandos para executar depois |
| Cidades | Localizadas na tabela `CIDADE` durante a importação | Resolvidas por subconsulta na execução do script |
| Códigos repetidos | Verificados durante a importação | Recusados pelo banco na execução do script |

### Backup da base

A gravação no `.FDB` não pode ser desfeita automaticamente. Por isso o importador guarda cópias da base em `C:\BACKUP_IMPORTACAO\<razão social da empresa>` (somente com destino `.FDB`):

- **Antes da primeira importação da empresa** (pasta ainda sem cópias): pergunta se guarda a base como está, em `00_DADOS_ANTES_<TIPO>.FDB`. Se a cópia for pedida e não puder ser feita, a importação não começa.
- **Depois de cada importação concluída**: pergunta "Deseja realizar backup (cópia da base de dados)?" e grava `NN_DADOS_APOS_<TIPO>.FDB` (ex.: `01_DADOS_APOS_CLIENTES_FORNECEDORES.FDB`, `02_DADOS_APOS_PRODUTOS.FDB`; com colunas Update o nome termina em `_ATUALIZACAO`). Não pergunta se a importação parou com erro ou foi cancelada.
- **Menu Backup**: faz a cópia na hora (`NN_DADOS_MANUAL.FDB`) ou abre a pasta dos backups.

A numeração segue a ordem das cópias e uma cópia nunca sobrescreve outra. A pasta usa a razão social da empresa 1 (`DADOS_EMPRE`). Antes de copiar, o importador confere se outro programa (ex.: ADMERP) está conectado na base e pede para fechá-lo (**Tentar novamente**), para a cópia não pegar uma gravação pela metade; **Copiar assim mesmo** ignora o aviso. Para voltar um backup, feche o ADMERP e copie o arquivo de volta como `DADOS.FDB`.

## Menus

| Menu | Função |
|---|---|
| Pasta em **Dados Origem** | Escolhe a planilha e já carrega na tela; `Enter` no caminho também carrega. O botão verde recarrega o arquivo |
| Carregar > Cabeçalho | Carrega na grade o cabeçalho de outra planilha |
| Carregar > Colunas | Lista as colunas aceitas pelo tipo selecionado |
| Carregar > Abrir planilha / Salvar planilha | Escolhe e já carrega a planilha (`Ctrl+O`); salva a grade (`Ctrl+S`) |
| Carregar > Reconhecer nomes das colunas | Troca nomes comuns de cabeçalho pelo nome aceito no tipo selecionado (`Ctrl+R`) |
| Editar | Adicionar/deletar coluna e linha, procurar, substituir e dividir |
| Editar > Validar planilha (sem gravar) | Confere todas as linhas e lista os erros (`F9`) |
| Editar > Ir para a linha | Vai para a linha informada (`Ctrl+G`) |
| Editar > Coluna atual | Na coluna da célula selecionada: MAIÚSCULAS, tirar espaços extras, remover acentos, somente números, corrigir notação científica (`7,89E+12`), preencher células vazias, ordenar a planilha (A-Z ou Z-A, números pelo valor, vazias no fim) e localizar valores duplicados (`Ctrl+U`, destaca as linhas). `Ctrl+Z` desfaz |
| Editar > Limpar destaque das linhas | Remove o destaque deixado pela validação ou pelos duplicados |
| Limpar | Apaga os dados de um tipo na base `.FDB` (Clie/Forn, Transportadoras, Grupos, SubGrupos, Marcas, Produtos, Grades, Títulos a Pagar e a Receber). Pede confirmação e reinicia o generator. Limpar Produtos apaga também o estoque e os lançamentos das grades. Limpar Grades mantém os produtos: tira a grade deles e apaga o cadastro das grades, o estoque por tamanho e cor e os ajustes feitos pela importação de grades (o estoque total volta ao de antes da importação) |
| Backup | Faz o backup da base na hora (cópia em `C:\BACKUP_IMPORTACAO`) ou abre a pasta dos backups da empresa |
| Tema | Escolhe a aparência: claro (padrão do Windows) ou um dos temas embutidos (Carbon, Charcoal Dark Slate, Cobalt XEMedia, Glossy e Sapphire Kamri). A troca vale na hora e fica salva por usuário (`%APPDATA%\ImportaExcel\ImportaExcel.ini`) |

Clique direito na grade: em uma célula, preenche a coluna copiando o valor ou em série; no cabeçalho, mescla, copia ou marca a coluna como Update.

Arrastar um arquivo para a tela: planilha (`.xls`, `.xlsx`, `.csv`) é carregada; base (`.fdb`) ou script (`.sql`, `.txt`) vira o destino. A barra de status mostra linhas, colunas, a célula atual, colunas não reconhecidas e linhas destacadas.

Na grade, a linha da célula selecionada fica destacada em azul e o campo selecionado num tom mais forte. Linha com erro continua em vermelho, com o número da linha e o campo em azul.

## Requisitos

- Windows com o client do Firebird (a base do ADMERP usa Firebird 3).
- Microsoft Excel instalado para abrir `.xls`/`.xlsx`. Para `.csv` (separado por `;`) não é necessário.
- Acesso ao servidor Firebird com o usuário configurado no importador, quando o destino for `.FDB`.

## Compilação

Abra `ImportaExcel.dproj` no **Delphi XE7** (RAD Studio 15.0) e compile, ou pela linha de comando:

```bash
DCC32.EXE -B ImportaExcel.dpr
```

O acesso ao banco usa dbExpress (`Data.DBXFirebird`).

## Estrutura do código

| Arquivo | Conteúdo |
|---|---|
| `importa_excel.pas` | Tela principal: carga da planilha, validações gerais, menus e o laço de importação |
| `Colunas.pas` | Lista de colunas aceitas por tipo (tela Colunas e aviso de colunas não reconhecidas) |
| `Units/uImportaClieForn.pas` | Importação de clientes e fornecedores |
| `Units/uImportaTran.pas` | Importação de transportadoras |
| `Units/uImportaGrupo.pas`, `uImportaSubGrupo.pas`, `uImportaMarca.pas` | Grupos, subgrupos e marcas |
| `Units/uImportaProduto.pas` | Importação de produtos e tributos |
| `Units/uImportaGrade.pas` | Importação de grades (tamanho e cor) e do estoque por combinação |
| `Units/uImportaTituP.pas`, `uImportaTituR.pas` | Títulos a pagar e a receber |
| `Units/uImportaCUSTOM.pas` | Importação para tabela informada pelo usuário |
| `Units/uBackup.pas` | Backup da base (cópias em `C:\BACKUP_IMPORTACAO`) |
| `Units/uUtil.pas` | Leitura de Excel/CSV e funções auxiliares |
| `Units/uFacilitadores.pas` | Validar planilha, reconhecer nomes das colunas, ferramentas da coluna, atalhos, barra de status e arrastar arquivo |
| `Units/uProcurar.pas`, `uSubstituir.pas`, `uDividir.pas` | Ferramentas de edição da grade |
| `empresa.pas`, `importando.pas` | Tela de dados da empresa e tela de andamento |
