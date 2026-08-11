# ZSD000 — Cadastro Hierarquia Materiais (substitui a V/76)

Transação Z para o time manter a hierarquia de produtos (tabelas standard
**T179** = nós e **T179T** = textos) sem usar a V/76 e sem dar SM30.

Desenvolvedor: RPIASSI - Rafael Piassi

| Objeto | Nome | Onde criar |
|---|---|---|
| Programa | `ZRHIERARQUIA` | SE38 |
| Tela | `0100` (vazia) | SE51 |
| GUI Status | `STAT0100` | SE41 |
| Transação | `ZSD000` | SE93 |
| Permissão de gravar (opcional) | `ZSD000_EDIT` | STVARV / SM30 TVARVC |
| Permissão de importar (opcional) | `ZSD000_IMPORT` | STVARV / SM30 TVARVC |

---

## 1. O que a transação resolve

O que incomoda na V/76:

- só permite **um nó por vez**;
- não mostra o **caminho** (nível 1 / nível 2 / nível 3) junto do código;
- não tem **busca por descrição**;
- não avisa quem está usando o nó antes de eliminar;
- não tem carga em massa.

Na ZSD000:

- ALV **editável** com vários nós na mesma tela e uma única gravação;
- **uma coluna por nível** (segmento + descrição) e o código completo,
  igual à planilha que o time já usa —
  `Y0011` + `Y0005` + `Y0027` → `Y0011Y0005Y0027`;
- colunas calculadas **Nível**, **Nó pai**, **Descrição do pai** e
  **Caminho completo**, atualizadas conforme o usuário digita;
- **busca e filtros por nó** na tela inicial e dentro do ALV (cap. 4);
- **exportar/importar .xlsx** para carga em massa (cap. 5);
- botão **Inserir subnível** que já pré-preenche o código do pai — o
  usuário só completa o sufixo;
- eliminação bloqueada quando o nó tem filhos ou tem material apontando
  para ele (`MARA-PRDHA`), com o material de exemplo na mensagem;
- opção de contar **quantos materiais** usam cada nó.

## 2. Níveis lidos em tempo de execução

Quem define quantos níveis a hierarquia tem e o tamanho de cada um é a
estrutura DDIC **PRODHS** (padrão SAP: `PRODH1` 5 + `PRODH2` 5 +
`PRODH3` 8 = 18). O programa lê essa estrutura na execução
(`DDIF_FIELDINFO_GET`), então:

- se a empresa usar outro desenho, o programa acompanha sem alteração de
  código — inclusive as colunas e os filtros por nível, que aparecem em
  quantidade e tamanho conforme a PRODHS;
- o nível de um nó **novo** é deduzido do tamanho do código: o nível é o
  segmento em que cai a última posição preenchida (com 5-5-8: até 5 =
  nível 1, de 6 a 10 = nível 2, de 11 a 18 = nível 3);
- **o último segmento não precisa estar completo** — é assim no SAP e é o
  caso aqui: `Y0011Y0005Y0027` tem 15 posições e é nível 3 mesmo com a
  PRODHS reservando 8 para o terceiro nível;
- dos nós que **já existem**, o nível vem da própria `T179-STUFE`, que é o
  que o SAP usa — o programa não recalcula;
- só é recusado o código que passa do total da hierarquia.

Se a PRODHS não puder ser lida, o programa assume 5-5-8 e avisa.
Colunas e filtros próprios vão até **4 níveis**; havendo mais, os níveis
extras continuam funcionando no código completo e no caminho.

### 2.1 Forçar os tamanhos (STVARV `ZSD000_NIVEIS`)

A PRODHS diz o tamanho **máximo** de cada nível. Se a empresa usa menos —
o caso aqui, PRODHS 5-5-**8** mas os códigos são 5-5-**5** — dá para fixar
os tamanhos reais sem mexer na PRODHS (que é configuração global e afeta
o SAP inteiro):

STVARV → variável **`ZSD000_NIVEIS`**, das duas formas:

| Tipo | Como preencher |
|---|---|
| Parâmetro (P) | um valor só: `5,5,5` |
| Intervalo (S) | uma linha por nível: `5` / `5` / `5` (na ordem) |

Aceita `,` `;` `/` `-` `\|` como separador. Configuração inválida ou que
passe de 18 posições é ignorada com aviso, e valem os tamanhos da PRODHS.

Efeito: os rótulos passam a mostrar `Nó nível 3 ( 5 pos.)`, o caminho e o
nó pai continuam iguais, e a validação passa a recusar código com mais de
15 posições.

## 3. Passo a passo da implantação

### 3.1 Programa (SE38)

Criar `ZRHIERARQUIA` (tipo *Programa executável*) e colar o conteúdo de
[`ZRHIERARQUIA.abap`](ZRHIERARQUIA.abap).

#### Textos de seleção

*Ir para → Elementos de texto → Textos de seleção* (deixar
**Refer.Dicion.** desmarcado):

| Nome | Texto |
|---|---|
| `P_SPRAS` | Idioma dos textos |
| `S_PRODH` | Hierarquia (código completo) |
| `S_STUFE` | Nível |
| `S_NIV1` | Nó nível 1 |
| `S_NIV2` | Nó nível 2 |
| `S_NIV3` | Nó nível 3 |
| `S_NIV4` | Nó nível 4 |
| `P_TEXT` | Descrição contém |
| `P_CAM` | Procurar também no caminho |
| `P_MAT` | Contar materiais por nó (mais lento) |

Preencher é opcional: o `INITIALIZATION` sobrepõe esses textos em tempo de
execução — os dos níveis ganham o tamanho lido da hierarquia
(`Nó nível 1 ( 5 pos.)`). Vale preencher só para a tela não ficar com
`?...` na SE38.

#### Símbolos de texto

*Ir para → Elementos de texto → Símbolos de texto*. Também é opcional (sem
o símbolo, o SAP usa o literal que está no fonte), mas os três títulos de
bloco (`001`, `002`, `003`) **precisam** ser criados, senão os quadros da
tela de seleção saem sem título:

| Nº | Texto |
|---|---|
| 001 | Seleção |
| 002 | Busca por texto / opções |
| 003 | Filtro por nó da hierarquia |
| E01 | Erro ao criar o container do ALV |
| E02 | Erro ao exibir o ALV |
| E03 | Selecione o nó pai antes de inserir o subnível |
| E04 | O nó selecionado já está no último nível da hierarquia |
| E05 | Selecione ao menos uma linha |
| E06 | Existe código de hierarquia duplicado na tela |
| E07 | Existem inconsistências - veja a coluna Observação |
| E08 | Usuário sem permissão para gravar |
| E09 | Hierarquia bloqueada por outro usuário. Tente novamente. |
| E10 | Selecione o nó que quer filtrar |
| E11 | Erro ao montar a planilha |
| E12 | Erro na geração do arquivo XLSX |
| E13 | Erro na gravação do arquivo |
| E14 | Usuário sem permissão para importar planilha |
| E15 | Erro na leitura do arquivo |
| E16 | A planilha não tem nenhuma aba |
| E17 | Não foi possível ler a planilha. Grave como .xlsx e tente de novo. |
| E18 | Planilha sem dados |
| E19 | Cabeçalho não reconhecido. Use a planilha do botão Exportar Excel. |
| H01 | Hierarquia de produtos (T179) |
| I01 | Nenhum nó encontrado. Use "Inserir nó" para criar o primeiro. |
| I02 | Não há alterações a gravar |
| S02 | Filtro removido |
| T01 | Idioma dos textos |
| T02 | Hierarquia (código completo) |
| T03 | Nível |
| T04 | Descrição contém |
| T05 | Contar materiais por nó (mais lento) |
| T06 | Procurar também no caminho |
| W01 | Estrutura PRODHS não pôde ser lida - assumido padrão 5-5-8 |
| W02 | Usuário sem permissão de edição - exibição apenas |
| W03 | Nível inexistente na hierarquia |
| W04 | Nenhum nó encontrado para este nível |
| W05 | STVARV ZSD000_NIVEIS inválida - mantidos os níveis da PRODHS |
| W06 | STVARV ZSD000_NIVEIS passa de 18 posições - mantida a PRODHS |

### 3.2 Tela 0100 (SE51)

A tela é **vazia** — não desenhe nada no Screen Painter. O ALV é
colocado por um *docking container* ancorado nela (mesmo padrão do
`ZCOR002`).

1. SE51 → programa `ZRHIERARQUIA`, tela `0100` → Criar → tipo **Normal**.
2. Aba **Layout**: deixar em branco e gravar.
3. Aba **Lista de elementos** → coluna *Nome*, na linha do tipo `OK`:
   informar `GV_OKCODE`.
4. Aba **Lógica de processamento**:

```abap
PROCESS BEFORE OUTPUT.
  MODULE status_0100.

PROCESS AFTER INPUT.
  MODULE exit_command AT EXIT-COMMAND.
  MODULE user_command_0100.
```

### 3.3 GUI Status STAT0100 (SE41)

Só precisa de *Voltar / Encerrar / Cancelar* — todos os botões da
aplicação ficam na barra do próprio grid.

Caminho rápido: SE41 → programa `ZRHIERARQUIA`, status `STAT0100` → Criar →
**Status → Copiar de**: programa `SAPLKKBL`, status `STANDARD_FULLSCREEN`.
Isso já traz Voltar/Encerrar/Cancelar (e as funções padrão de ALV).

Manualmente, basta:

| Código | Tipo | Tecla | Ícone |
|---|---|---|---|
| `BACK` | E (Exit command) | F3 | Voltar |
| `EXIT` | E (Exit command) | Shift+F3 | Encerrar |
| `CANCEL` | E (Exit command) | F12 | Cancelar |

(Opcional: `SAVE` em Ctrl+S — o programa também trata esse código.)

### 3.4 Transação (SE93)

SE93 → `ZSD000` → *Programa e tela (report transaction)*:

- Programa: `ZRHIERARQUIA`
- Tela: `1000`
- Marcar **Tela de seleção com variante SPA/GPA** conforme padrão do time.
- Texto curto: `Cadastro Hierarquia Materiais`

Liberar `S_TCODE = ZSD000` nos perfis do time (e **não** liberar V/76 nem
SM30).

### 3.5 Permissões (opcionais)

Duas variáveis STVARV, ambas do tipo **intervalo (Selection option)**, com
um registro por usuário (`Low` = usuário):

| Variável | Controla |
|---|---|
| `ZSD000_EDIT` | quem pode **gravar** |
| `ZSD000_IMPORT` | quem pode **importar planilha** |

- Variável **inexistente ou vazia** → liberado para todo mundo que tem a
  transação.
- Fora da `ZSD000_EDIT` → a transação abre em modo exibição (grid travado)
  e avisa na entrada.
- Fora da `ZSD000_IMPORT` → o botão *Importar Excel* nem aparece. Quem não
  pode editar também não importa, mesmo que esteja nessa lista.

## 4. Busca e filtros

### 4.1 Na tela inicial

| Campo | Para que serve |
|---|---|
| Idioma dos textos | idioma da descrição lida/gravada na T179T |
| Hierarquia (código completo) | faixa do código inteiro, com F4 de todos os nós |
| Nível | 1, 2, 3… |
| **Nó nível 1 / 2 / 3 / 4** | filtro pelo **segmento** daquele nível (ex.: `Y0005` no nível 2) |
| Descrição contém | busca livre no texto |
| Procurar também no caminho | estende a busca às descrições dos níveis acima |
| Contar materiais por nó | mais lento — faz um `COUNT` na MARA |

Os campos de nível têm **F4 próprio**: lista os nós daquele nível com
código completo, descrição e caminho, e já respeita o que foi escolhido
nos níveis acima (escolhido `Y0011` no nível 1, o F4 do nível 2 só mostra
os filhos dele). Os níveis que a PRODHS não tem ficam escondidos.

### 4.2 Dentro do ALV

| Botão | O que faz |
|---|---|
| **Buscar** | pergunta um texto e procura no código, na descrição e no caminho; posiciona o cursor na linha |
| **Próxima** | próxima ocorrência da mesma busca (dá a volta no fim da lista) |
| **Filtrar pelo nó** | mostra só o nó selecionado e toda a subárvore dele |
| **Limpar filtro** | remove o filtro |

Vale lembrar que as colunas por nível (`Nível 1`, `Nível 2`, …) também
respondem ao filtro/ordenação padrão do ALV.

## 5. Carga por Excel

| Botão | O que faz |
|---|---|
| **Exportar Excel** | grava o conteúdo do grid em `.xlsx` no layout de carga |
| **Importar Excel** | lê a planilha e traz as linhas para o grid |

Layout da planilha (o mesmo nos dois sentidos):

| Nivel 1 | Descricao nivel 1 | Nivel 2 | Descricao nivel 2 | Nivel 3 | Descricao nivel 3 | Codigo | Descricao | Acao |
|---|---|---|---|---|---|---|---|---|
| Y0011 | Sementes | Y0005 | Soja | Y0027 | Cedro | Y0011Y0005Y0027 | CEDRO | |

- **Exportar com o grid vazio** gera a planilha só com o cabeçalho — é a
  planilha modelo para preencher.
- Na importação as colunas são localizadas **pelo cabeçalho**, não pela
  posição: dá para reordenar ou apagar colunas que não usa.
- O código pode vir pronto na coluna `Codigo` **ou** ser montado pela
  concatenação de `Nivel 1..4` — o que já estiver na planilha do time
  serve.
- Sem a coluna `Descricao`, o programa usa a descrição do nível mais
  baixo preenchido na linha.
- Coluna `Acao`: em branco = incluir (se não existe) ou alterar a
  descrição (se existe); **`E`** = eliminar.

**A importação não grava nada.** Ela traz as linhas para o grid como
alterações pendentes (ícones ➕ / ✏️ / 🗑) e diz quantas são de cada tipo.
Passam pelas mesmas validações do cap. 7 quando o usuário pressiona
**Gravar** — nó pai inexistente, código fora dos níveis, nó em uso etc.
continuam barrando a carga. Nós que estão na planilha mas fora do filtro
da tela são trazidos para o grid automaticamente.

## 6. Como o usuário opera

Na barra do grid:

| Botão | O que faz |
|---|---|
| **Inserir nó** | Linha nova em branco (nó de 1º nível) |
| **Inserir subnível** | Linha nova com o código do nó selecionado já preenchido |
| **Eliminar** | Marca as linhas selecionadas para exclusão |
| **Desfazer** | Desmarca a exclusão / descarta a linha nova / volta a descrição original |
| **Gravar** | Valida tudo e grava numa única LUW |
| **Recarregar** | Relê do banco, descartando as edições |

Coluna **St.**: 🟢 sem alteração · ✏️ alterado · ➕ incluído · 🗑 marcado
para eliminar · 🔴 com erro (o motivo aparece na coluna *Observação*).

O código só é editável em **linha nova**; para renomear um nó existente
altere a descrição (mudar o código significa eliminar e recriar, igual à
V/76).

## 7. Validações na gravação

1. Código obrigatório e **alinhado aos níveis** da PRODHS.
2. Descrição obrigatória.
3. **Nó pai tem de existir** — inclusive quando o pai está sendo criado na
   mesma tela (os pais são gravados antes dos filhos).
4. Sem duplicidade na tela nem contra a T179.
5. Eliminação: recusada se o nó tiver **subníveis** ou se houver
   **material com `MARA-PRDHA`** apontando para ele.

Gravação com bloqueio genérico da tabela (`ENQUEUE_E_TABLEE` sobre a
T179), `COMMIT WORK AND WAIT` e `ROLLBACK` em caso de erro — nada é
gravado pela metade. As eliminações vão do nível mais baixo para o mais
alto; a exclusão apaga o texto em **todos os idiomas**.

## 8. Atenção: transporte

A V/76 grava a T179 pedindo **request de transporte** (é customizing).
Esta transação grava **direto na tabela**, sem request — que é justamente
o que permite manter a hierarquia em produção, mas tem consequência:

- as alterações feitas em PRD **não descem** para DEV/QAS;
- os ambientes vão divergir com o tempo.

Definir com o time qual dos dois cenários vale:

- **manter em PRD pela ZSD000** (mais prático, ambientes divergem — nesse
  caso combinar de não mexer mais na V/76 em DEV); ou
- **manter em DEV pela ZSD000 e transportar** — aí vale acrescentar a
  gravação em request (fase 2, via `TR_OBJECTS_INSERT` / tabela de objetos
  `R3TR TABU T179`).

Vale também conferir na SE13 se o **log de tabela** da T179/T179T está
ativo, para haver rastro de quem alterou (a transação não grava log
próprio).

## 9. Checklist de teste (SAP)

- [ ] Ativar `ZRHIERARQUIA`, tela 0100, status STAT0100 e transação ZSD000.
- [ ] Abrir a ZSD000 sem filtro e conferir se os nós e o **caminho**
      batem com a V/76.
- [ ] Criar um nó de 1º nível, gravar, conferir na V/76.
- [ ] Selecionar esse nó → *Inserir subnível* → completar o código →
      gravar → conferir o nível 2 na V/76.
- [ ] Tentar criar um nó de 2º nível com pai inexistente → deve recusar.
- [ ] Tentar criar código com tamanho fora dos níveis → deve recusar.
- [ ] Alterar a descrição de um nó existente → gravar → conferir na V/76.
- [ ] Tentar eliminar um nó que tem filhos → deve recusar.
- [ ] Tentar eliminar um nó usado em material (MM03 → *Dados básicos 1* →
      Hierarq.produtos) → deve recusar apontando o material.
- [ ] Eliminar um nó folha sem material → conferir que sumiu da V/76.
- [ ] Marcar *Contar materiais por nó* e conferir a coluna.
- [ ] Testar com um usuário fora da `ZSD000_EDIT` → grid em exibição.
- [ ] Abrir a ZSD000 em dois usuários ao mesmo tempo → o segundo a gravar
      deve receber a mensagem de bloqueio.

Busca e filtros:

- [ ] F4 no *Nó nível 1* → lista com código, descrição e caminho.
- [ ] Escolher um nó no nível 1 e abrir o F4 do nível 2 → só os filhos.
- [ ] Filtrar por `Y0011` no nível 1 e conferir o resultado contra a V/76.
- [ ] Marcar *Procurar também no caminho* com um texto de nível 1 → devem
      vir também os nós de nível 2 e 3 abaixo dele.
- [ ] No ALV: *Buscar* um texto → cursor na linha; *Próxima* → avança e dá
      a volta no fim.
- [ ] Selecionar um nó → *Filtrar pelo nó* → só ele e os subníveis;
      *Limpar filtro* → volta tudo.
- [ ] Conferir que os níveis inexistentes na PRODHS não aparecem como
      filtro nem como coluna.

Excel:

- [ ] *Exportar Excel* com o grid carregado → abrir no Excel e conferir os
      segmentos por nível e o código concatenado.
- [ ] *Exportar Excel* com filtro que não traz nada → planilha só com o
      cabeçalho (modelo).
- [ ] Preencher 2 nós novos na planilha (pai e filho) e importar → devem
      entrar como ➕ e gravar na ordem certa.
- [ ] Alterar a descrição de um nó na planilha e importar → deve aparecer
      como ✏️ e só gravar depois do *Gravar*.
- [ ] Pôr `E` na coluna Acao de um nó com filhos → a gravação deve recusar.
- [ ] Importar planilha com colunas fora de ordem / sem a coluna `Codigo`
      (só os níveis) → deve funcionar igual.
- [ ] Importar planilha com cabeçalho estranho → mensagem pedindo a
      planilha do botão *Exportar Excel*.
- [ ] Testar com um usuário fora da `ZSD000_IMPORT` → botão *Importar
      Excel* não aparece.

## 10. Possíveis fases 2

- Atribuição de hierarquia ao material (`MARA-PRDHA`) em massa via BAPI.
- Exibição em árvore (ALV Tree) navegável.
- Gravação em request de transporte.
- Log próprio de alterações (tabela Z com usuário/data/valor antigo).
