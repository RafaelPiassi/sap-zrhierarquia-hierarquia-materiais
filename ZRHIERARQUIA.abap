*&---------------------------------------------------------------------*
*& Report  ZRHIERARQUIA
*&---------------------------------------------------------------------*
*& Transação....: ZSD000 - Cadastro Hierarquia Materiais
*& Descrição....: Manutenção de Hierarquia de Produtos (T179 / T179T)
*& Módulo.......: SD / MM
*& Desenvolvedor: RPIASSI - Rafael Piassi
*&---------------------------------------------------------------------*
*& Objetivo:
*&   Substituir o uso da V/76 no dia a dia. A V/76 obriga a criar um nó
*&   de cada vez, não mostra o caminho completo da hierarquia e não tem
*&   busca por descrição. Aqui a manutenção é feita num ALV editável:
*&   vários nós na mesma tela, inserir/alterar/eliminar e gravar tudo
*&   numa única LUW.
*&
*& Funcionamento:
*&   - Os NÍVEIS (quantidade e tamanho) são lidos em tempo de execução
*&     da estrutura PRODHS (é ela que define a hierarquia no SAP; se a
*&     empresa mudar de 5-5-8 para outro desenho, o programa acompanha
*&     sozinho). Sem PRODHS legível, assume 5-5-8.
*&   - ALV editável (CL_GUI_ALV_GRID) em docking container sobre a tela
*&     0100 (a tela pode ficar VAZIA no Screen Painter).
*&   - Botões próprios na barra do grid:
*&       Inserir nó .......: nova linha de 1º nível
*&       Inserir subnível .: nova linha já pré-preenchida com o código
*&                           do nó selecionado (só completar o sufixo)
*&       Eliminar .........: marca as linhas selecionadas p/ exclusão
*&       Desfazer .........: desmarca / descarta a linha nova
*&       Gravar ...........: valida tudo e grava
*&       Recarregar .......: relê do banco, descartando edições
*&   - Colunas Nível, Nó pai, Descrição do pai e Caminho são calculadas
*&     e atualizadas a cada digitação (evento DATA_CHANGED_FINISHED).
*&   - Uma coluna por nível (segmento + descrição), como na planilha do
*&     usuário: Y0011 | Y0005 | Y0027 => Y0011Y0005Y0027.
*&
*& Busca e filtros:
*&   - Tela inicial: faixa de código, nível, "descrição contém" (com ou
*&     sem o caminho) e um filtro por NÓ DE CADA NÍVEL, cada um com F4
*&     que lista os nós daquele nível com descrição e caminho, já
*&     respeitando o que foi escolhido nos níveis acima.
*&   - No ALV: Buscar / Próxima (código, descrição ou caminho),
*&     Filtrar pelo nó selecionado (traz a subárvore) e Limpar filtro.
*&
*& Excel:
*&   - Exportar Excel grava o conteúdo do grid em .xlsx no layout de
*&     carga (com o grid vazio sai só o cabeçalho = planilha modelo).
*&   - Importar Excel lê a planilha e traz as linhas para o grid como
*&     alterações PENDENTES; nada é gravado sem o usuário conferir e
*&     pressionar Gravar. As colunas são localizadas pelo cabeçalho.
*&   - Quem pode importar é controlado pela STVARV ZSD000_IMPORT.
*&
*& Validações na gravação:
*&   - Código obrigatório e alinhado aos níveis configurados
*&     (ex.: 5-5-8 => só aceita código com 5, 10 ou 18 posições).
*&   - Descrição obrigatória.
*&   - Nó pai tem de existir (nó de 2º nível exige o de 1º, e assim por
*&     diante). Considera inclusive os nós criados na mesma tela.
*&   - Sem duplicidade na tela nem contra a T179.
*&   - Eliminação bloqueada se o nó tiver filhos ou se houver material
*&     com MARA-PRDHA apontando para ele.
*&
*& Permissões (opcionais, por STVARV / SM30 TVARVC, tipo intervalo):
*&   ZSD000_EDIT   - usuários que podem gravar.
*&   ZSD000_IMPORT - usuários que podem importar planilha.
*&   Variável inexistente ou vazia = liberado para quem tem a transação.
*&   Quem não pode editar também não importa.
*&
*& ATENÇÃO - transporte:
*&   A gravação é direta na T179/T179T (customizing standard) e, ao
*&   contrário da V/76, NÃO abre request de transporte. É esse o
*&   objetivo (manter em produção), mas os ambientes DEV/QAS ficam
*&   desatualizados. Ver README.
*&---------------------------------------------------------------------*
REPORT zrhierarquia MESSAGE-ID 00.

TYPE-POOLS: icon.

TABLES: t179, t179t.

*----------------------------------------------------------------------*
* Tipos
*----------------------------------------------------------------------*
TYPES: BEGIN OF ty_nivel,
         stufe   TYPE t179-stufe,     " 01, 02, 03...
         tamanho TYPE i,              " tamanho do nível
         pos_fim TYPE i,              " posição final acumulada
       END OF ty_nivel.

TYPES: BEGIN OF ty_no,
         prodh TYPE t179-prodh,
         stufe TYPE t179-stufe,
       END OF ty_no.

TYPES: BEGIN OF ty_txt,
         prodh TYPE t179t-prodh,
         vtext TYPE t179t-vtext,
       END OF ty_txt.

TYPES: BEGIN OF ty_alv,
         status    TYPE c LENGTH 4,          " ícone da situação
         prodh     TYPE t179-prodh,          " hierarquia de produtos
         stufe     TYPE t179-stufe,          " nível
         vtext     TYPE t179t-vtext,         " descrição
*        Segmento e descrição de cada nível (como na planilha do usuário:
*        Y0011 / Y0005 / Y0027 => Y0011Y0005Y0027)
         niv1      TYPE c LENGTH 18,
         txt1      TYPE t179t-vtext,
         niv2      TYPE c LENGTH 18,
         txt2      TYPE t179t-vtext,
         niv3      TYPE c LENGTH 18,
         txt3      TYPE t179t-vtext,
         niv4      TYPE c LENGTH 18,
         txt4      TYPE t179t-vtext,
         pai       TYPE t179-prodh,          " nó pai
         pai_text  TYPE t179t-vtext,         " descrição do pai
         caminho   TYPE c LENGTH 120,        " caminho completo
         qtd_mat   TYPE i,                   " materiais no nó
         msg       TYPE c LENGTH 100,        " erro / observação
         acao      TYPE c LENGTH 1,          " I=insere U=altera D=elimina
         novo      TYPE c LENGTH 1,          " linha criada na tela
         vtext_old TYPE t179t-vtext,         " descrição original
         celltab   TYPE lvc_t_styl,          " controle de edição
       END OF ty_alv.

* Ajuda de pesquisa (F4) dos nós por nível
TYPES: BEGIN OF ty_f4,
         segmento  TYPE c LENGTH 18,
         codigo    TYPE t179-prodh,
         descricao TYPE t179t-vtext,
         caminho   TYPE c LENGTH 120,
       END OF ty_f4.

CONSTANTS gc_max_niv TYPE i VALUE 4.   " níveis com coluna/filtro próprios

* Layout da planilha de carga (exportação e importação)
TYPES: BEGIN OF ty_exp,
         nivel1    TYPE c LENGTH 18,
         desc1     TYPE t179t-vtext,
         nivel2    TYPE c LENGTH 18,
         desc2     TYPE t179t-vtext,
         nivel3    TYPE c LENGTH 18,
         desc3     TYPE t179t-vtext,
         nivel4    TYPE c LENGTH 18,
         desc4     TYPE t179t-vtext,
         codigo    TYPE t179-prodh,
         descricao TYPE t179t-vtext,
         acao      TYPE c LENGTH 1,
       END OF ty_exp.

* Em que coluna da planilha está cada informação
TYPES: BEGIN OF ty_map,
         niv1      TYPE i,
         desc1     TYPE i,
         niv2      TYPE i,
         desc2     TYPE i,
         niv3      TYPE i,
         desc3     TYPE i,
         niv4      TYPE i,
         desc4     TYPE i,
         codigo    TYPE i,
         descricao TYPE i,
         acao      TYPE i,
       END OF ty_map.

*----------------------------------------------------------------------*
* Áreas globais
*----------------------------------------------------------------------*
DATA: gt_alv TYPE STANDARD TABLE OF ty_alv,
      gs_alv TYPE ty_alv.

DATA: gt_niv TYPE STANDARD TABLE OF ty_nivel,
      gs_niv TYPE ty_nivel.

DATA: gt_no  TYPE SORTED TABLE OF ty_no  WITH UNIQUE KEY prodh,  " T179 completa
      gt_txt TYPE SORTED TABLE OF ty_txt WITH UNIQUE KEY prodh.  " T179T completa

DATA: gv_okcode  TYPE sy-ucomm,
      gv_edit    TYPE flag,          " usuário pode gravar
      gv_tamtot  TYPE i,             " tamanho total da hierarquia
      gv_qtdniv  TYPE i.             " quantidade de níveis da PRODHS

* Busca dentro do ALV
DATA: gv_find    TYPE c LENGTH 60,
      gv_findidx TYPE i.

DATA: go_dock   TYPE REF TO cl_gui_docking_container,
      go_grid   TYPE REF TO cl_gui_alv_grid,
      gt_fcat   TYPE lvc_t_fcat,
      gs_fcat   TYPE lvc_s_fcat,
      gs_layout TYPE lvc_s_layo.

CONSTANTS: gc_var_edit   TYPE rvari_vnam VALUE 'ZSD000_EDIT',
           gc_var_import TYPE rvari_vnam VALUE 'ZSD000_IMPORT',
           gc_var_niveis TYPE rvari_vnam VALUE 'ZSD000_NIVEIS'.

DATA gv_import TYPE flag.        " usuário pode importar planilha

*----------------------------------------------------------------------*
* Macro do catálogo de campos
*----------------------------------------------------------------------*
DEFINE add_col.
  CLEAR gs_fcat.
  gs_fcat-fieldname = &1.
  gs_fcat-coltext   = &2.
  gs_fcat-scrtext_l = &2.
  gs_fcat-scrtext_m = &2.
  gs_fcat-scrtext_s = &2.
  gs_fcat-outputlen = &3.
  APPEND gs_fcat TO gt_fcat.
END-OF-DEFINITION.

*----------------------------------------------------------------------*
* Classe local - eventos do grid
*----------------------------------------------------------------------*
CLASS lcl_evt DEFINITION.
  PUBLIC SECTION.
    CLASS-METHODS:
      on_toolbar
        FOR EVENT toolbar OF cl_gui_alv_grid
        IMPORTING e_object,
      on_user_command
        FOR EVENT user_command OF cl_gui_alv_grid
        IMPORTING e_ucomm,
      on_data_changed_finished
        FOR EVENT data_changed_finished OF cl_gui_alv_grid
        IMPORTING e_modified.
ENDCLASS.                    "lcl_evt DEFINITION

*----------------------------------------------------------------------*
* Tela de seleção
*----------------------------------------------------------------------*
SELECTION-SCREEN BEGIN OF BLOCK b1 WITH FRAME TITLE text-001.
PARAMETERS     p_spras TYPE spras   DEFAULT sy-langu OBLIGATORY.
SELECT-OPTIONS s_prodh FOR t179-prodh.
SELECT-OPTIONS s_stufe FOR t179-stufe.
SELECTION-SCREEN END OF BLOCK b1.

* Filtro por nó de cada nível - o usuário informa só o segmento daquele
* nível (ex.: Y0011 no nível 1, Y0005 no nível 2, Y0027 no nível 3).
SELECTION-SCREEN BEGIN OF BLOCK b3 WITH FRAME TITLE text-003.
SELECT-OPTIONS s_niv1 FOR t179-prodh.
SELECT-OPTIONS s_niv2 FOR t179-prodh.
SELECT-OPTIONS s_niv3 FOR t179-prodh.
SELECT-OPTIONS s_niv4 FOR t179-prodh.
SELECTION-SCREEN END OF BLOCK b3.

SELECTION-SCREEN BEGIN OF BLOCK b2 WITH FRAME TITLE text-002.
PARAMETERS p_text TYPE t179t-vtext.
PARAMETERS p_cam  AS CHECKBOX DEFAULT 'X'.
PARAMETERS p_mat  AS CHECKBOX.
SELECTION-SCREEN END OF BLOCK b2.

*----------------------------------------------------------------------*
* Processamento
*----------------------------------------------------------------------*
INITIALIZATION.
  PERFORM f_ler_niveis.

  %_p_spras_%_app_%-text = 'Idioma dos textos'(t01).
  %_s_prodh_%_app_%-text = 'Hierarquia (código completo)'(t02).
  %_s_stufe_%_app_%-text = 'Nível'(t03).
  %_p_text_%_app_%-text  = 'Descrição contém'(t04).
  %_p_cam_%_app_%-text   = 'Procurar também no caminho'(t06).
  %_p_mat_%_app_%-text   = 'Contar materiais por nó (mais lento)'(t05).
  PERFORM f_textos_niveis.

* Esconde os campos dos níveis que a PRODHS não tem
AT SELECTION-SCREEN OUTPUT.
  PERFORM f_ajustar_tela.

* Busca (F4) dos nós de cada nível
AT SELECTION-SCREEN ON VALUE-REQUEST FOR s_prodh-low.
  PERFORM f_f4_no USING 0 'S_PRODH-LOW'.
AT SELECTION-SCREEN ON VALUE-REQUEST FOR s_prodh-high.
  PERFORM f_f4_no USING 0 'S_PRODH-HIGH'.

AT SELECTION-SCREEN ON VALUE-REQUEST FOR s_niv1-low.
  PERFORM f_f4_no USING 1 'S_NIV1-LOW'.
AT SELECTION-SCREEN ON VALUE-REQUEST FOR s_niv1-high.
  PERFORM f_f4_no USING 1 'S_NIV1-HIGH'.

AT SELECTION-SCREEN ON VALUE-REQUEST FOR s_niv2-low.
  PERFORM f_f4_no USING 2 'S_NIV2-LOW'.
AT SELECTION-SCREEN ON VALUE-REQUEST FOR s_niv2-high.
  PERFORM f_f4_no USING 2 'S_NIV2-HIGH'.

AT SELECTION-SCREEN ON VALUE-REQUEST FOR s_niv3-low.
  PERFORM f_f4_no USING 3 'S_NIV3-LOW'.
AT SELECTION-SCREEN ON VALUE-REQUEST FOR s_niv3-high.
  PERFORM f_f4_no USING 3 'S_NIV3-HIGH'.

AT SELECTION-SCREEN ON VALUE-REQUEST FOR s_niv4-low.
  PERFORM f_f4_no USING 4 'S_NIV4-LOW'.
AT SELECTION-SCREEN ON VALUE-REQUEST FOR s_niv4-high.
  PERFORM f_f4_no USING 4 'S_NIV4-HIGH'.

START-OF-SELECTION.

  PERFORM f_autorizacao.
  PERFORM f_carregar.

  IF gt_alv IS INITIAL.
    MESSAGE 'Nenhum nó encontrado. Use "Inserir nó" para criar o primeiro.'(i01)
      TYPE 'S'.
  ENDIF.

  CALL SCREEN 0100.

*&---------------------------------------------------------------------*
*& Form f_ler_niveis
*&---------------------------------------------------------------------*
*& Lê da estrutura PRODHS quantos níveis existem e o tamanho de cada
*& um. É essa estrutura que define a hierarquia de produtos no SAP.
*&---------------------------------------------------------------------*
FORM f_ler_niveis.

  DATA: lt_dfies TYPE STANDARD TABLE OF dfies,
        ls_dfies TYPE dfies,
        lv_stufe TYPE i.

  REFRESH gt_niv.
  CLEAR   gv_tamtot.

  CALL FUNCTION 'DDIF_FIELDINFO_GET'
    EXPORTING
      tabname        = 'PRODHS'
    TABLES
      dfies_tab      = lt_dfies
    EXCEPTIONS
      not_found      = 1
      internal_error = 2
      OTHERS         = 3.

  IF sy-subrc = 0.
    LOOP AT lt_dfies INTO ls_dfies.
      CHECK ls_dfies-leng > 0.
      CHECK ls_dfies-fieldname <> 'MANDT'.
      lv_stufe = lv_stufe + 1.
      CLEAR gs_niv.
      gs_niv-stufe   = lv_stufe.
      gs_niv-tamanho = ls_dfies-leng.
      gv_tamtot      = gv_tamtot + ls_dfies-leng.
      gs_niv-pos_fim = gv_tamtot.
      APPEND gs_niv TO gt_niv.
    ENDLOOP.
  ENDIF.

* Estrutura não encontrada ou inconsistente: assume o padrão SAP 5-5-8
  IF gt_niv IS INITIAL OR gv_tamtot > 18.
    REFRESH gt_niv.
    CLEAR   gv_tamtot.

    gs_niv-stufe = 1. gs_niv-tamanho = 5.  gs_niv-pos_fim = 5.
    APPEND gs_niv TO gt_niv.
    gs_niv-stufe = 2. gs_niv-tamanho = 5.  gs_niv-pos_fim = 10.
    APPEND gs_niv TO gt_niv.
    gs_niv-stufe = 3. gs_niv-tamanho = 8.  gs_niv-pos_fim = 18.
    APPEND gs_niv TO gt_niv.
    gv_tamtot = 18.

    MESSAGE 'Estrutura PRODHS não pôde ser lida - assumido padrão 5-5-8'(w01)
      TYPE 'S' DISPLAY LIKE 'W'.
  ENDIF.

* A PRODHS dá o tamanho MÁXIMO de cada nível. Se a empresa usa menos
* (ex.: PRODHS 5-5-8 mas os códigos são 5-5-5), a STVARV manda.
  PERFORM f_niveis_stvarv.

  gv_qtdniv = lines( gt_niv ).

ENDFORM.                    "f_ler_niveis

*&---------------------------------------------------------------------*
*& Form f_niveis_stvarv
*&---------------------------------------------------------------------*
*& Sobrepõe os tamanhos lidos da PRODHS pela STVARV ZSD000_NIVEIS.
*& Aceita uma linha por nível (5 / 5 / 5) ou uma linha só ("5,5,5").
*&---------------------------------------------------------------------*
FORM f_niveis_stvarv.

  DATA: lt_var TYPE STANDARD TABLE OF tvarvc,
        ls_var TYPE tvarvc,
        lt_tok TYPE STANDARD TABLE OF string,
        lt_aux TYPE STANDARD TABLE OF string,
        lv_str TYPE string,
        lv_tam TYPE i,
        lv_tot TYPE i,
        lv_n   TYPE i.

  SELECT * FROM tvarvc INTO TABLE lt_var
    WHERE name = gc_var_niveis
    ORDER BY numb.

  CHECK lt_var IS NOT INITIAL.

  LOOP AT lt_var INTO ls_var.
    lv_str = ls_var-low.
    CONDENSE lv_str NO-GAPS.
    CHECK lv_str IS NOT INITIAL.
    TRANSLATE lv_str USING ';,/,-,|,'.       " tudo vira vírgula
    REFRESH lt_aux.
    SPLIT lv_str AT ',' INTO TABLE lt_aux.
    APPEND LINES OF lt_aux TO lt_tok.
  ENDLOOP.

  DELETE lt_tok WHERE table_line IS INITIAL.
  CHECK lt_tok IS NOT INITIAL.

* Só aceita a configuração inteira se ela for consistente
  LOOP AT lt_tok INTO lv_str.
    IF lv_str CN '0123456789'.
      MESSAGE 'STVARV ZSD000_NIVEIS inválida - mantidos os níveis da PRODHS'(w05)
        TYPE 'S' DISPLAY LIKE 'W'.
      RETURN.
    ENDIF.
    lv_tam = lv_str.
    IF lv_tam <= 0.
      MESSAGE 'STVARV ZSD000_NIVEIS inválida - mantidos os níveis da PRODHS'(w05)
        TYPE 'S' DISPLAY LIKE 'W'.
      RETURN.
    ENDIF.
    lv_tot = lv_tot + lv_tam.
  ENDLOOP.

  IF lv_tot > 18.
    MESSAGE 'STVARV ZSD000_NIVEIS passa de 18 posições - mantida a PRODHS'(w06)
      TYPE 'S' DISPLAY LIKE 'W'.
    RETURN.
  ENDIF.

  REFRESH gt_niv.
  CLEAR: gv_tamtot, lv_n.

  LOOP AT lt_tok INTO lv_str.
    lv_n = lv_n + 1.
    lv_tam = lv_str.
    CLEAR gs_niv.
    gs_niv-stufe   = lv_n.
    gs_niv-tamanho = lv_tam.
    gv_tamtot      = gv_tamtot + lv_tam.
    gs_niv-pos_fim = gv_tamtot.
    APPEND gs_niv TO gt_niv.
  ENDLOOP.

ENDFORM.                    "f_niveis_stvarv

*&---------------------------------------------------------------------*
*& Form f_textos_niveis
*&---------------------------------------------------------------------*
*& Texto dos filtros de nível conforme a PRODHS: "Nó nível 1 (5 pos.)"
*&---------------------------------------------------------------------*
FORM f_textos_niveis.

  DATA: lv_txt TYPE c LENGTH 30,
        lv_n   TYPE c LENGTH 2,
        lv_t   TYPE c LENGTH 3.

  LOOP AT gt_niv INTO gs_niv.

    lv_n = gs_niv-stufe.  CONDENSE lv_n.
    lv_t = gs_niv-tamanho. CONDENSE lv_t.
    CONCATENATE 'Nó nível' lv_n '(' lv_t 'pos.)' INTO lv_txt
      SEPARATED BY space.

    CASE gs_niv-stufe.
      WHEN 1. %_s_niv1_%_app_%-text = lv_txt.
      WHEN 2. %_s_niv2_%_app_%-text = lv_txt.
      WHEN 3. %_s_niv3_%_app_%-text = lv_txt.
      WHEN 4. %_s_niv4_%_app_%-text = lv_txt.
    ENDCASE.

  ENDLOOP.

ENDFORM.                    "f_textos_niveis

*&---------------------------------------------------------------------*
*& Form f_ajustar_tela
*&---------------------------------------------------------------------*
*& Esconde os filtros dos níveis que a hierarquia não tem.
*&---------------------------------------------------------------------*
FORM f_ajustar_tela.

  LOOP AT SCREEN.
    IF ( screen-name CS 'S_NIV2' AND gv_qtdniv < 2 ) OR
       ( screen-name CS 'S_NIV3' AND gv_qtdniv < 3 ) OR
       ( screen-name CS 'S_NIV4' AND gv_qtdniv < 4 ).
      screen-active = '0'.
      MODIFY SCREEN.
    ENDIF.
  ENDLOOP.

ENDFORM.                    "f_ajustar_tela

*&---------------------------------------------------------------------*
*& Form f_f4_no
*&---------------------------------------------------------------------*
*& Busca (F4) dos nós da hierarquia. iv_stufe = 0 traz o código
*& completo de todos os nós; 1..4 traz só o segmento daquele nível,
*& já respeitando o que foi informado nos níveis acima.
*&---------------------------------------------------------------------*
FORM f_f4_no USING iv_stufe TYPE i
                   iv_field TYPE clike.

  DATA: lt_f4   TYPE STANDARD TABLE OF ty_f4,
        ls_f4   TYPE ty_f4,
        ls_no   TYPE ty_no,
        ls_txt  TYPE ty_txt,
        lt_ret  TYPE STANDARD TABLE OF ddshretval,
        lv_ini  TYPE i,
        lv_tam  TYPE i,
        lv_seg  TYPE c LENGTH 18,
        lv_ok   TYPE flag.

  PERFORM f_ler_base.

  IF iv_stufe > 0 AND iv_stufe > gv_qtdniv.
    MESSAGE 'Nível inexistente na hierarquia'(w03) TYPE 'S' DISPLAY LIKE 'W'.
    RETURN.
  ENDIF.

  IF iv_stufe > 0.
    READ TABLE gt_niv INTO gs_niv WITH KEY stufe = iv_stufe.
    CHECK sy-subrc = 0.
    lv_tam = gs_niv-tamanho.
    lv_ini = gs_niv-pos_fim - lv_tam.
  ENDIF.

  LOOP AT gt_no INTO ls_no.

    IF iv_stufe > 0 AND ls_no-stufe <> iv_stufe.
      CONTINUE.
    ENDIF.

*   Respeita os níveis já informados na tela
    PERFORM f_bate_niveis USING ls_no-prodh CHANGING lv_ok.
    CHECK lv_ok = 'X'.

    CLEAR ls_f4.
    ls_f4-codigo = ls_no-prodh.

    IF iv_stufe > 0.
      lv_seg = ls_no-prodh+lv_ini(lv_tam).
      ls_f4-segmento = lv_seg.
    ELSE.
      ls_f4-segmento = ls_no-prodh.
    ENDIF.

    READ TABLE gt_txt INTO ls_txt WITH TABLE KEY prodh = ls_no-prodh.
    IF sy-subrc = 0.
      ls_f4-descricao = ls_txt-vtext.
    ENDIF.

    PERFORM f_caminho USING ls_no-prodh ls_f4-descricao
                   CHANGING ls_f4-caminho.

    APPEND ls_f4 TO lt_f4.

  ENDLOOP.

  IF iv_stufe > 0.
    SORT lt_f4 BY segmento codigo.
    DELETE ADJACENT DUPLICATES FROM lt_f4 COMPARING segmento.
  ELSE.
    SORT lt_f4 BY codigo.
  ENDIF.

  IF lt_f4 IS INITIAL.
    MESSAGE 'Nenhum nó encontrado para este nível'(w04)
      TYPE 'S' DISPLAY LIKE 'W'.
    RETURN.
  ENDIF.

  CALL FUNCTION 'F4IF_INT_TABLE_VALUE_REQUEST'
    EXPORTING
      retfield        = 'SEGMENTO'
      dynpprog        = sy-repid
      dynpnr          = sy-dynnr
      dynprofield     = iv_field
      value_org       = 'S'
    TABLES
      value_tab       = lt_f4
      return_tab      = lt_ret
    EXCEPTIONS
      parameter_error = 1
      no_values_found = 2
      OTHERS          = 3.

ENDFORM.                    "f_f4_no

*&---------------------------------------------------------------------*
*& Form f_bate_niveis
*&---------------------------------------------------------------------*
*& Verifica se o código atende aos filtros de nó por nível da tela.
*&---------------------------------------------------------------------*
FORM f_bate_niveis USING    iv_prodh TYPE t179-prodh
                   CHANGING cv_ok    TYPE flag.

  DATA: lv_len TYPE i,
        lv_ini TYPE i,
        lv_seg TYPE c LENGTH 18.

  cv_ok  = 'X'.
  lv_len = strlen( iv_prodh ).

  LOOP AT gt_niv INTO gs_niv.

*   Nível ainda não alcançado por este código: só reprova se houver
*   filtro informado para ele
    lv_ini = gs_niv-pos_fim - gs_niv-tamanho.

    IF gs_niv-pos_fim > lv_len.
      CLEAR lv_seg.
    ELSE.
      lv_seg = iv_prodh+lv_ini(gs_niv-tamanho).
    ENDIF.

    CASE gs_niv-stufe.
      WHEN 1.
        IF s_niv1[] IS NOT INITIAL AND NOT lv_seg IN s_niv1.
          CLEAR cv_ok.
        ENDIF.
      WHEN 2.
        IF s_niv2[] IS NOT INITIAL AND NOT lv_seg IN s_niv2.
          CLEAR cv_ok.
        ENDIF.
      WHEN 3.
        IF s_niv3[] IS NOT INITIAL AND NOT lv_seg IN s_niv3.
          CLEAR cv_ok.
        ENDIF.
      WHEN 4.
        IF s_niv4[] IS NOT INITIAL AND NOT lv_seg IN s_niv4.
          CLEAR cv_ok.
        ENDIF.
    ENDCASE.

    IF cv_ok IS INITIAL.
      EXIT.
    ENDIF.

  ENDLOOP.

ENDFORM.                    "f_bate_niveis

*&---------------------------------------------------------------------*
*& Form f_ler_base
*&---------------------------------------------------------------------*
*& Carrega a T179/T179T inteiras (usadas na validação do pai, no
*& caminho e nas ajudas de pesquisa).
*&---------------------------------------------------------------------*
FORM f_ler_base.

  DATA lv_spras TYPE spras.

  lv_spras = p_spras.
  IF lv_spras IS INITIAL.
    lv_spras = sy-langu.
  ENDIF.

  REFRESH: gt_no, gt_txt.

  SELECT prodh stufe FROM t179 INTO TABLE gt_no.
  SELECT prodh vtext FROM t179t INTO TABLE gt_txt
    WHERE spras = lv_spras.

ENDFORM.                    "f_ler_base

*&---------------------------------------------------------------------*
*& Form f_autorizacao
*&---------------------------------------------------------------------*
*& Edição liberada por STVARV ZSD000_EDIT (opcional). Sem a variável,
*& quem tem a transação pode gravar.
*&---------------------------------------------------------------------*
FORM f_autorizacao.

  PERFORM f_check_stvarv USING gc_var_edit   CHANGING gv_edit.
  PERFORM f_check_stvarv USING gc_var_import CHANGING gv_import.

* Quem não pode editar também não importa
  IF gv_edit IS INITIAL.
    CLEAR gv_import.
    MESSAGE 'Usuário sem permissão de edição - exibição apenas'(w02)
      TYPE 'S' DISPLAY LIKE 'W'.
  ENDIF.

ENDFORM.                    "f_autorizacao

*&---------------------------------------------------------------------*
*& Form f_check_stvarv
*&---------------------------------------------------------------------*
*& Variável STVARV inexistente/vazia libera todo mundo; preenchida,
*& libera só os usuários da lista.
*&---------------------------------------------------------------------*
FORM f_check_stvarv USING    iv_nome TYPE rvari_vnam
                    CHANGING cv_ok   TYPE flag.

  DATA: lt_var TYPE STANDARD TABLE OF tvarvc,
        ls_var TYPE tvarvc.

  cv_ok = 'X'.

  SELECT * FROM tvarvc INTO TABLE lt_var
    WHERE name = iv_nome.

  CHECK lt_var IS NOT INITIAL.

  CLEAR cv_ok.
  LOOP AT lt_var INTO ls_var.
    IF ls_var-low = sy-uname OR ls_var-high = sy-uname.
      cv_ok = 'X'.
      EXIT.
    ENDIF.
  ENDLOOP.

ENDFORM.                    "f_check_stvarv

*&---------------------------------------------------------------------*
*& Form f_carregar
*&---------------------------------------------------------------------*
*& Monta o ALV a partir da T179/T179T.
*&---------------------------------------------------------------------*
FORM f_carregar.

  DATA: lt_no  TYPE STANDARD TABLE OF ty_no,
        ls_no  TYPE ty_no,
        ls_txt TYPE ty_txt,
        lv_cmp TYPE c LENGTH 160,
        lv_ok  TYPE flag,
        lv_pat TYPE string.

  REFRESH gt_alv.

* Base completa (sem filtro) - necessária p/ validar pai e montar caminho
  PERFORM f_ler_base.

* Nós que atendem ao filtro de código / nível
  SELECT prodh stufe FROM t179 INTO TABLE lt_no
    WHERE prodh IN s_prodh
      AND stufe IN s_stufe.

  SORT lt_no BY prodh.

  IF p_text IS NOT INITIAL.
    CONCATENATE '*' p_text '*' INTO lv_pat.
    TRANSLATE lv_pat TO UPPER CASE.
  ENDIF.

  LOOP AT lt_no INTO ls_no.

*   Filtro por nó de cada nível
    PERFORM f_bate_niveis USING ls_no-prodh CHANGING lv_ok.
    CHECK lv_ok = 'X'.

    CLEAR gs_alv.
    gs_alv-prodh = ls_no-prodh.
    gs_alv-stufe = ls_no-stufe.

    READ TABLE gt_txt INTO ls_txt WITH TABLE KEY prodh = ls_no-prodh.
    IF sy-subrc = 0.
      gs_alv-vtext = ls_txt-vtext.
    ENDIF.
    gs_alv-vtext_old = gs_alv-vtext.

    PERFORM f_completar_linha CHANGING gs_alv.

*   Busca livre: descrição do nó e, se marcado, o caminho inteiro
    IF lv_pat IS NOT INITIAL.
      IF p_cam = 'X'.
        CONCATENATE gs_alv-vtext gs_alv-caminho INTO lv_cmp
          SEPARATED BY space.
      ELSE.
        lv_cmp = gs_alv-vtext.
      ENDIF.
      TRANSLATE lv_cmp TO UPPER CASE.
      CHECK lv_cmp CP lv_pat.
    ENDIF.

    APPEND gs_alv TO gt_alv.

  ENDLOOP.

  IF p_mat = 'X'.
    PERFORM f_contar_materiais.
  ENDIF.

  PERFORM f_montar_celltab.

ENDFORM.                    "f_carregar

*&---------------------------------------------------------------------*
*& Form f_completar_linha
*&---------------------------------------------------------------------*
*& Deriva nível, nó pai, descrição do pai, caminho e ícone.
*&---------------------------------------------------------------------*
FORM f_completar_linha CHANGING cs_alv TYPE ty_alv.

  DATA: lv_len   TYPE i,
        lv_ok    TYPE flag,
        lv_stufe TYPE t179-stufe,
        ls_txt   TYPE ty_txt.

  CLEAR: cs_alv-pai, cs_alv-pai_text, cs_alv-caminho, cs_alv-status.

  TRANSLATE cs_alv-prodh TO UPPER CASE.
  lv_len = strlen( cs_alv-prodh ).

  IF lv_len = 0.
    cs_alv-status = icon_led_yellow.
    RETURN.
  ENDIF.

* Nível: dos nós que já existem vem da própria T179 (é o que o SAP
* usa); só o nó novo tem o nível deduzido do tamanho do código.
  PERFORM f_nivel_do_codigo USING cs_alv-prodh
                         CHANGING lv_stufe lv_ok.
  IF lv_ok IS INITIAL.
    cs_alv-status = icon_led_red.
    RETURN.
  ENDIF.

  IF cs_alv-novo = 'X' OR cs_alv-stufe IS INITIAL.
    cs_alv-stufe = lv_stufe.
  ENDIF.

* Nó pai
  PERFORM f_pai_do_codigo USING cs_alv-prodh cs_alv-stufe
                       CHANGING cs_alv-pai.
  IF cs_alv-pai IS NOT INITIAL.
    READ TABLE gt_txt INTO ls_txt WITH TABLE KEY prodh = cs_alv-pai.
    IF sy-subrc = 0.
      cs_alv-pai_text = ls_txt-vtext.
    ENDIF.
  ENDIF.

  PERFORM f_caminho USING cs_alv-prodh cs_alv-vtext
                 CHANGING cs_alv-caminho.

  PERFORM f_quebrar_niveis CHANGING cs_alv.

* Ícone conforme a ação pendente
  CASE cs_alv-acao.
    WHEN 'I'.  cs_alv-status = icon_create.
    WHEN 'U'.  cs_alv-status = icon_change.
    WHEN 'D'.  cs_alv-status = icon_delete.
    WHEN OTHERS. cs_alv-status = icon_led_green.
  ENDCASE.

ENDFORM.                    "f_completar_linha

*&---------------------------------------------------------------------*
*& Form f_quebrar_niveis
*&---------------------------------------------------------------------*
*& Quebra o código nos segmentos de cada nível e busca a descrição de
*& cada um - é a visão da planilha do usuário:
*&   Y0011Y0005Y0027 => Y0011 | Y0005 | Y0027
*&---------------------------------------------------------------------*
FORM f_quebrar_niveis CHANGING cs_alv TYPE ty_alv.

  DATA: lv_len  TYPE i,
        lv_ini  TYPE i,
        lv_seg  TYPE c LENGTH 18,
        lv_pref TYPE t179-prodh,
        lv_txt  TYPE t179t-vtext,
        ls_txt  TYPE ty_txt.

  CLEAR: cs_alv-niv1, cs_alv-txt1, cs_alv-niv2, cs_alv-txt2,
         cs_alv-niv3, cs_alv-txt3, cs_alv-niv4, cs_alv-txt4.

  lv_len = strlen( cs_alv-prodh ).

  LOOP AT gt_niv INTO gs_niv.

    IF gs_niv-pos_fim > lv_len OR gs_niv-stufe > gc_max_niv.
      EXIT.
    ENDIF.

    lv_ini = gs_niv-pos_fim - gs_niv-tamanho.
    lv_seg = cs_alv-prodh+lv_ini(gs_niv-tamanho).

    CLEAR: lv_pref, lv_txt.
    lv_pref = cs_alv-prodh(gs_niv-pos_fim).

    IF gs_niv-pos_fim = lv_len.
      lv_txt = cs_alv-vtext.            " o próprio nó (pode estar em edição)
    ELSE.
      READ TABLE gt_txt INTO ls_txt WITH TABLE KEY prodh = lv_pref.
      IF sy-subrc = 0.
        lv_txt = ls_txt-vtext.
      ENDIF.
    ENDIF.

    CASE gs_niv-stufe.
      WHEN 1. cs_alv-niv1 = lv_seg. cs_alv-txt1 = lv_txt.
      WHEN 2. cs_alv-niv2 = lv_seg. cs_alv-txt2 = lv_txt.
      WHEN 3. cs_alv-niv3 = lv_seg. cs_alv-txt3 = lv_txt.
      WHEN 4. cs_alv-niv4 = lv_seg. cs_alv-txt4 = lv_txt.
    ENDCASE.

  ENDLOOP.

ENDFORM.                    "f_quebrar_niveis

*&---------------------------------------------------------------------*
*& Form f_nivel_do_codigo
*&---------------------------------------------------------------------*
*& O nível é o segmento em que cai a última posição preenchida do
*& código. Com 5-5-8: até 5 posições = nível 1, de 6 a 10 = nível 2,
*& de 11 a 18 = nível 3.
*&
*& O último segmento NÃO precisa estar completo - é assim no SAP e é o
*& caso aqui: Y0011Y0005Y0027 tem 15 posições e é nível 3 mesmo com a
*& PRODHS reservando 8 para o terceiro nível.
*&---------------------------------------------------------------------*
FORM f_nivel_do_codigo USING    iv_prodh TYPE t179-prodh
                       CHANGING cv_stufe TYPE t179-stufe
                                cv_ok    TYPE flag.

  DATA lv_len TYPE i.

  CLEAR: cv_stufe, cv_ok.
  lv_len = strlen( iv_prodh ).

  CHECK lv_len > 0.

  LOOP AT gt_niv INTO gs_niv.
    IF lv_len <= gs_niv-pos_fim.
      cv_stufe = gs_niv-stufe.
      cv_ok    = 'X'.
      EXIT.
    ENDIF.
  ENDLOOP.

ENDFORM.                    "f_nivel_do_codigo

*&---------------------------------------------------------------------*
*& Form f_pai_do_codigo
*&---------------------------------------------------------------------*
FORM f_pai_do_codigo USING    iv_prodh TYPE t179-prodh
                              iv_stufe TYPE t179-stufe
                     CHANGING cv_pai   TYPE t179-prodh.

  DATA: lv_ant TYPE t179-stufe,
        lv_pos TYPE i.

  CLEAR cv_pai.
  CHECK iv_stufe > 1.

  lv_ant = iv_stufe - 1.
  READ TABLE gt_niv INTO gs_niv WITH KEY stufe = lv_ant.
  CHECK sy-subrc = 0.

  lv_pos = gs_niv-pos_fim.
  cv_pai = iv_prodh(lv_pos).

ENDFORM.                    "f_pai_do_codigo

*&---------------------------------------------------------------------*
*& Form f_caminho
*&---------------------------------------------------------------------*
*& Concatena a descrição de cada nível: "Insumos / Defensivos / Soja".
*&---------------------------------------------------------------------*
FORM f_caminho USING    iv_prodh   TYPE t179-prodh
                        iv_vtext   TYPE t179t-vtext
               CHANGING cv_caminho TYPE c.

  DATA: lv_len  TYPE i,
        lv_pos  TYPE i,
        lv_pref TYPE t179-prodh,
        lv_txt  TYPE t179t-vtext,
        ls_txt  TYPE ty_txt.

  CLEAR cv_caminho.
  lv_len = strlen( iv_prodh ).

  LOOP AT gt_niv INTO gs_niv.

    lv_pos = gs_niv-pos_fim.
    IF lv_pos > lv_len.
      EXIT.
    ENDIF.

    CLEAR lv_pref.
    lv_pref = iv_prodh(lv_pos).

    IF lv_pos = lv_len.
*     O próprio nó: usa o texto da tela (pode estar sendo editado)
      lv_txt = iv_vtext.
    ELSE.
      CLEAR lv_txt.
      READ TABLE gt_txt INTO ls_txt WITH TABLE KEY prodh = lv_pref.
      IF sy-subrc = 0.
        lv_txt = ls_txt-vtext.
      ELSE.
        lv_txt = '???'.
      ENDIF.
    ENDIF.

    IF cv_caminho IS INITIAL.
      cv_caminho = lv_txt.
    ELSE.
      CONCATENATE cv_caminho lv_txt INTO cv_caminho SEPARATED BY ' / '.
    ENDIF.

  ENDLOOP.

ENDFORM.                    "f_caminho

*&---------------------------------------------------------------------*
*& Form f_contar_materiais
*&---------------------------------------------------------------------*
*& Quantos materiais apontam para cada nó (MARA-PRDHA).
*&---------------------------------------------------------------------*
FORM f_contar_materiais.

  TYPES: BEGIN OF ty_cnt,
           prdha TYPE mara-prdha,
           qtd   TYPE i,
         END OF ty_cnt.

  DATA: lt_cnt TYPE SORTED TABLE OF ty_cnt WITH UNIQUE KEY prdha,
        ls_cnt TYPE ty_cnt.

  FIELD-SYMBOLS <fs> TYPE ty_alv.

  SELECT prdha COUNT(*) FROM mara
    INTO TABLE lt_cnt
    WHERE prdha <> space
    GROUP BY prdha.

  LOOP AT gt_alv ASSIGNING <fs>.
    READ TABLE lt_cnt INTO ls_cnt WITH TABLE KEY prdha = <fs>-prodh.
    IF sy-subrc = 0.
      <fs>-qtd_mat = ls_cnt-qtd.
    ELSE.
      CLEAR <fs>-qtd_mat.
    ENDIF.
  ENDLOOP.

ENDFORM.                    "f_contar_materiais

*&---------------------------------------------------------------------*
*& Form f_montar_celltab
*&---------------------------------------------------------------------*
*& O código só é editável em linha nova; a descrição é sempre editável
*& (se o usuário tiver permissão). Linha marcada p/ eliminar trava.
*&---------------------------------------------------------------------*
FORM f_montar_celltab.

  DATA: lt_sty TYPE lvc_t_styl,
        ls_sty TYPE lvc_s_styl.

  FIELD-SYMBOLS <fs> TYPE ty_alv.

  LOOP AT gt_alv ASSIGNING <fs>.

    REFRESH lt_sty.

    CLEAR ls_sty.
    ls_sty-fieldname = 'PRODH'.
    IF <fs>-novo = 'X' AND <fs>-acao <> 'D' AND gv_edit = 'X'.
      ls_sty-style = cl_gui_alv_grid=>mc_style_enabled.
    ELSE.
      ls_sty-style = cl_gui_alv_grid=>mc_style_disabled.
    ENDIF.
    INSERT ls_sty INTO TABLE lt_sty.

    CLEAR ls_sty.
    ls_sty-fieldname = 'VTEXT'.
    IF <fs>-acao <> 'D' AND gv_edit = 'X'.
      ls_sty-style = cl_gui_alv_grid=>mc_style_enabled.
    ELSE.
      ls_sty-style = cl_gui_alv_grid=>mc_style_disabled.
    ENDIF.
    INSERT ls_sty INTO TABLE lt_sty.

    <fs>-celltab = lt_sty.

  ENDLOOP.

ENDFORM.                    "f_montar_celltab

*&---------------------------------------------------------------------*
*& Module status_0100 OUTPUT
*&---------------------------------------------------------------------*
MODULE status_0100 OUTPUT.
  SET PF-STATUS 'STAT0100'.
  PERFORM f_exibir_grid.
ENDMODULE.                    "status_0100 OUTPUT

*&---------------------------------------------------------------------*
*& Module exit_command INPUT   (AT EXIT-COMMAND)
*&---------------------------------------------------------------------*
MODULE exit_command INPUT.
  PERFORM f_sair.
* Se f_sair não saiu (usuário desistiu no popup), zera o ok-code para
* o PAI normal não perguntar de novo.
  CLEAR gv_okcode.
ENDMODULE.                    "exit_command INPUT

*&---------------------------------------------------------------------*
*& Module user_command_0100 INPUT
*&---------------------------------------------------------------------*
MODULE user_command_0100 INPUT.

  DATA lv_ok TYPE sy-ucomm.
  lv_ok = gv_okcode.
  CLEAR gv_okcode.

  CASE lv_ok.
    WHEN 'SAVE'.
      PERFORM f_salvar.
    WHEN 'BACK' OR 'EXIT' OR 'CANCEL'.
      PERFORM f_sair.
  ENDCASE.

ENDMODULE.                    "user_command_0100 INPUT

*&---------------------------------------------------------------------*
*& Form f_exibir_grid
*&---------------------------------------------------------------------*
FORM f_exibir_grid.

  IF go_grid IS NOT INITIAL.
    RETURN.
  ENDIF.

* Docking ancorado na tela 0100 - dispensa desenhar custom control
  CREATE OBJECT go_dock
    EXPORTING
      repid     = sy-repid
      dynnr     = '0100'
      side      = cl_gui_docking_container=>dock_at_left
      extension = 99999
    EXCEPTIONS
      OTHERS    = 1.
  IF sy-subrc <> 0.
    MESSAGE 'Erro ao criar o container do ALV'(e01) TYPE 'E'.
  ENDIF.

  CREATE OBJECT go_grid
    EXPORTING
      i_parent = go_dock.

  SET HANDLER lcl_evt=>on_toolbar               FOR go_grid.
  SET HANDLER lcl_evt=>on_user_command          FOR go_grid.
  SET HANDLER lcl_evt=>on_data_changed_finished FOR go_grid.

  PERFORM f_montar_fcat.

  CLEAR gs_layout.
  gs_layout-zebra      = 'X'.
  gs_layout-cwidth_opt = 'X'.
  gs_layout-sel_mode   = 'A'.
  gs_layout-stylefname = 'CELLTAB'.
  gs_layout-grid_title = 'Hierarquia de produtos (T179)'(h01).

  CALL METHOD go_grid->set_table_for_first_display
    EXPORTING
      i_save                        = 'A'
      is_layout                     = gs_layout
    CHANGING
      it_outtab                     = gt_alv
      it_fieldcatalog               = gt_fcat
    EXCEPTIONS
      invalid_parameter_combination = 1
      program_error                 = 2
      too_many_lines                = 3
      OTHERS                        = 4.
  IF sy-subrc <> 0.
    MESSAGE 'Erro ao exibir o ALV'(e02) TYPE 'E'.
  ENDIF.

  IF gv_edit = 'X'.
    CALL METHOD go_grid->set_ready_for_input
      EXPORTING
        i_ready_for_input = 1.
  ENDIF.

  CALL METHOD go_grid->register_edit_event
    EXPORTING
      i_event_id = cl_gui_alv_grid=>mc_evt_modified.

ENDFORM.                    "f_exibir_grid

*&---------------------------------------------------------------------*
*& Form f_montar_fcat
*&---------------------------------------------------------------------*
FORM f_montar_fcat.

  REFRESH gt_fcat.

  add_col 'STATUS'   'St.'                      4.
  READ TABLE gt_fcat INTO gs_fcat INDEX 1.
  gs_fcat-icon      = 'X'.
  gs_fcat-just      = 'C'.
  MODIFY gt_fcat FROM gs_fcat INDEX 1.

  add_col 'PRODH'    'Hierarquia'              18.
  READ TABLE gt_fcat INTO gs_fcat WITH KEY fieldname = 'PRODH'.
  gs_fcat-ref_table = 'T179'.
  gs_fcat-ref_field = 'PRODH'.
  gs_fcat-key       = 'X'.
  gs_fcat-edit      = 'X'.        " liberado só p/ linha nova (CELLTAB)
  MODIFY gt_fcat FROM gs_fcat INDEX sy-tabix.

  add_col 'STUFE'    'Nível'                    5.
  add_col 'VTEXT'    'Descrição'               20.
  READ TABLE gt_fcat INTO gs_fcat WITH KEY fieldname = 'VTEXT'.
  gs_fcat-ref_table = 'T179T'.
  gs_fcat-ref_field = 'VTEXT'.
  gs_fcat-edit      = 'X'.
  MODIFY gt_fcat FROM gs_fcat INDEX sy-tabix.

* Uma coluna por nível (segmento + descrição), como na planilha
  DATA: lv_c1 TYPE c LENGTH 20,
        lv_c2 TYPE c LENGTH 20,
        lv_n  TYPE c LENGTH 2.

  LOOP AT gt_niv INTO gs_niv.

    IF gs_niv-stufe > gc_max_niv.
      EXIT.
    ENDIF.

    lv_n = gs_niv-stufe. CONDENSE lv_n.
    CONCATENATE 'Nível'  lv_n INTO lv_c1 SEPARATED BY space.
    CONCATENATE 'Descr.' lv_c1 INTO lv_c2 SEPARATED BY space.

    CASE gs_niv-stufe.
      WHEN 1.
        add_col 'NIV1' lv_c1 gs_niv-tamanho.
        add_col 'TXT1' lv_c2 20.
      WHEN 2.
        add_col 'NIV2' lv_c1 gs_niv-tamanho.
        add_col 'TXT2' lv_c2 20.
      WHEN 3.
        add_col 'NIV3' lv_c1 gs_niv-tamanho.
        add_col 'TXT3' lv_c2 20.
      WHEN 4.
        add_col 'NIV4' lv_c1 gs_niv-tamanho.
        add_col 'TXT4' lv_c2 20.
    ENDCASE.

  ENDLOOP.

  add_col 'PAI'      'Nó pai'                  18.
  add_col 'PAI_TEXT' 'Descrição do pai'        20.
  add_col 'CAMINHO'  'Caminho completo'        60.
  add_col 'QTD_MAT'  'Materiais'                9.
  add_col 'MSG'      'Observação'              50.

  IF p_mat IS INITIAL.
    READ TABLE gt_fcat INTO gs_fcat WITH KEY fieldname = 'QTD_MAT'.
    IF sy-subrc = 0.
      gs_fcat-no_out = 'X'.
      MODIFY gt_fcat FROM gs_fcat INDEX sy-tabix.
    ENDIF.
  ENDIF.

ENDFORM.                    "f_montar_fcat

*&---------------------------------------------------------------------*
*& Form f_toolbar
*&---------------------------------------------------------------------*
*& Botões próprios na barra do grid (não exigem entradas no GUI status)
*&---------------------------------------------------------------------*
FORM f_toolbar USING po_object TYPE REF TO cl_alv_event_toolbar_set.

  DATA ls_btn TYPE stb_button.

* ---- Busca e filtros (sempre disponíveis, mesmo em exibição) ----
  CLEAR ls_btn.
  ls_btn-butn_type = 3.                       " separador
  APPEND ls_btn TO po_object->mt_toolbar.

  CLEAR ls_btn.
  ls_btn-function  = 'BUSCA'.
  ls_btn-icon      = icon_search.
  ls_btn-text      = 'Buscar'.
  ls_btn-quickinfo = 'Procura texto no código, na descrição ou no caminho'.
  APPEND ls_btn TO po_object->mt_toolbar.

  CLEAR ls_btn.
  ls_btn-function  = 'BUSCAN'.
  ls_btn-icon      = icon_arrow_right.
  ls_btn-text      = 'Próxima'.
  ls_btn-quickinfo = 'Próxima ocorrência da última busca'.
  APPEND ls_btn TO po_object->mt_toolbar.

  CLEAR ls_btn.
  ls_btn-function  = 'FILTNO'.
  ls_btn-icon      = icon_filter.
  ls_btn-text      = 'Filtrar pelo nó'.
  ls_btn-quickinfo = 'Mostra só o nó selecionado e os subníveis dele'.
  APPEND ls_btn TO po_object->mt_toolbar.

  CLEAR ls_btn.
  ls_btn-function  = 'FILTOFF'.
  ls_btn-text      = 'Limpar filtro'.
  ls_btn-quickinfo = 'Remove o filtro do grid'.
  APPEND ls_btn TO po_object->mt_toolbar.

* ---- Excel ----
  CLEAR ls_btn.
  ls_btn-butn_type = 3.
  APPEND ls_btn TO po_object->mt_toolbar.

  CLEAR ls_btn.
  ls_btn-function  = 'EXPORT'.
  ls_btn-icon      = icon_xls.
  ls_btn-text      = 'Exportar Excel'.
  ls_btn-quickinfo = 'Grava o conteúdo do grid no layout de carga (.xlsx)'.
  APPEND ls_btn TO po_object->mt_toolbar.

  IF gv_import = 'X'.
    CLEAR ls_btn.
    ls_btn-function  = 'IMPORT'.
    ls_btn-icon      = icon_import.
    ls_btn-text      = 'Importar Excel'.
    ls_btn-quickinfo = 'Lê a planilha de carga e traz as linhas para o grid'.
    APPEND ls_btn TO po_object->mt_toolbar.
  ENDIF.

* ---- Manutenção (só para quem pode gravar) ----
  CHECK gv_edit = 'X'.

  CLEAR ls_btn.
  ls_btn-butn_type = 3.
  APPEND ls_btn TO po_object->mt_toolbar.

  CLEAR ls_btn.
  ls_btn-function  = 'INS'.
  ls_btn-icon      = icon_create.
  ls_btn-text      = 'Inserir nó'.
  ls_btn-quickinfo = 'Cria uma linha nova de 1º nível'.
  APPEND ls_btn TO po_object->mt_toolbar.

  CLEAR ls_btn.
  ls_btn-function  = 'CHILD'.
  ls_btn-icon      = icon_insert_row.
  ls_btn-text      = 'Inserir subnível'.
  ls_btn-quickinfo = 'Cria um nó filho do nó selecionado'.
  APPEND ls_btn TO po_object->mt_toolbar.

  CLEAR ls_btn.
  ls_btn-function  = 'DEL'.
  ls_btn-icon      = icon_delete_row.
  ls_btn-text      = 'Eliminar'.
  ls_btn-quickinfo = 'Marca as linhas selecionadas para eliminação'.
  APPEND ls_btn TO po_object->mt_toolbar.

  CLEAR ls_btn.
  ls_btn-function  = 'UNDO'.
  ls_btn-icon      = icon_system_undo.
  ls_btn-text      = 'Desfazer'.
  ls_btn-quickinfo = 'Desfaz a marcação / descarta a linha nova'.
  APPEND ls_btn TO po_object->mt_toolbar.

  CLEAR ls_btn.
  ls_btn-butn_type = 3.
  APPEND ls_btn TO po_object->mt_toolbar.

  CLEAR ls_btn.
  ls_btn-function  = 'SAVE'.
  ls_btn-icon      = icon_system_save.
  ls_btn-text      = 'Gravar'.
  ls_btn-quickinfo = 'Valida e grava as alterações'.
  APPEND ls_btn TO po_object->mt_toolbar.

  CLEAR ls_btn.
  ls_btn-function  = 'RELOAD'.
  ls_btn-icon      = icon_refresh.
  ls_btn-text      = 'Recarregar'.
  ls_btn-quickinfo = 'Relê do banco e descarta as edições'.
  APPEND ls_btn TO po_object->mt_toolbar.

ENDFORM.                    "f_toolbar

*&---------------------------------------------------------------------*
*& Form f_grid_command
*&---------------------------------------------------------------------*
FORM f_grid_command USING iv_ucomm TYPE sy-ucomm.

  CASE iv_ucomm.
    WHEN 'INS'.     PERFORM f_inserir USING space.
    WHEN 'CHILD'.   PERFORM f_inserir USING 'X'.
    WHEN 'DEL'.     PERFORM f_eliminar.
    WHEN 'UNDO'.    PERFORM f_desfazer.
    WHEN 'SAVE'.    PERFORM f_salvar.
    WHEN 'RELOAD'.  PERFORM f_recarregar.
    WHEN 'BUSCA'.   PERFORM f_buscar USING 'X'.
    WHEN 'BUSCAN'.  PERFORM f_buscar USING space.
    WHEN 'FILTNO'.  PERFORM f_filtrar_no.
    WHEN 'FILTOFF'. PERFORM f_limpar_filtro.
    WHEN 'EXPORT'.  PERFORM f_exportar_xlsx.
    WHEN 'IMPORT'.  PERFORM f_importar_xlsx.
  ENDCASE.

ENDFORM.                    "f_grid_command

*&---------------------------------------------------------------------*
*& Form f_inserir
*&---------------------------------------------------------------------*
*& iv_filho = 'X' -> pré-preenche com o código do nó selecionado.
*&---------------------------------------------------------------------*
FORM f_inserir USING iv_filho TYPE c.

  DATA: lt_rows TYPE lvc_t_row,
        ls_row  TYPE lvc_s_row,
        ls_sel  TYPE ty_alv,
        lv_max  TYPE i,
        lv_pos  TYPE i.

  CALL METHOD go_grid->check_changed_data.

  CLEAR gs_alv.

  IF iv_filho = 'X'.

    CALL METHOD go_grid->get_selected_rows
      IMPORTING
        et_index_rows = lt_rows.

    READ TABLE lt_rows INTO ls_row INDEX 1.
    IF sy-subrc <> 0.
      MESSAGE 'Selecione o nó pai antes de inserir o subnível'(e03)
        TYPE 'S' DISPLAY LIKE 'E'.
      RETURN.
    ENDIF.

    READ TABLE gt_alv INTO ls_sel INDEX ls_row-index.
    IF sy-subrc <> 0.
      RETURN.
    ENDIF.

*   O pai precisa estar num nível que ainda tenha filho abaixo
    DESCRIBE TABLE gt_niv LINES lv_max.
    IF ls_sel-stufe >= lv_max.
      MESSAGE 'O nó selecionado já está no último nível da hierarquia'(e04)
        TYPE 'S' DISPLAY LIKE 'E'.
      RETURN.
    ENDIF.

    READ TABLE gt_niv INTO gs_niv WITH KEY stufe = ls_sel-stufe.
    IF sy-subrc = 0.
      lv_pos = gs_niv-pos_fim.
      gs_alv-prodh = ls_sel-prodh(lv_pos).
    ENDIF.

  ENDIF.

  gs_alv-novo   = 'X'.
  gs_alv-acao   = 'I'.
  gs_alv-status = icon_create.

  APPEND gs_alv TO gt_alv.

  PERFORM f_montar_celltab.
  PERFORM f_refresh.

ENDFORM.                    "f_inserir

*&---------------------------------------------------------------------*
*& Form f_eliminar
*&---------------------------------------------------------------------*
FORM f_eliminar.

  DATA: lt_rows TYPE lvc_t_row,
        ls_row  TYPE lvc_s_row.

  FIELD-SYMBOLS <fs> TYPE ty_alv.

  CALL METHOD go_grid->check_changed_data.

  CALL METHOD go_grid->get_selected_rows
    IMPORTING
      et_index_rows = lt_rows.

  IF lt_rows IS INITIAL.
    MESSAGE 'Selecione ao menos uma linha'(e05) TYPE 'S' DISPLAY LIKE 'E'.
    RETURN.
  ENDIF.

  LOOP AT lt_rows INTO ls_row.
    READ TABLE gt_alv ASSIGNING <fs> INDEX ls_row-index.
    CHECK sy-subrc = 0.
    IF <fs>-novo = 'X'.
      CONTINUE.                     " linha nova é descartada no UNDO
    ENDIF.
    <fs>-acao   = 'D'.
    <fs>-status = icon_delete.
    CLEAR <fs>-msg.
  ENDLOOP.

  PERFORM f_montar_celltab.
  PERFORM f_refresh.

ENDFORM.                    "f_eliminar

*&---------------------------------------------------------------------*
*& Form f_desfazer
*&---------------------------------------------------------------------*
FORM f_desfazer.

  DATA: lt_rows TYPE lvc_t_row,
        ls_row  TYPE lvc_s_row.

  FIELD-SYMBOLS <fs> TYPE ty_alv.

  CALL METHOD go_grid->check_changed_data.

  CALL METHOD go_grid->get_selected_rows
    IMPORTING
      et_index_rows = lt_rows.

  IF lt_rows IS INITIAL.
    MESSAGE 'Selecione ao menos uma linha'(e05) TYPE 'S' DISPLAY LIKE 'E'.
    RETURN.
  ENDIF.

  SORT lt_rows BY index DESCENDING.

  LOOP AT lt_rows INTO ls_row.

    READ TABLE gt_alv ASSIGNING <fs> INDEX ls_row-index.
    CHECK sy-subrc = 0.

    IF <fs>-novo = 'X'.
      DELETE gt_alv INDEX ls_row-index.
      CONTINUE.
    ENDIF.

    <fs>-vtext = <fs>-vtext_old.
    CLEAR: <fs>-acao, <fs>-msg.
    PERFORM f_completar_linha CHANGING <fs>.

  ENDLOOP.

  PERFORM f_montar_celltab.
  PERFORM f_refresh.

ENDFORM.                    "f_desfazer

*&---------------------------------------------------------------------*
*& Form f_recarregar
*&---------------------------------------------------------------------*
FORM f_recarregar.

  DATA lv_ans TYPE c LENGTH 1.

  CALL FUNCTION 'POPUP_TO_CONFIRM'
    EXPORTING
      titlebar              = 'Recarregar'
      text_question         = 'Descartar as alterações não gravadas?'
      default_button        = '2'
      display_cancel_button = ' '
    IMPORTING
      answer                = lv_ans
    EXCEPTIONS
      OTHERS                = 1.

  CHECK lv_ans = '1'.

  PERFORM f_carregar.
  PERFORM f_refresh.

ENDFORM.                    "f_recarregar

*&---------------------------------------------------------------------*
*& Form f_atualizar_derivados
*&---------------------------------------------------------------------*
*& Após qualquer digitação: recalcula nível/pai/caminho e a ação.
*&---------------------------------------------------------------------*
FORM f_atualizar_derivados.

  FIELD-SYMBOLS <fs> TYPE ty_alv.

  LOOP AT gt_alv ASSIGNING <fs>.

    CHECK <fs>-acao <> 'D'.

    IF <fs>-novo = 'X'.
      <fs>-acao = 'I'.
    ELSEIF <fs>-vtext <> <fs>-vtext_old.
      <fs>-acao = 'U'.
    ELSE.
      CLEAR <fs>-acao.
    ENDIF.

    PERFORM f_completar_linha CHANGING <fs>.

  ENDLOOP.

  PERFORM f_montar_celltab.
  PERFORM f_refresh.

ENDFORM.                    "f_atualizar_derivados

*&---------------------------------------------------------------------*
*& Form f_refresh
*&---------------------------------------------------------------------*
FORM f_refresh.

  DATA: ls_stbl TYPE lvc_s_stbl.

  CHECK go_grid IS NOT INITIAL.

  ls_stbl-row = 'X'.
  ls_stbl-col = 'X'.

  CALL METHOD go_grid->refresh_table_display
    EXPORTING
      is_stable = ls_stbl.

ENDFORM.                    "f_refresh

*&---------------------------------------------------------------------*
*& Form f_buscar
*&---------------------------------------------------------------------*
*& Procura um texto no código, na descrição ou no caminho e posiciona
*& o cursor na linha. iv_novo = 'X' pergunta o texto; em branco vai
*& para a próxima ocorrência.
*&---------------------------------------------------------------------*
FORM f_buscar USING iv_novo TYPE c.

  DATA: lv_pat  TYPE string,
        lv_cmp  TYPE c LENGTH 200,
        lv_ini  TYPE i,
        lv_ach  TYPE i,
        lv_txt  TYPE c LENGTH 20,
        lv_msg  TYPE c LENGTH 100,
        ls_roid TYPE lvc_s_roid,
        ls_row  TYPE lvc_s_row,
        lt_rows TYPE lvc_t_row.

  IF iv_novo = 'X' OR gv_find IS INITIAL.
    PERFORM f_popup_texto CHANGING gv_find.
    IF gv_find IS INITIAL.
      RETURN.
    ENDIF.
    CLEAR gv_findidx.
  ENDIF.

  CONCATENATE '*' gv_find '*' INTO lv_pat.
  TRANSLATE lv_pat TO UPPER CASE.

  lv_ini = gv_findidx + 1.

  LOOP AT gt_alv INTO gs_alv FROM lv_ini.
    CONCATENATE gs_alv-prodh gs_alv-vtext gs_alv-caminho INTO lv_cmp
      SEPARATED BY space.
    TRANSLATE lv_cmp TO UPPER CASE.
    IF lv_cmp CP lv_pat.
      lv_ach = sy-tabix.
      EXIT.
    ENDIF.
  ENDLOOP.

* Não achou daqui pra frente: recomeça do topo
  IF lv_ach IS INITIAL AND gv_findidx > 0.
    LOOP AT gt_alv INTO gs_alv.
      CONCATENATE gs_alv-prodh gs_alv-vtext gs_alv-caminho INTO lv_cmp
        SEPARATED BY space.
      TRANSLATE lv_cmp TO UPPER CASE.
      IF lv_cmp CP lv_pat.
        lv_ach = sy-tabix.
        EXIT.
      ENDIF.
    ENDLOOP.
  ENDIF.

  IF lv_ach IS INITIAL.
    CLEAR gv_findidx.
    CONCATENATE 'Nenhuma ocorrência de' gv_find INTO lv_msg
      SEPARATED BY space.
    MESSAGE lv_msg TYPE 'S' DISPLAY LIKE 'W'.
    RETURN.
  ENDIF.

  gv_findidx = lv_ach.

  ls_row-index = gv_findidx.
  APPEND ls_row TO lt_rows.
  CALL METHOD go_grid->set_selected_rows
    EXPORTING
      it_index_rows = lt_rows.

  ls_roid-row_id = gv_findidx.
  CALL METHOD go_grid->set_current_cell_via_id
    EXPORTING
      is_row_no = ls_roid.

  PERFORM f_refresh.

  lv_txt = gv_findidx. CONDENSE lv_txt.
  CONCATENATE 'Encontrado na linha' lv_txt INTO lv_msg SEPARATED BY space.
  MESSAGE lv_msg TYPE 'S'.

ENDFORM.                    "f_buscar

*&---------------------------------------------------------------------*
*& Form f_popup_texto
*&---------------------------------------------------------------------*
FORM f_popup_texto CHANGING cv_txt TYPE c.

  DATA: lt_f   TYPE STANDARD TABLE OF sval,
        ls_f   TYPE sval,
        lv_ret TYPE c LENGTH 1.

  ls_f-tabname   = 'T179T'.
  ls_f-fieldname = 'VTEXT'.
  ls_f-fieldtext = 'Procurar'.
  ls_f-value     = cv_txt.
  APPEND ls_f TO lt_f.

  CALL FUNCTION 'POPUP_GET_VALUES'
    EXPORTING
      popup_title     = 'Buscar na hierarquia'
    IMPORTING
      returncode      = lv_ret
    TABLES
      fields          = lt_f
    EXCEPTIONS
      error_in_fields = 1
      OTHERS          = 2.

  IF sy-subrc <> 0 OR lv_ret = 'A'.
    RETURN.
  ENDIF.

  READ TABLE lt_f INTO ls_f INDEX 1.
  IF sy-subrc = 0.
    cv_txt = ls_f-value.
  ENDIF.

ENDFORM.                    "f_popup_texto

*&---------------------------------------------------------------------*
*& Form f_filtrar_no
*&---------------------------------------------------------------------*
*& Filtra o grid pelo nó selecionado e toda a subárvore dele.
*&---------------------------------------------------------------------*
FORM f_filtrar_no.

  DATA: lt_rows TYPE lvc_t_row,
        ls_row  TYPE lvc_s_row,
        ls_sel  TYPE ty_alv,
        lt_filt TYPE lvc_t_filt,
        ls_filt TYPE lvc_s_filt,
        lv_len  TYPE i,
        lv_msg  TYPE c LENGTH 100.

  CALL METHOD go_grid->get_selected_rows
    IMPORTING
      et_index_rows = lt_rows.

  READ TABLE lt_rows INTO ls_row INDEX 1.
  IF sy-subrc <> 0.
    MESSAGE 'Selecione o nó que quer filtrar'(e10) TYPE 'S' DISPLAY LIKE 'E'.
    RETURN.
  ENDIF.

  READ TABLE gt_alv INTO ls_sel INDEX ls_row-index.
  IF sy-subrc <> 0 OR ls_sel-prodh IS INITIAL.
    RETURN.
  ENDIF.

  lv_len = strlen( ls_sel-prodh ).

  ls_filt-fieldname = 'PRODH'.
  ls_filt-sign      = 'I'.
  ls_filt-option    = 'CP'.
  CONCATENATE ls_sel-prodh(lv_len) '*' INTO ls_filt-low.
  APPEND ls_filt TO lt_filt.

  CALL METHOD go_grid->set_filter_criteria
    EXPORTING
      it_filter = lt_filt.

  PERFORM f_refresh.

  CONCATENATE 'Filtrado pelo nó' ls_sel-prodh(lv_len) INTO lv_msg
    SEPARATED BY space.
  MESSAGE lv_msg TYPE 'S'.

ENDFORM.                    "f_filtrar_no

*&---------------------------------------------------------------------*
*& Form f_limpar_filtro
*&---------------------------------------------------------------------*
FORM f_limpar_filtro.

  DATA lt_filt TYPE lvc_t_filt.

  CALL METHOD go_grid->set_filter_criteria
    EXPORTING
      it_filter = lt_filt.

  PERFORM f_refresh.

  MESSAGE 'Filtro removido'(s02) TYPE 'S'.

ENDFORM.                    "f_limpar_filtro

*&---------------------------------------------------------------------*
*& Form f_exportar_xlsx
*&---------------------------------------------------------------------*
*& Grava o conteúdo do grid em .xlsx no mesmo layout aceito pela
*& importação (segmentos por nível + código completo + descrição).
*& Com o grid vazio, sai só o cabeçalho = planilha modelo.
*&---------------------------------------------------------------------*
FORM f_exportar_xlsx.

  DATA: lt_exp     TYPE STANDARD TABLE OF ty_exp,
        ls_exp     TYPE ty_exp,
        lv_xstring TYPE xstring,
        lt_bin     TYPE STANDARD TABLE OF solix,
        lv_size    TYPE i,
        lv_name    TYPE string,
        lv_path    TYPE string,
        lv_full    TYPE string,
        lv_acao    TYPE i,
        lv_msg     TYPE c LENGTH 120,
        lr_data    TYPE REF TO data.

  CALL METHOD go_grid->check_changed_data.

  LOOP AT gt_alv INTO gs_alv.
    CLEAR ls_exp.
    ls_exp-nivel1    = gs_alv-niv1.
    ls_exp-desc1     = gs_alv-txt1.
    ls_exp-nivel2    = gs_alv-niv2.
    ls_exp-desc2     = gs_alv-txt2.
    ls_exp-nivel3    = gs_alv-niv3.
    ls_exp-desc3     = gs_alv-txt3.
    ls_exp-nivel4    = gs_alv-niv4.
    ls_exp-desc4     = gs_alv-txt4.
    ls_exp-codigo    = gs_alv-prodh.
    ls_exp-descricao = gs_alv-vtext.
    IF gs_alv-acao = 'D'.
      ls_exp-acao = 'E'.
    ENDIF.
    APPEND ls_exp TO lt_exp.
  ENDLOOP.

  TRY.
      cl_salv_table=>factory( IMPORTING r_salv_table = DATA(lo_salv)
                               CHANGING t_table      = lt_exp ).
    CATCH cx_salv_msg.
      MESSAGE 'Erro ao montar a planilha'(e11) TYPE 'S' DISPLAY LIKE 'E'.
      RETURN.
  ENDTRY.

  DATA(lo_cols) = lo_salv->get_columns( ).

  PERFORM f_titulo USING lo_cols 'NIVEL1'    'Nivel 1'.
  PERFORM f_titulo USING lo_cols 'DESC1'     'Descricao nivel 1'.
  PERFORM f_titulo USING lo_cols 'NIVEL2'    'Nivel 2'.
  PERFORM f_titulo USING lo_cols 'DESC2'     'Descricao nivel 2'.
  PERFORM f_titulo USING lo_cols 'NIVEL3'    'Nivel 3'.
  PERFORM f_titulo USING lo_cols 'DESC3'     'Descricao nivel 3'.
  PERFORM f_titulo USING lo_cols 'NIVEL4'    'Nivel 4'.
  PERFORM f_titulo USING lo_cols 'DESC4'     'Descricao nivel 4'.
  PERFORM f_titulo USING lo_cols 'CODIGO'    'Codigo'.
  PERFORM f_titulo USING lo_cols 'DESCRICAO' 'Descricao'.
  PERFORM f_titulo USING lo_cols 'ACAO'      'Acao'.

* Esconde as colunas dos níveis que a hierarquia não tem
  IF gv_qtdniv < 4.
    PERFORM f_esconde USING lo_cols 'NIVEL4'.
    PERFORM f_esconde USING lo_cols 'DESC4'.
  ENDIF.
  IF gv_qtdniv < 3.
    PERFORM f_esconde USING lo_cols 'NIVEL3'.
    PERFORM f_esconde USING lo_cols 'DESC3'.
  ENDIF.
  IF gv_qtdniv < 2.
    PERFORM f_esconde USING lo_cols 'NIVEL2'.
    PERFORM f_esconde USING lo_cols 'DESC2'.
  ENDIF.

  DATA(lt_fcat) = cl_salv_controller_metadata=>get_lvc_fieldcatalog(
                    r_columns      = lo_cols
                    r_aggregations = lo_salv->get_aggregations( ) ).

  GET REFERENCE OF lt_exp INTO lr_data.

  TRY.
      DATA(lo_result) = cl_salv_ex_util=>factory_result_data_table(
                          r_data         = lr_data
                          t_fieldcatalog = lt_fcat ).

      cl_salv_bs_tt_util=>if_salv_bs_tt_util~transform(
        EXPORTING xml_type      = if_salv_bs_xml=>c_type_xlsx
                  xml_version   = cl_salv_bs_a_xml_base=>get_version( )
                  r_result_data = lo_result
                  xml_flavour   = if_salv_bs_c_tt=>c_tt_xml_flavour_export
                  gui_type      = if_salv_bs_xml=>c_gui_type_gui
        IMPORTING xml           = lv_xstring ).

    CATCH cx_root.
      MESSAGE 'Erro na geração do arquivo XLSX'(e12) TYPE 'S' DISPLAY LIKE 'E'.
      RETURN.
  ENDTRY.

  cl_gui_frontend_services=>file_save_dialog(
    EXPORTING  default_file_name = 'HierarquiaMateriais.xlsx'
               default_extension = 'xlsx'
               file_filter       = |Planilha (*.xlsx)\|*.xlsx\||
    CHANGING   filename          = lv_name
               path              = lv_path
               fullpath          = lv_full
               user_action       = lv_acao
    EXCEPTIONS OTHERS            = 1 ).

  IF sy-subrc <> 0 OR lv_acao <> 0 OR lv_full IS INITIAL.
    RETURN.
  ENDIF.

  CALL FUNCTION 'SCMS_XSTRING_TO_BINARY'
    EXPORTING
      buffer        = lv_xstring
    IMPORTING
      output_length = lv_size
    TABLES
      binary_tab    = lt_bin.

  cl_gui_frontend_services=>gui_download(
    EXPORTING  bin_filesize = lv_size
               filename     = lv_full
               filetype     = 'BIN'
    CHANGING   data_tab     = lt_bin
    EXCEPTIONS OTHERS       = 1 ).

  IF sy-subrc <> 0.
    MESSAGE 'Erro na gravação do arquivo'(e13) TYPE 'S' DISPLAY LIKE 'E'.
    RETURN.
  ENDIF.

  CONCATENATE 'Planilha gravada em' lv_full INTO lv_msg SEPARATED BY space.
  MESSAGE lv_msg TYPE 'S'.

ENDFORM.                    "f_exportar_xlsx

*&---------------------------------------------------------------------*
*& Form f_titulo / f_esconde
*&---------------------------------------------------------------------*
FORM f_titulo USING po_cols TYPE REF TO cl_salv_columns_table
                    pv_name TYPE lvc_fname
                    pv_txt  TYPE clike.

  TRY.
      DATA(lo_col) = po_cols->get_column( pv_name ).
      lo_col->set_short_text( CONV #( pv_txt ) ).
      lo_col->set_medium_text( CONV #( pv_txt ) ).
      lo_col->set_long_text( CONV #( pv_txt ) ).
    CATCH cx_salv_not_found.
  ENDTRY.

ENDFORM.                    "f_titulo

FORM f_esconde USING po_cols TYPE REF TO cl_salv_columns_table
                     pv_name TYPE lvc_fname.

  TRY.
      po_cols->get_column( pv_name )->set_technical( abap_true ).
    CATCH cx_salv_not_found.
  ENDTRY.

ENDFORM.                    "f_esconde

*&---------------------------------------------------------------------*
*& Form f_importar_xlsx
*&---------------------------------------------------------------------*
*& Lê a planilha de carga e traz as linhas para o grid como alterações
*& pendentes - NADA é gravado aqui. O usuário confere no ALV (com as
*& validações de sempre) e só então pressiona Gravar.
*&---------------------------------------------------------------------*
FORM f_importar_xlsx.

  DATA: lt_files   TYPE filetable,
        lv_rc      TYPE i,
        lv_file    TYPE string,
        lt_bin     TYPE STANDARD TABLE OF solix,
        lv_len     TYPE i,
        lv_xstring TYPE xstring.

  IF gv_import IS INITIAL.
    MESSAGE 'Usuário sem permissão para importar planilha'(e14)
      TYPE 'S' DISPLAY LIKE 'E'.
    RETURN.
  ENDIF.

  CALL METHOD go_grid->check_changed_data.

  cl_gui_frontend_services=>file_open_dialog(
    EXPORTING  file_filter = |Planilha (*.xlsx)\|*.xlsx\|Todos (*.*)\|*.*\||
    CHANGING   file_table  = lt_files
               rc          = lv_rc
    EXCEPTIONS OTHERS      = 1 ).

  IF sy-subrc <> 0 OR lv_rc < 1.
    RETURN.
  ENDIF.

  READ TABLE lt_files ASSIGNING FIELD-SYMBOL(<ls_file>) INDEX 1.
  IF sy-subrc <> 0.
    RETURN.
  ENDIF.
  lv_file = <ls_file>-filename.

  cl_gui_frontend_services=>gui_upload(
    EXPORTING  filename   = lv_file
               filetype   = 'BIN'
    IMPORTING  filelength = lv_len
    CHANGING   data_tab   = lt_bin
    EXCEPTIONS OTHERS     = 1 ).

  IF sy-subrc <> 0.
    MESSAGE 'Erro na leitura do arquivo'(e15) TYPE 'S' DISPLAY LIKE 'E'.
    RETURN.
  ENDIF.

  CALL FUNCTION 'SCMS_BINARY_TO_XSTRING'
    EXPORTING
      input_length = lv_len
    IMPORTING
      buffer       = lv_xstring
    TABLES
      binary_tab   = lt_bin.

  TRY.
      DATA(lo_excel) = NEW cl_fdt_xl_spreadsheet(
                             document_name = lv_file
                             xdocument     = lv_xstring ).

      lo_excel->if_fdt_doc_spreadsheet~get_worksheet_names(
        IMPORTING worksheet_names = DATA(lt_ws) ).

      IF lt_ws IS INITIAL.
        MESSAGE 'A planilha não tem nenhuma aba'(e16) TYPE 'S' DISPLAY LIKE 'E'.
        RETURN.
      ENDIF.

      DATA(lr_ws) = lo_excel->if_fdt_doc_spreadsheet~get_itab_from_worksheet(
                      lt_ws[ 1 ] ).

    CATCH cx_root.
      MESSAGE 'Não foi possível ler a planilha. Grave como .xlsx e tente de novo.'(e17)
        TYPE 'S' DISPLAY LIKE 'E'.
      RETURN.
  ENDTRY.

  ASSIGN lr_ws->* TO FIELD-SYMBOL(<lt_xls>).

  IF <lt_xls> IS NOT ASSIGNED OR <lt_xls> IS INITIAL.
    MESSAGE 'Planilha sem dados'(e18) TYPE 'S' DISPLAY LIKE 'E'.
    RETURN.
  ENDIF.

  PERFORM f_mapear_planilha USING <lt_xls>.

ENDFORM.                    "f_importar_xlsx

*&---------------------------------------------------------------------*
*& Form f_mapear_planilha
*&---------------------------------------------------------------------*
*& Localiza as colunas pelo cabeçalho e joga as linhas no grid.
*&---------------------------------------------------------------------*
FORM f_mapear_planilha USING pt_xls TYPE STANDARD TABLE.

  DATA: ls_map TYPE ty_map,
        lv_cel TYPE string,
        lv_cod TYPE t179-prodh,
        lv_txt TYPE t179t-vtext,
        lv_ac  TYPE c LENGTH 1,
        lv_i   TYPE i,
        lv_ins TYPE i,
        lv_alt TYPE i,
        lv_del TYPE i,
        lv_ign TYPE i,
        lv_s1  TYPE c LENGTH 18,
        lv_s2  TYPE c LENGTH 18,
        lv_s3  TYPE c LENGTH 18,
        lv_s4  TYPE c LENGTH 18,
        lv_n1  TYPE c LENGTH 10,
        lv_n2  TYPE c LENGTH 10,
        lv_n3  TYPE c LENGTH 10,
        lv_n4  TYPE c LENGTH 10,
        lv_msg TYPE c LENGTH 160,
        ls_no  TYPE ty_no,
        ls_txt TYPE ty_txt.

  FIELD-SYMBOLS <fs> TYPE ty_alv.

  READ TABLE pt_xls ASSIGNING FIELD-SYMBOL(<ls_cab>) INDEX 1.
  IF sy-subrc <> 0.
    RETURN.
  ENDIF.

  PERFORM f_mapa_colunas USING <ls_cab> CHANGING ls_map.

  IF ls_map-codigo IS INITIAL AND ls_map-niv1 IS INITIAL.
    MESSAGE 'Cabeçalho não reconhecido. Use a planilha do botão Exportar Excel.'(e19)
      TYPE 'S' DISPLAY LIKE 'E'.
    RETURN.
  ENDIF.

  LOOP AT pt_xls ASSIGNING FIELD-SYMBOL(<ls_lin>) FROM 2.

    CLEAR: lv_cod, lv_txt, lv_ac.

*   Código completo: da coluna própria ou concatenando os níveis
    PERFORM f_le_celula USING <ls_lin> ls_map-codigo CHANGING lv_cel.
    IF lv_cel IS NOT INITIAL.
      lv_cod = lv_cel.
    ELSE.
      PERFORM f_le_celula USING <ls_lin> ls_map-niv1 CHANGING lv_cel.
      lv_s1 = lv_cel.
      PERFORM f_le_celula USING <ls_lin> ls_map-niv2 CHANGING lv_cel.
      lv_s2 = lv_cel.
      PERFORM f_le_celula USING <ls_lin> ls_map-niv3 CHANGING lv_cel.
      lv_s3 = lv_cel.
      PERFORM f_le_celula USING <ls_lin> ls_map-niv4 CHANGING lv_cel.
      lv_s4 = lv_cel.
      CONCATENATE lv_s1 lv_s2 lv_s3 lv_s4 INTO lv_cod.
    ENDIF.

    CONDENSE lv_cod NO-GAPS.
    TRANSLATE lv_cod TO UPPER CASE.

    IF lv_cod IS INITIAL.
      CONTINUE.
    ENDIF.

*   Descrição: coluna própria ou a do nível mais baixo preenchido
    PERFORM f_le_celula USING <ls_lin> ls_map-descricao CHANGING lv_cel.
    IF lv_cel IS INITIAL.
      PERFORM f_desc_do_nivel USING <ls_lin> ls_map CHANGING lv_cel.
    ENDIF.
    lv_txt = lv_cel.

    PERFORM f_le_celula USING <ls_lin> ls_map-acao CHANGING lv_cel.
    TRANSLATE lv_cel TO UPPER CASE.
    IF lv_cel IS NOT INITIAL.
      lv_ac = lv_cel(1).
    ENDIF.

*   Já está no grid?
    READ TABLE gt_alv ASSIGNING <fs> WITH KEY prodh = lv_cod.

    IF sy-subrc <> 0.

      READ TABLE gt_no INTO ls_no WITH TABLE KEY prodh = lv_cod.
      IF sy-subrc = 0.
*       Existe na base mas está fora do filtro atual: traz para o grid
        CLEAR gs_alv.
        gs_alv-prodh = lv_cod.
        gs_alv-stufe = ls_no-stufe.
        READ TABLE gt_txt INTO ls_txt WITH TABLE KEY prodh = lv_cod.
        IF sy-subrc = 0.
          gs_alv-vtext = ls_txt-vtext.
        ENDIF.
        gs_alv-vtext_old = gs_alv-vtext.
      ELSE.
*       Nó novo
        CLEAR gs_alv.
        gs_alv-prodh = lv_cod.
        gs_alv-novo  = 'X'.
        gs_alv-acao  = 'I'.
      ENDIF.

      APPEND gs_alv TO gt_alv.
      lv_i = lines( gt_alv ).
      READ TABLE gt_alv ASSIGNING <fs> INDEX lv_i.

    ENDIF.

*   Aplica o que veio da planilha
    IF lv_ac = 'E'.
      IF <fs>-novo = 'X'.
        lv_ign = lv_ign + 1.
        CONTINUE.
      ENDIF.
      <fs>-acao = 'D'.
      lv_del = lv_del + 1.
      CONTINUE.
    ENDIF.

    IF lv_txt IS NOT INITIAL.
      <fs>-vtext = lv_txt.
    ENDIF.

    IF <fs>-novo = 'X'.
      lv_ins = lv_ins + 1.
    ELSEIF <fs>-vtext <> <fs>-vtext_old.
      lv_alt = lv_alt + 1.
    ELSE.
      lv_ign = lv_ign + 1.
    ENDIF.

  ENDLOOP.

  PERFORM f_atualizar_derivados.

  lv_n1 = lv_ins. CONDENSE lv_n1.
  lv_n2 = lv_alt. CONDENSE lv_n2.
  lv_n3 = lv_del. CONDENSE lv_n3.
  lv_n4 = lv_ign. CONDENSE lv_n4.
  CONCATENATE 'Planilha lida:' lv_n1 'a incluir,' lv_n2 'a alterar,'
              lv_n3 'a eliminar,' lv_n4 'sem mudança. Confira e pressione Gravar.'
         INTO lv_msg SEPARATED BY space.
  MESSAGE lv_msg TYPE 'S'.

ENDFORM.                    "f_mapear_planilha

*&---------------------------------------------------------------------*
*& Form f_mapa_colunas
*&---------------------------------------------------------------------*
*& Descobre em que coluna está cada informação, pelo cabeçalho.
*&---------------------------------------------------------------------*
FORM f_mapa_colunas USING    ps_cab TYPE any
                    CHANGING cs_map TYPE ty_map.

  DATA: lv_cel TYPE string,
        lv_cab TYPE c LENGTH 60,
        lv_i   TYPE i,
        lv_max TYPE i.

  CLEAR cs_map.

  lv_max = 50.                             " varre até 50 colunas

  DO lv_max TIMES.

    lv_i = sy-index.
    PERFORM f_le_celula USING ps_cab lv_i CHANGING lv_cel.
    CHECK lv_cel IS NOT INITIAL.

    lv_cab = lv_cel.
    TRANSLATE lv_cab TO UPPER CASE.

    IF lv_cab CS 'ACAO' OR lv_cab CS 'AÇÃO'.
      cs_map-acao = lv_i.
    ELSEIF lv_cab CS 'CODIGO' OR lv_cab CS 'CÓDIGO' OR lv_cab CS 'HIERARQUIA'.
      cs_map-codigo = lv_i.
    ELSEIF lv_cab CS 'DESCR'.
      IF     lv_cab CS '1'. cs_map-desc1 = lv_i.
      ELSEIF lv_cab CS '2'. cs_map-desc2 = lv_i.
      ELSEIF lv_cab CS '3'. cs_map-desc3 = lv_i.
      ELSEIF lv_cab CS '4'. cs_map-desc4 = lv_i.
      ELSE.                 cs_map-descricao = lv_i.
      ENDIF.
    ELSEIF lv_cab CS 'NIVEL' OR lv_cab CS 'NÍVEL'.
      IF     lv_cab CS '1'. cs_map-niv1 = lv_i.
      ELSEIF lv_cab CS '2'. cs_map-niv2 = lv_i.
      ELSEIF lv_cab CS '3'. cs_map-niv3 = lv_i.
      ELSEIF lv_cab CS '4'. cs_map-niv4 = lv_i.
      ENDIF.
    ENDIF.

  ENDDO.

ENDFORM.                    "f_mapa_colunas

*&---------------------------------------------------------------------*
*& Form f_desc_do_nivel
*&---------------------------------------------------------------------*
*& Sem coluna "Descrição", usa a descrição do nível mais baixo que
*& estiver preenchido na linha.
*&---------------------------------------------------------------------*
FORM f_desc_do_nivel USING    ps_lin TYPE any
                              ps_map TYPE ty_map
                     CHANGING cv_txt TYPE string.

  DATA: lv_cel TYPE string,
        lv_seg TYPE string.

  CLEAR cv_txt.

  PERFORM f_le_celula USING ps_lin ps_map-niv4 CHANGING lv_seg.
  IF lv_seg IS NOT INITIAL.
    PERFORM f_le_celula USING ps_lin ps_map-desc4 CHANGING lv_cel.
    IF lv_cel IS NOT INITIAL.
      cv_txt = lv_cel.
      RETURN.
    ENDIF.
  ENDIF.

  PERFORM f_le_celula USING ps_lin ps_map-niv3 CHANGING lv_seg.
  IF lv_seg IS NOT INITIAL.
    PERFORM f_le_celula USING ps_lin ps_map-desc3 CHANGING lv_cel.
    IF lv_cel IS NOT INITIAL.
      cv_txt = lv_cel.
      RETURN.
    ENDIF.
  ENDIF.

  PERFORM f_le_celula USING ps_lin ps_map-niv2 CHANGING lv_seg.
  IF lv_seg IS NOT INITIAL.
    PERFORM f_le_celula USING ps_lin ps_map-desc2 CHANGING lv_cel.
    IF lv_cel IS NOT INITIAL.
      cv_txt = lv_cel.
      RETURN.
    ENDIF.
  ENDIF.

  PERFORM f_le_celula USING ps_lin ps_map-desc1 CHANGING lv_cel.
  cv_txt = lv_cel.

ENDFORM.                    "f_desc_do_nivel

*&---------------------------------------------------------------------*
*& Form f_le_celula
*&---------------------------------------------------------------------*
FORM f_le_celula USING    ps_lin TYPE any
                          pv_idx TYPE i
                 CHANGING cv_val TYPE string.

  FIELD-SYMBOLS <lv_cel> TYPE any.

  CLEAR cv_val.

  CHECK pv_idx > 0.

  ASSIGN COMPONENT pv_idx OF STRUCTURE ps_lin TO <lv_cel>.
  CHECK sy-subrc = 0.

  cv_val = <lv_cel>.
  CONDENSE cv_val.

ENDFORM.                    "f_le_celula

*&---------------------------------------------------------------------*
*& Form f_validar
*&---------------------------------------------------------------------*
*& Valida tudo antes de gravar. Preenche a coluna Observação.
*&---------------------------------------------------------------------*
FORM f_validar CHANGING cv_erro TYPE flag.

  DATA: lt_chk  TYPE STANDARD TABLE OF ty_alv,
        ls_chk  TYPE ty_alv,
        lv_ok    TYPE flag,
        lv_stufe TYPE t179-stufe,
        lv_pai  TYPE t179-prodh,
        lv_cnt  TYPE i,
        lv_pat  TYPE string,
        lv_len  TYPE i,
        lv_dumb TYPE t179-prodh,
        lv_matnr TYPE mara-matnr,
        ls_no   TYPE ty_no.

  FIELD-SYMBOLS <fs> TYPE ty_alv.

  CLEAR cv_erro.

* ---------------------------------------------------------------- *
* 1) Consistência de cada linha em manutenção
* ---------------------------------------------------------------- *
  LOOP AT gt_alv ASSIGNING <fs>.

    CLEAR <fs>-msg.
    CHECK <fs>-acao IS NOT INITIAL.

    TRANSLATE <fs>-prodh TO UPPER CASE.

    IF <fs>-acao = 'D'.
      CONTINUE.                        " tratado no bloco 3
    ENDIF.

*   Código obrigatório
    IF <fs>-prodh IS INITIAL.
      <fs>-msg    = 'Código da hierarquia obrigatório'.
      <fs>-status = icon_led_red.
      cv_erro = 'X'.
      CONTINUE.
    ENDIF.

*   Código dentro do tamanho da hierarquia configurada
    PERFORM f_nivel_do_codigo USING <fs>-prodh
                           CHANGING lv_stufe lv_ok.
    IF lv_ok IS INITIAL.
      PERFORM f_msg_niveis CHANGING <fs>-msg.
      <fs>-status = icon_led_red.
      cv_erro = 'X'.
      CONTINUE.
    ENDIF.

    IF <fs>-novo = 'X' OR <fs>-stufe IS INITIAL.
      <fs>-stufe = lv_stufe.
    ENDIF.

*   Descrição obrigatória
    IF <fs>-vtext IS INITIAL.
      <fs>-msg    = 'Descrição obrigatória'.
      <fs>-status = icon_led_red.
      cv_erro = 'X'.
      CONTINUE.
    ENDIF.

*   Nó pai tem de existir (na base ou entre as linhas novas da tela)
    IF <fs>-stufe > 1.
      PERFORM f_pai_do_codigo USING <fs>-prodh <fs>-stufe
                           CHANGING lv_pai.
      READ TABLE gt_no INTO ls_no WITH TABLE KEY prodh = lv_pai.
      IF sy-subrc <> 0.
        READ TABLE gt_alv INTO ls_chk
          WITH KEY prodh = lv_pai novo = 'X'.
        IF sy-subrc <> 0.
          CONCATENATE 'Nó pai' lv_pai 'não existe'
            INTO <fs>-msg SEPARATED BY space.
          <fs>-status = icon_led_red.
          cv_erro = 'X'.
          CONTINUE.
        ENDIF.
      ENDIF.
    ENDIF.

*   Nó novo já existente na base
    IF <fs>-novo = 'X'.
      READ TABLE gt_no INTO ls_no WITH TABLE KEY prodh = <fs>-prodh.
      IF sy-subrc = 0.
        <fs>-msg    = 'Este nó já existe na hierarquia'.
        <fs>-status = icon_led_red.
        cv_erro = 'X'.
        CONTINUE.
      ENDIF.
    ENDIF.

  ENDLOOP.

* ---------------------------------------------------------------- *
* 2) Duplicidade entre as linhas da tela
* ---------------------------------------------------------------- *
  lt_chk = gt_alv.
  DELETE lt_chk WHERE acao = 'D' OR prodh IS INITIAL.
  SORT lt_chk BY prodh.
  lv_cnt = lines( lt_chk ).
  DELETE ADJACENT DUPLICATES FROM lt_chk COMPARING prodh.

  IF lines( lt_chk ) <> lv_cnt.
    MESSAGE 'Existe código de hierarquia duplicado na tela'(e06)
      TYPE 'S' DISPLAY LIKE 'E'.
    cv_erro = 'X'.
  ENDIF.

* ---------------------------------------------------------------- *
* 3) Eliminações: sem filhos e sem material vinculado
* ---------------------------------------------------------------- *
  LOOP AT gt_alv ASSIGNING <fs> WHERE acao = 'D'.

    lv_len = strlen( <fs>-prodh ).
    CHECK lv_len > 0.
    CONCATENATE <fs>-prodh(lv_len) '%' INTO lv_pat.

    CLEAR lv_dumb.
    SELECT SINGLE prodh FROM t179 INTO lv_dumb
      WHERE prodh LIKE lv_pat
        AND prodh <> <fs>-prodh.
    IF sy-subrc = 0.
      <fs>-msg    = 'Nó possui subníveis - elimine os filhos primeiro'.
      <fs>-status = icon_led_red.
      cv_erro = 'X'.
      CONTINUE.
    ENDIF.

    CLEAR lv_matnr.
    SELECT SINGLE matnr FROM mara INTO lv_matnr
      WHERE prdha = <fs>-prodh.
    IF sy-subrc = 0.
      CONCATENATE 'Nó em uso em material(is), ex.:' lv_matnr
        INTO <fs>-msg SEPARATED BY space.
      <fs>-status = icon_led_red.
      cv_erro = 'X'.
      CONTINUE.
    ENDIF.

  ENDLOOP.

  IF cv_erro = 'X'.
    PERFORM f_refresh.
    MESSAGE 'Existem inconsistências - veja a coluna Observação'(e07)
      TYPE 'S' DISPLAY LIKE 'E'.
  ENDIF.

ENDFORM.                    "f_validar

*&---------------------------------------------------------------------*
*& Form f_msg_niveis
*&---------------------------------------------------------------------*
*& "Código maior que a hierarquia configurada (5+5+5 = 15 posições)"
*&---------------------------------------------------------------------*
FORM f_msg_niveis CHANGING cv_msg TYPE c.

  DATA: lv_tam TYPE c LENGTH 3,
        lv_lst TYPE string,
        lv_tot TYPE c LENGTH 3.

  LOOP AT gt_niv INTO gs_niv.
    lv_tam = gs_niv-tamanho.
    CONDENSE lv_tam.
    IF lv_lst IS INITIAL.
      lv_lst = lv_tam.
    ELSE.
      CONCATENATE lv_lst lv_tam INTO lv_lst SEPARATED BY '+'.
    ENDIF.
  ENDLOOP.

  lv_tot = gv_tamtot. CONDENSE lv_tot.

  CONCATENATE 'Código maior que a hierarquia configurada ('
              lv_lst '=' lv_tot 'posições)'
         INTO cv_msg SEPARATED BY space.

ENDFORM.                    "f_msg_niveis

*&---------------------------------------------------------------------*
*& Form f_salvar
*&---------------------------------------------------------------------*
FORM f_salvar.

  DATA: lv_erro  TYPE flag,
        lv_ins   TYPE i,
        lv_upd   TYPE i,
        lv_del   TYPE i,
        ls_t179  TYPE t179,
        ls_t179t TYPE t179t,
        lv_txt1  TYPE c LENGTH 10,
        lv_txt2  TYPE c LENGTH 10,
        lv_txt3  TYPE c LENGTH 10,
        lv_msg   TYPE c LENGTH 120.

  FIELD-SYMBOLS <fs> TYPE ty_alv.

  IF gv_edit IS INITIAL.
    MESSAGE 'Usuário sem permissão para gravar'(e08)
      TYPE 'S' DISPLAY LIKE 'E'.
    RETURN.
  ENDIF.

* Traz as edições pendentes do grid p/ a tabela interna
  CALL METHOD go_grid->check_changed_data.
  PERFORM f_atualizar_derivados.

  READ TABLE gt_alv TRANSPORTING NO FIELDS WITH KEY acao = 'I'.
  IF sy-subrc <> 0.
    READ TABLE gt_alv TRANSPORTING NO FIELDS WITH KEY acao = 'U'.
    IF sy-subrc <> 0.
      READ TABLE gt_alv TRANSPORTING NO FIELDS WITH KEY acao = 'D'.
      IF sy-subrc <> 0.
        MESSAGE 'Não há alterações a gravar'(i02) TYPE 'S'.
        RETURN.
      ENDIF.
    ENDIF.
  ENDIF.

  PERFORM f_validar CHANGING lv_erro.
  IF lv_erro = 'X'.
    RETURN.
  ENDIF.

* Bloqueio genérico das tabelas standard
  CALL FUNCTION 'ENQUEUE_E_TABLEE'
    EXPORTING
      mode_rstable   = 'E'
      tabname        = 'T179'
    EXCEPTIONS
      foreign_lock   = 1
      system_failure = 2
      OTHERS         = 3.
  IF sy-subrc <> 0.
    MESSAGE 'Hierarquia bloqueada por outro usuário. Tente novamente.'(e09)
      TYPE 'S' DISPLAY LIKE 'E'.
    RETURN.
  ENDIF.

* -------------------------------------------------------------- *
* Grava - as linhas novas primeiro (pais antes dos filhos)
* -------------------------------------------------------------- *
  SORT gt_alv BY acao prodh.

  LOOP AT gt_alv ASSIGNING <fs> WHERE acao = 'I'.

    CLEAR ls_t179.
    ls_t179-mandt = sy-mandt.
    ls_t179-prodh = <fs>-prodh.
    ls_t179-stufe = <fs>-stufe.
    INSERT t179 FROM ls_t179.
    IF sy-subrc <> 0.
      ROLLBACK WORK.
      PERFORM f_dequeue.
      CONCATENATE 'Erro ao inserir o nó' <fs>-prodh
        INTO lv_msg SEPARATED BY space.
      MESSAGE lv_msg TYPE 'S' DISPLAY LIKE 'E'.
      RETURN.
    ENDIF.

    CLEAR ls_t179t.
    ls_t179t-mandt = sy-mandt.
    ls_t179t-spras = p_spras.
    ls_t179t-prodh = <fs>-prodh.
    ls_t179t-vtext = <fs>-vtext.
    MODIFY t179t FROM ls_t179t.

    lv_ins = lv_ins + 1.

  ENDLOOP.

  LOOP AT gt_alv ASSIGNING <fs> WHERE acao = 'U'.

    CLEAR ls_t179t.
    ls_t179t-mandt = sy-mandt.
    ls_t179t-spras = p_spras.
    ls_t179t-prodh = <fs>-prodh.
    ls_t179t-vtext = <fs>-vtext.
    MODIFY t179t FROM ls_t179t.
    IF sy-subrc <> 0.
      ROLLBACK WORK.
      PERFORM f_dequeue.
      CONCATENATE 'Erro ao alterar a descrição do nó' <fs>-prodh
        INTO lv_msg SEPARATED BY space.
      MESSAGE lv_msg TYPE 'S' DISPLAY LIKE 'E'.
      RETURN.
    ENDIF.

    lv_upd = lv_upd + 1.

  ENDLOOP.

* Eliminação: do nível mais baixo para o mais alto
  SORT gt_alv BY stufe DESCENDING prodh DESCENDING.

  LOOP AT gt_alv ASSIGNING <fs> WHERE acao = 'D'.

    DELETE FROM t179  WHERE prodh = <fs>-prodh.
    DELETE FROM t179t WHERE prodh = <fs>-prodh.   " todos os idiomas

    lv_del = lv_del + 1.

  ENDLOOP.

  COMMIT WORK AND WAIT.
  PERFORM f_dequeue.

  lv_txt1 = lv_ins. CONDENSE lv_txt1.
  lv_txt2 = lv_upd. CONDENSE lv_txt2.
  lv_txt3 = lv_del. CONDENSE lv_txt3.
  CONCATENATE 'Gravado:' lv_txt1 'incluído(s),'
              lv_txt2 'alterado(s),'
              lv_txt3 'eliminado(s)'
         INTO lv_msg SEPARATED BY space.
  MESSAGE lv_msg TYPE 'S'.

* Relê para refletir a base
  PERFORM f_carregar.
  PERFORM f_refresh.

ENDFORM.                    "f_salvar

*&---------------------------------------------------------------------*
*& Form f_dequeue
*&---------------------------------------------------------------------*
FORM f_dequeue.

  CALL FUNCTION 'DEQUEUE_E_TABLEE'
    EXPORTING
      mode_rstable = 'E'
      tabname      = 'T179'.

ENDFORM.                    "f_dequeue

*&---------------------------------------------------------------------*
*& Form f_sair
*&---------------------------------------------------------------------*
FORM f_sair.

  DATA: lv_ans TYPE c LENGTH 1,
        lv_pen TYPE flag.

  IF go_grid IS NOT INITIAL.
    CALL METHOD go_grid->check_changed_data.
  ENDIF.

  READ TABLE gt_alv TRANSPORTING NO FIELDS
    WITH KEY acao = 'I'.
  IF sy-subrc = 0.
    lv_pen = 'X'.
  ELSE.
    READ TABLE gt_alv TRANSPORTING NO FIELDS WITH KEY acao = 'U'.
    IF sy-subrc = 0.
      lv_pen = 'X'.
    ELSE.
      READ TABLE gt_alv TRANSPORTING NO FIELDS WITH KEY acao = 'D'.
      IF sy-subrc = 0.
        lv_pen = 'X'.
      ENDIF.
    ENDIF.
  ENDIF.

  IF lv_pen = 'X'.
    CALL FUNCTION 'POPUP_TO_CONFIRM'
      EXPORTING
        titlebar              = 'Sair'
        text_question         = 'Existem alterações não gravadas. Sair mesmo assim?'
        default_button        = '2'
        display_cancel_button = ' '
      IMPORTING
        answer                = lv_ans
      EXCEPTIONS
        OTHERS                = 1.
    IF lv_ans <> '1'.
      RETURN.
    ENDIF.
  ENDIF.

  IF go_grid IS NOT INITIAL.
    CALL METHOD go_grid->free.
    CLEAR go_grid.
  ENDIF.
  IF go_dock IS NOT INITIAL.
    CALL METHOD go_dock->free.
    CLEAR go_dock.
  ENDIF.

  LEAVE TO SCREEN 0.

ENDFORM.                    "f_sair

*----------------------------------------------------------------------*
* Implementação da classe local
*----------------------------------------------------------------------*
CLASS lcl_evt IMPLEMENTATION.

  METHOD on_toolbar.
    PERFORM f_toolbar USING e_object.
  ENDMETHOD.                    "on_toolbar

  METHOD on_user_command.
    PERFORM f_grid_command USING e_ucomm.
  ENDMETHOD.                    "on_user_command

  METHOD on_data_changed_finished.
    CHECK e_modified = 'X'.
    PERFORM f_atualizar_derivados.
  ENDMETHOD.                    "on_data_changed_finished

ENDCLASS.                    "lcl_evt IMPLEMENTATION
