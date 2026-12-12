*======================================================================*
* ZVA05_EXCEL_UPLOAD_M2：一個主程式＋三個副程式（INCLUDE）
*   本檔把 4 個 SAP 物件合在一起保存。
*   貼進 SAP 時，每一段分別貼到對應名稱的物件，
*   主程式 Type 選 Executable program，
*   三個副程式 Type 選 INCLUDE program，最後四個一起啟用。
*======================================================================*

*======================================================================*
* 1/4 主程式 ZVA05_EXCEL_UPLOAD_M2（Executable program）
*======================================================================*
*&---------------------------------------------------------------------*
*& Report ZVA05_EXCEL_UPLOAD_M2
*&---------------------------------------------------------------------*
*& ZVA05_512 的 ALV，按「匯入」選 Excel 檔匯入（模組化版本）
*&   ZVA05_EXCEL_UPLOAD_M_TOP  全域宣告
*&   ZVA05_EXCEL_UPLOAD_M_C01  類別定義
*&   ZVA05_EXCEL_UPLOAD_M_I01  類別實作
*&---------------------------------------------------------------------*
REPORT zva05_excel_upload_m2.

INCLUDE zva05_excel_upload_m_top.   " 全域宣告
INCLUDE zva05_excel_upload_m_c01.   " 類別定義
INCLUDE zva05_excel_upload_m_i01.   " 類別實作

START-OF-SELECTION.
  go_app = NEW #( ).
  go_app->run( ).
  WRITE space.   " 顯示清單畫面，ALV 會蓋在上面


*======================================================================*
* 2/4 副程式 ZVA05_EXCEL_UPLOAD_M_TOP（INCLUDE program：全域宣告）
*======================================================================*
*&---------------------------------------------------------------------*
*& Include ZVA05_EXCEL_UPLOAD_M_TOP：全域宣告
*&---------------------------------------------------------------------*

" 選檔時預設開啟的資料夾（請改成實際路徑）
CONSTANTS gc_folder TYPE string VALUE 'C:\1212EXCEL'.

TYPES tt_data TYPE STANDARD TABLE OF zva05_512 WITH EMPTY KEY.

TYPES: BEGIN OF ty_err,
         row  TYPE i,
         text TYPE c LENGTH 120,
       END OF ty_err.
TYPES tt_err TYPE STANDARD TABLE OF ty_err WITH EMPTY KEY.

CLASS lcl_app DEFINITION DEFERRED.
DATA go_app TYPE REF TO lcl_app.


*======================================================================*
* 3/4 副程式 ZVA05_EXCEL_UPLOAD_M_C01（INCLUDE program：類別定義）
*======================================================================*
*&---------------------------------------------------------------------*
*& Include ZVA05_EXCEL_UPLOAD_M_C01：類別定義
*&---------------------------------------------------------------------*

* 讀 Excel：A 欄 VBELN、B 欄 MATNR、C 欄 KWMENG、D 欄 VRKME
* 第 1 列是標題，第 2 列開始是資料
CLASS lcl_excel_reader DEFINITION FINAL.
  PUBLIC SECTION.
    METHODS read
      IMPORTING iv_file   TYPE string
      EXPORTING et_upload TYPE tt_data
                et_err    TYPE tt_err.

  PRIVATE SECTION.
    METHODS upload_file
      IMPORTING iv_file        TYPE string
      RETURNING VALUE(rv_xstr) TYPE xstring.
    METHODS parse_sheet
      IMPORTING iv_file         TYPE string
                iv_xstr         TYPE xstring
      RETURNING VALUE(rr_sheet) TYPE REF TO data.
    METHODS convert_row
      IMPORTING is_row   TYPE any
      EXPORTING es_data  TYPE zva05_512
                ev_error TYPE string
                ev_empty TYPE abap_bool.
    METHODS get_cell
      IMPORTING is_row          TYPE any
                iv_col          TYPE i
      RETURNING VALUE(rv_value) TYPE string.
ENDCLASS.

* ALV 畫面與匯入流程
CLASS lcl_app DEFINITION FINAL.
  PUBLIC SECTION.
    METHODS run.

  PRIVATE SECTION.
    DATA: mt_data TYPE tt_data,
          mo_alv  TYPE REF TO cl_salv_table.

    METHODS load_data.
    METHODS save_data
      IMPORTING it_upload TYPE tt_data.
    METHODS display.
    METHODS set_toolbar.
    METHODS set_columns.
    METHODS on_function
      FOR EVENT added_function OF cl_salv_events_table
      IMPORTING e_salv_function.
    METHODS import_excel.
    METHODS select_file
      RETURNING VALUE(rv_file) TYPE string.
    METHODS confirm_import
      IMPORTING iv_count     TYPE i
      RETURNING VALUE(rv_ok) TYPE abap_bool.
    METHODS show_errors
      IMPORTING it_err TYPE tt_err.
ENDCLASS.


*======================================================================*
* 4/4 副程式 ZVA05_EXCEL_UPLOAD_M_I01（INCLUDE program：類別實作）
*======================================================================*
*&---------------------------------------------------------------------*
*& Include ZVA05_EXCEL_UPLOAD_M_I01：類別實作
*&---------------------------------------------------------------------*

CLASS lcl_excel_reader IMPLEMENTATION.

  METHOD read.
    FIELD-SYMBOLS <lt_sheet> TYPE STANDARD TABLE.
    DATA: ls_data  TYPE zva05_512,
          lv_error TYPE string,
          lv_empty TYPE abap_bool,
          lv_row   TYPE i,
          ls_err   TYPE ty_err.

    CLEAR: et_upload, et_err.

    DATA(lv_xstr) = upload_file( iv_file ).
    IF lv_xstr IS INITIAL.
      ls_err-text = '無法讀取檔案，請先在 Excel 關閉檔案'.
      APPEND ls_err TO et_err.
      RETURN.
    ENDIF.

    DATA(lr_sheet) = parse_sheet( iv_file = iv_file
                                  iv_xstr = lv_xstr ).
    IF lr_sheet IS NOT BOUND.
      ls_err-text = '不是有效的 .xlsx 檔'.
      APPEND ls_err TO et_err.
      RETURN.
    ENDIF.
    ASSIGN lr_sheet->* TO <lt_sheet>.

    LOOP AT <lt_sheet> ASSIGNING FIELD-SYMBOL(<ls_row>).
      lv_row = sy-tabix.
      IF lv_row = 1.
        CONTINUE.             " 第 1 列是標題
      ENDIF.

      convert_row( EXPORTING is_row   = <ls_row>
                   IMPORTING es_data  = ls_data
                             ev_error = lv_error
                             ev_empty = lv_empty ).
      IF lv_empty = abap_true.
        CONTINUE.
      ENDIF.
      IF lv_error IS NOT INITIAL.
        ls_err-row  = lv_row.
        ls_err-text = lv_error.
        APPEND ls_err TO et_err.
        CONTINUE.
      ENDIF.

      " 同一個 key 出現兩次，以後面那列為準
      READ TABLE et_upload ASSIGNING FIELD-SYMBOL(<ls_dup>)
           WITH KEY vbeln = ls_data-vbeln
                    matnr = ls_data-matnr.
      IF sy-subrc = 0.
        <ls_dup> = ls_data.
      ELSE.
        APPEND ls_data TO et_upload.
      ENDIF.
    ENDLOOP.
  ENDMETHOD.

  METHOD upload_file.
    DATA: lt_bin TYPE solix_tab,
          lv_len TYPE i.

    cl_gui_frontend_services=>gui_upload(
      EXPORTING
        filename   = iv_file
        filetype   = 'BIN'
      IMPORTING
        filelength = lv_len
      CHANGING
        data_tab   = lt_bin
      EXCEPTIONS
        OTHERS     = 1 ).
    IF sy-subrc = 0.
      rv_xstr = cl_bcs_convert=>solix_to_xstring(
                  it_solix = lt_bin
                  iv_size  = lv_len ).
    ENDIF.
  ENDMETHOD.

  METHOD parse_sheet.
    DATA lo_doc TYPE REF TO if_fdt_doc_spreadsheet.

    TRY.
        lo_doc = NEW cl_fdt_xl_spreadsheet(
                   document_name = iv_file
                   xdocument     = iv_xstr ).
        lo_doc->get_worksheet_names(
          IMPORTING worksheet_names = DATA(lt_sheets) ).
        READ TABLE lt_sheets INTO DATA(lv_sheet) INDEX 1.
        IF sy-subrc = 0.
          rr_sheet = lo_doc->get_itab_from_worksheet( lv_sheet ).
        ENDIF.
      CATCH cx_fdt_excel_core.
        CLEAR rr_sheet.
    ENDTRY.
  ENDMETHOD.

  METHOD convert_row.
    DATA: lv_matnr_c TYPE matnr,
          lv_unit_c  TYPE meins.

    CLEAR: es_data, ev_error, ev_empty.

    DATA(lv_vbeln) = get_cell( is_row = is_row iv_col = 1 ).
    DATA(lv_matnr) = get_cell( is_row = is_row iv_col = 2 ).
    DATA(lv_qty)   = get_cell( is_row = is_row iv_col = 3 ).
    DATA(lv_unit)  = get_cell( is_row = is_row iv_col = 4 ).

    " 整列空白就略過
    IF lv_vbeln IS INITIAL AND lv_matnr IS INITIAL
       AND lv_qty IS INITIAL AND lv_unit IS INITIAL.
      ev_empty = abap_true.
      RETURN.
    ENDIF.

    IF lv_vbeln IS INITIAL OR lv_matnr IS INITIAL.
      ev_error = 'VBELN 和 MATNR 不可空白'.
      RETURN.
    ENDIF.

    " 銷售文件補前導零：100 → 0000000100
    IF strlen( lv_vbeln ) > 10.
      ev_error = |銷售文件 { lv_vbeln } 超過 10 碼|.
      RETURN.
    ENDIF.
    es_data-vbeln = lv_vbeln.
    es_data-vbeln = |{ es_data-vbeln ALPHA = IN }|.

    " 物料轉大寫、轉成內部格式
    lv_matnr_c = to_upper( lv_matnr ).
    CALL FUNCTION 'CONVERSION_EXIT_MATN1_INPUT'
      EXPORTING
        input  = lv_matnr_c
      IMPORTING
        output = es_data-matnr
      EXCEPTIONS
        OTHERS = 1.
    IF sy-subrc <> 0.
      ev_error = |物料 { lv_matnr } 格式不正確|.
      RETURN.
    ENDIF.

    " 數量
    IF lv_qty IS NOT INITIAL.
      TRY.
          es_data-kwmeng = lv_qty.
        CATCH cx_sy_conversion_error.
          ev_error = |數量 { lv_qty } 不是數字|.
          RETURN.
      ENDTRY.
    ENDIF.

    " 單位有填才轉換，空白就保持空白
    IF lv_unit IS NOT INITIAL.
      lv_unit_c = to_upper( lv_unit ).
      CALL FUNCTION 'CONVERSION_EXIT_CUNIT_INPUT'
        EXPORTING
          input    = lv_unit_c
          language = sy-langu
        IMPORTING
          output   = es_data-vrkme
        EXCEPTIONS
          OTHERS   = 1.
      IF sy-subrc <> 0.
        ev_error = |單位 { lv_unit } 不存在|.
        RETURN.
      ENDIF.
    ENDIF.
  ENDMETHOD.

  METHOD get_cell.
    FIELD-SYMBOLS <lv_cell> TYPE any.

    ASSIGN COMPONENT iv_col OF STRUCTURE is_row TO <lv_cell>.
    IF sy-subrc = 0.
      rv_value = condense( CONV string( <lv_cell> ) ).
    ENDIF.
  ENDMETHOD.

ENDCLASS.


CLASS lcl_app IMPLEMENTATION.

  METHOD run.
    load_data( ).
    display( ).
  ENDMETHOD.

  METHOD load_data.
    SELECT * FROM zva05_512
      INTO TABLE @mt_data
      ORDER BY PRIMARY KEY.
  ENDMETHOD.

  METHOD save_data.
    " key 已存在就更新，不存在就新增
    MODIFY zva05_512 FROM TABLE @it_upload.
    IF sy-subrc = 0.
      COMMIT WORK.
      MESSAGE |已匯入 { lines( it_upload ) } 筆| TYPE 'S'.
    ELSE.
      ROLLBACK WORK.
      MESSAGE '寫入失敗，已還原' TYPE 'S' DISPLAY LIKE 'E'.
    ENDIF.
  ENDMETHOD.

  METHOD display.
    TRY.
        cl_salv_table=>factory(
          EXPORTING
            r_container  = cl_gui_container=>default_screen
          IMPORTING
            r_salv_table = mo_alv
          CHANGING
            t_table      = mt_data ).
      CATCH cx_salv_msg INTO DATA(lx_msg).
        MESSAGE lx_msg TYPE 'E'.
    ENDTRY.

    set_toolbar( ).
    set_columns( ).

    DATA(lo_display) = mo_alv->get_display_settings( ).
    lo_display->set_list_header( 'ZVA05_512 資料' ).
    lo_display->set_striped_pattern( abap_true ).

    DATA(lo_events) = mo_alv->get_event( ).
    SET HANDLER on_function FOR lo_events.

    mo_alv->display( ).
  ENDMETHOD.

  METHOD set_toolbar.
    DATA(lv_pos) =
      if_salv_c_function_position=>right_of_salv_functions.

    DATA(lo_functions) = mo_alv->get_functions( ).
    lo_functions->set_all( abap_true ).
    TRY.
        lo_functions->add_function(
          name     = 'IMPORT'
          icon     = ''
          text     = '匯入'
          tooltip  = '選擇 Excel 檔匯入資料'
          position = lv_pos ).
      CATCH cx_salv_error.
    ENDTRY.
  ENDMETHOD.

  METHOD set_columns.
    TYPES: BEGIN OF ty_text,
             column TYPE lvc_fname,
             text   TYPE scrtext_l,
           END OF ty_text.
    DATA: lt_text   TYPE STANDARD TABLE OF ty_text WITH EMPTY KEY,
          lo_column TYPE REF TO cl_salv_column.

    DATA(lo_cols) = mo_alv->get_columns( ).
    lo_cols->set_optimize( abap_true ).

    lt_text = VALUE #( ( column = 'VBELN'  text = '銷售文件' )
                       ( column = 'MATNR'  text = '物料' )
                       ( column = 'KWMENG' text = '訂單數量' )
                       ( column = 'VRKME'  text = '銷售單位' ) ).
    TRY.
        LOOP AT lt_text ASSIGNING FIELD-SYMBOL(<ls_text>).
          lo_column = lo_cols->get_column( <ls_text>-column ).
          lo_column->set_long_text( <ls_text>-text ).
          lo_column->set_medium_text( CONV #( <ls_text>-text ) ).
          lo_column->set_short_text( CONV #( <ls_text>-text ) ).
        ENDLOOP.
      CATCH cx_salv_error.
    ENDTRY.
  ENDMETHOD.

  METHOD on_function.
    IF e_salv_function = 'IMPORT'.
      import_excel( ).
    ENDIF.
  ENDMETHOD.

  METHOD import_excel.
    DATA: lt_upload TYPE tt_data,
          lt_err    TYPE tt_err.

    DATA(lv_file) = select_file( ).
    IF lv_file IS INITIAL.
      RETURN.
    ENDIF.

    DATA(lo_reader) = NEW lcl_excel_reader( ).
    lo_reader->read( EXPORTING iv_file   = lv_file
                     IMPORTING et_upload = lt_upload
                               et_err    = lt_err ).

    " 有問題的列先列出來（不會匯入）
    show_errors( lt_err ).

    IF lt_upload IS INITIAL.
      MESSAGE 'Excel 沒有可匯入的資料' TYPE 'S' DISPLAY LIKE 'W'.
      RETURN.
    ENDIF.

    IF confirm_import( lines( lt_upload ) ) = abap_false.
      MESSAGE '已取消匯入' TYPE 'S'.
      RETURN.
    ENDIF.

    save_data( lt_upload ).
    load_data( ).
    mo_alv->refresh( refresh_mode = if_salv_c_refresh=>full ).
  ENDMETHOD.

  METHOD select_file.
    DATA: lt_files  TYPE filetable,
          lv_rc     TYPE i,
          lv_action TYPE i.

    cl_gui_frontend_services=>file_open_dialog(
      EXPORTING
        window_title      = '選擇 Excel 檔'
        initial_directory = gc_folder
        file_filter       = 'Excel (*.xlsx)|*.xlsx|'
        multiselection    = abap_false
      CHANGING
        file_table        = lt_files
        rc                = lv_rc
        user_action       = lv_action
      EXCEPTIONS
        OTHERS            = 1 ).
    IF sy-subrc <> 0
       OR lv_action <> cl_gui_frontend_services=>action_ok
       OR lt_files IS INITIAL.
      RETURN.
    ENDIF.

    READ TABLE lt_files INTO DATA(ls_file) INDEX 1.
    rv_file = ls_file-filename.
  ENDMETHOD.

  METHOD confirm_import.
    DATA: lv_question TYPE c LENGTH 200,
          lv_answer   TYPE c LENGTH 1.

    lv_question = |要將 { iv_count } 筆資料匯入 ZVA05_512 嗎？|
               && |相同的銷售文件＋物料會被覆蓋。|.

    CALL FUNCTION 'POPUP_TO_CONFIRM'
      EXPORTING
        titlebar              = '匯入 Excel'
        text_question         = lv_question
        text_button_1         = '匯入'
        text_button_2         = '取消'
        display_cancel_button = abap_false
      IMPORTING
        answer                = lv_answer
      EXCEPTIONS
        OTHERS                = 1.

    IF sy-subrc = 0 AND lv_answer = '1'.
      rv_ok = abap_true.
    ENDIF.
  ENDMETHOD.

  METHOD show_errors.
    DATA: lt_err TYPE tt_err,
          lo_pop TYPE REF TO cl_salv_table,
          lo_col TYPE REF TO cl_salv_column.

    IF it_err IS INITIAL.
      RETURN.
    ENDIF.
    lt_err = it_err.

    TRY.
        cl_salv_table=>factory(
          IMPORTING r_salv_table = lo_pop
          CHANGING  t_table      = lt_err ).
        lo_pop->set_screen_popup( start_column = 10
                                  end_column   = 110
                                  start_line   = 3
                                  end_line     = 15 ).

        DATA(lo_cols) = lo_pop->get_columns( ).
        lo_col = lo_cols->get_column( 'ROW' ).
        lo_col->set_long_text( 'Excel 列號' ).
        lo_col->set_medium_text( 'Excel 列號' ).
        lo_col->set_short_text( 'Excel 列' ).
        lo_col = lo_cols->get_column( 'TEXT' ).
        lo_col->set_long_text( '原因' ).
        lo_col->set_medium_text( '原因' ).
        lo_col->set_short_text( '原因' ).
        lo_cols->set_optimize( abap_true ).

        lo_pop->display( ).
      CATCH cx_salv_error.
    ENDTRY.
  ENDMETHOD.

ENDCLASS.
