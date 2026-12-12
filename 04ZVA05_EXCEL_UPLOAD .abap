*&---------------------------------------------------------------------*
*& Report ZVA05_EXCEL_UPLOAD
*&---------------------------------------------------------------------*
*& 程式說明：顯示自建表 ZVA05_512 的 ALV，按「匯入」選擇 Excel 檔匯入
*&   - Excel 第 1 列為標題，第 2 列起為資料：
*&       A 欄 VBELN、B 欄 MATNR、C 欄 KWMENG、D 欄 VRKME
*&   - 相同 key（VBELN + MATNR）以 Excel 內容覆蓋（MODIFY）
*&   - 單位（VRKME）空白就存空白
*&   - 用 CL_FDT_XL_SPREADSHEET 讀 .xlsx，不需要 Excel OLE，
*&     SAP GUI for HTML（網頁版 GUI）也能用
*&   - ALV 放在預設容器，「匯入」按鈕直接加在工具列，不用另做 GUI status
*& 系統需求：S/4HANA 或 SAP NetWeaver 7.40 SP08 以上
*&---------------------------------------------------------------------*
REPORT zva05_excel_upload.

" 選擇檔案時預設開啟的資料夾（請改成你電腦上 1212EXCEL 資料夾的實際路徑）
CONSTANTS gc_folder TYPE string VALUE 'C:\1212EXCEL'.

TYPES tt_data TYPE STANDARD TABLE OF zva05_512 WITH EMPTY KEY.

*----------------------------------------------------------------------*
* 應用程式類別
*----------------------------------------------------------------------*
CLASS lcl_app DEFINITION FINAL.
  PUBLIC SECTION.
    METHODS run.

  PRIVATE SECTION.
    TYPES: BEGIN OF ty_err,
             row  TYPE i,
             text TYPE c LENGTH 120,
           END OF ty_err,
           tt_err TYPE STANDARD TABLE OF ty_err WITH EMPTY KEY.

    DATA: mt_data TYPE tt_data,
          mo_alv  TYPE REF TO cl_salv_table.

    METHODS: load_data,
             display,
             on_function FOR EVENT added_function OF cl_salv_events_table
               IMPORTING e_salv_function,
             import_excel,
             select_file
               RETURNING VALUE(rv_file) TYPE string,
             read_excel
               IMPORTING iv_file   TYPE string
               EXPORTING et_upload TYPE tt_data
                         et_err    TYPE tt_err,
             get_cell
               IMPORTING is_row          TYPE any
                         iv_col          TYPE i
               RETURNING VALUE(rv_value) TYPE string,
             show_errors
               IMPORTING it_err TYPE tt_err.
ENDCLASS.

CLASS lcl_app IMPLEMENTATION.

  METHOD run.
    load_data( ).
    display( ).
  ENDMETHOD.

  METHOD load_data.
    SELECT * FROM zva05_512
      ORDER BY PRIMARY KEY
      INTO TABLE @mt_data.
  ENDMETHOD.

  METHOD display.
    TYPES: BEGIN OF ty_text,
             column TYPE lvc_fname,
             text   TYPE scrtext_l,
           END OF ty_text.
    DATA: lt_text   TYPE STANDARD TABLE OF ty_text WITH EMPTY KEY,
          lo_column TYPE REF TO cl_salv_column.

    " ALV 放在預設容器（cl_gui_container=>default_screen），才能直接加自訂按鈕
    TRY.
        cl_salv_table=>factory(
          EXPORTING r_container  = cl_gui_container=>default_screen
          IMPORTING r_salv_table = mo_alv
          CHANGING  t_table      = mt_data ).
      CATCH cx_salv_msg INTO DATA(lx_msg).
        MESSAGE lx_msg TYPE 'E'.
    ENDTRY.

    " 工具列：標準功能 + 「匯入」按鈕
    DATA(lo_functions) = mo_alv->get_functions( ).
    lo_functions->set_all( abap_true ).
    TRY.
        lo_functions->add_function(
          name     = 'IMPORT'
          icon     = CONV #( icon_import )
          text     = '匯入'
          tooltip  = '選擇 Excel 檔匯入資料'
          position = if_salv_c_function_position=>right_of_salv_functions ).
      CATCH cx_salv_existing cx_salv_wrong_call.
    ENDTRY.

    " 顯示設定
    DATA(lo_display) = mo_alv->get_display_settings( ).
    lo_display->set_list_header( 'ZVA05_512 資料（可從 Excel 匯入）' ).
    lo_display->set_striped_pattern( abap_true ).

    " 欄位中文標題
    DATA(lo_cols) = mo_alv->get_columns( ).
    lo_cols->set_optimize( abap_true ).
    lt_text = VALUE #(
      ( column = 'VBELN'  text = '銷售文件' )
      ( column = 'MATNR'  text = '物料' )
      ( column = 'KWMENG' text = '訂單數量' )
      ( column = 'VRKME'  text = '銷售單位' ) ).
    TRY.
        LOOP AT lt_text ASSIGNING FIELD-SYMBOL(<ls_text>).
          lo_column = lo_cols->get_column( <ls_text>-column ).
          lo_column->set_short_text( CONV #( <ls_text>-text ) ).
          lo_column->set_medium_text( CONV #( <ls_text>-text ) ).
          lo_column->set_long_text( <ls_text>-text ).
        ENDLOOP.
        lo_cols->get_column( 'KWMENG' )->set_quantity_column( 'VRKME' ).
      CATCH cx_salv_error.
    ENDTRY.

    " 按鈕事件
    DATA(lo_events) = mo_alv->get_event( ).
    SET HANDLER on_function FOR lo_events.

    mo_alv->display( ).
  ENDMETHOD.

  METHOD on_function.
    CASE e_salv_function.
      WHEN 'IMPORT'.
        import_excel( ).
    ENDCASE.
  ENDMETHOD.

  METHOD import_excel.
    DATA: lv_question TYPE c LENGTH 200,
          lv_answer   TYPE c LENGTH 1.

    " 1. 選檔
    DATA(lv_file) = select_file( ).
    IF lv_file IS INITIAL.
      RETURN.
    ENDIF.

    " 2. 讀 Excel
    read_excel( EXPORTING iv_file   = lv_file
                IMPORTING et_upload = DATA(lt_upload)
                          et_err    = DATA(lt_err) ).

    " 有問題的列先列出來（這些列不會匯入）
    show_errors( lt_err ).

    IF lt_upload IS INITIAL.
      MESSAGE 'Excel 裡沒有可匯入的資料' TYPE 'S' DISPLAY LIKE 'W'.
      RETURN.
    ENDIF.

    " 3. 確認
    lv_question = |要將 { lines( lt_upload ) } 筆資料匯入 ZVA05_512 嗎？| &&
                  |相同銷售文件與物料的資料會被覆蓋。|.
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
    IF sy-subrc <> 0 OR lv_answer <> '1'.
      MESSAGE '已取消匯入' TYPE 'S'.
      RETURN.
    ENDIF.

    " 4. 寫入資料表：已存在就更新，不存在就新增
    MODIFY zva05_512 FROM TABLE @lt_upload.
    IF sy-subrc = 0.
      COMMIT WORK.
      MESSAGE |已匯入 { lines( lt_upload ) } 筆資料| TYPE 'S'.
    ELSE.
      ROLLBACK WORK.
      MESSAGE '寫入資料表失敗，已還原' TYPE 'S' DISPLAY LIKE 'E'.
    ENDIF.

    " 5. 重新讀取並更新 ALV
    load_data( ).
    mo_alv->refresh( refresh_mode = if_salv_c_refresh=>full ).
  ENDMETHOD.

  METHOD select_file.
    DATA: lt_files  TYPE filetable,
          lv_rc     TYPE i,
          lv_action TYPE i.

    cl_gui_frontend_services=>file_open_dialog(
      EXPORTING
        window_title      = '選擇要匯入的 Excel 檔'
        initial_directory = gc_folder
        file_filter       = 'Excel 檔案 (*.xlsx)|*.xlsx|'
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

    rv_file = lt_files[ 1 ]-filename.
  ENDMETHOD.

  METHOD read_excel.
    DATA: lt_bin     TYPE solix_tab,
          lv_len     TYPE i,
          lv_matnr_c TYPE matnr,
          lv_unit_c  TYPE meins.
    FIELD-SYMBOLS <lt_sheet> TYPE STANDARD TABLE.

    CLEAR: et_upload, et_err.

    " 1. 以二進位方式上傳檔案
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
    IF sy-subrc <> 0.
      APPEND VALUE #( row = 0 text = '無法讀取檔案，請確認檔案沒有被 Excel 開著' ) TO et_err.
      RETURN.
    ENDIF.

    " 2. 解析 .xlsx，取第一個工作表
    DATA(lv_xstr) = cl_bcs_convert=>solix_to_xstring( it_solix = lt_bin
                                                      iv_size  = lv_len ).
    TRY.
        DATA(lo_excel) = NEW cl_fdt_xl_spreadsheet( document_name = iv_file
                                                    xdocument     = lv_xstr ).
        lo_excel->if_fdt_doc_spreadsheet~get_worksheet_names(
          IMPORTING worksheet_names = DATA(lt_sheets) ).
        DATA(lo_sheet) = lo_excel->if_fdt_doc_spreadsheet~get_itab_from_worksheet( lt_sheets[ 1 ] ).
      CATCH cx_fdt_excel_core cx_sy_itab_line_not_found.
        APPEND VALUE #( row = 0 text = '檔案不是有效的 .xlsx，請用 Excel 另存成 .xlsx 再試' ) TO et_err.
        RETURN.
    ENDTRY.
    ASSIGN lo_sheet->* TO <lt_sheet>.

    " 3. 逐列轉換（第 1 列是標題，跳過）
    LOOP AT <lt_sheet> ASSIGNING FIELD-SYMBOL(<ls_row>).
      DATA(lv_row) = sy-tabix.
      IF lv_row = 1.
        CONTINUE.
      ENDIF.

      DATA(lv_vbeln) = get_cell( is_row = <ls_row> iv_col = 1 ).
      DATA(lv_matnr) = get_cell( is_row = <ls_row> iv_col = 2 ).
      DATA(lv_qty)   = get_cell( is_row = <ls_row> iv_col = 3 ).
      DATA(lv_unit)  = get_cell( is_row = <ls_row> iv_col = 4 ).

      " 整列空白就略過
      IF lv_vbeln IS INITIAL AND lv_matnr IS INITIAL
         AND lv_qty IS INITIAL AND lv_unit IS INITIAL.
        CONTINUE.
      ENDIF.

      IF lv_vbeln IS INITIAL OR lv_matnr IS INITIAL.
        APPEND VALUE #( row = lv_row text = '銷售文件（VBELN）和物料（MATNR）不可空白' ) TO et_err.
        CONTINUE.
      ENDIF.

      DATA(ls_data) = VALUE zva05_512( ).

      " 銷售文件：補前導零（100 → 0000000100）
      IF strlen( lv_vbeln ) > 10.
        APPEND VALUE #( row = lv_row text = |銷售文件 { lv_vbeln } 超過 10 碼| ) TO et_err.
        CONTINUE.
      ENDIF.
      ls_data-vbeln = lv_vbeln.
      ls_data-vbeln = |{ ls_data-vbeln ALPHA = IN }|.

      " 物料：轉大寫並轉成系統內部格式
      lv_matnr_c = to_upper( lv_matnr ).
      CALL FUNCTION 'CONVERSION_EXIT_MATN1_INPUT'
        EXPORTING
          input  = lv_matnr_c
        IMPORTING
          output = ls_data-matnr
        EXCEPTIONS
          OTHERS = 1.
      IF sy-subrc <> 0.
        APPEND VALUE #( row = lv_row text = |物料 { lv_matnr } 格式不正確| ) TO et_err.
        CONTINUE.
      ENDIF.

      " 數量
      IF lv_qty IS NOT INITIAL.
        TRY.
            ls_data-kwmeng = lv_qty.
          CATCH cx_sy_conversion_error.
            APPEND VALUE #( row = lv_row text = |數量 { lv_qty } 不是有效的數字| ) TO et_err.
            CONTINUE.
        ENDTRY.
      ENDIF.

      " 單位：有填才轉換，空白就保持空白
      IF lv_unit IS NOT INITIAL.
        lv_unit_c = to_upper( lv_unit ).
        CALL FUNCTION 'CONVERSION_EXIT_CUNIT_INPUT'
          EXPORTING
            input    = lv_unit_c
            language = sy-langu
          IMPORTING
            output   = ls_data-vrkme
          EXCEPTIONS
            OTHERS   = 1.
        IF sy-subrc <> 0.
          APPEND VALUE #( row = lv_row text = |單位 { lv_unit } 在系統裡不存在| ) TO et_err.
          CONTINUE.
        ENDIF.
      ENDIF.

      " Excel 裡同一個 key 出現兩次，以後面那列為準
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

  METHOD get_cell.
    ASSIGN COMPONENT iv_col OF STRUCTURE is_row TO FIELD-SYMBOL(<lv_cell>).
    IF sy-subrc = 0.
      rv_value = condense( CONV string( <lv_cell> ) ).
    ENDIF.
  ENDMETHOD.

  METHOD show_errors.
    DATA lt_err TYPE tt_err.

    IF it_err IS INITIAL.
      RETURN.
    ENDIF.
    lt_err = it_err.

    TRY.
        cl_salv_table=>factory(
          IMPORTING r_salv_table = DATA(lo_pop)
          CHANGING  t_table      = lt_err ).
        lo_pop->set_screen_popup( start_column = 10
                                  end_column   = 110
                                  start_line   = 3
                                  end_line     = 15 ).
        lo_pop->get_display_settings( )->set_list_header( '以下 Excel 列不會匯入' ).

        DATA(lo_cols) = lo_pop->get_columns( ).
        DATA(lo_col) = lo_cols->get_column( 'ROW' ).
        lo_col->set_short_text( 'Excel 列' ).
        lo_col->set_medium_text( 'Excel 列號' ).
        lo_col->set_long_text( 'Excel 列號' ).
        lo_col = lo_cols->get_column( 'TEXT' ).
        lo_col->set_short_text( '原因' ).
        lo_col->set_medium_text( '原因' ).
        lo_col->set_long_text( '原因' ).
        lo_cols->set_optimize( abap_true ).

        lo_pop->display( ).
      CATCH cx_salv_error.
    ENDTRY.
  ENDMETHOD.

ENDCLASS.

*----------------------------------------------------------------------*
* 主程式
*----------------------------------------------------------------------*
DATA go_app TYPE REF TO lcl_app.

START-OF-SELECTION.
  go_app = NEW #( ).
  go_app->run( ).
  " 輸出一個空白清單，讓系統顯示清單畫面；ALV 會蓋在這個畫面的預設容器上
  WRITE space.
