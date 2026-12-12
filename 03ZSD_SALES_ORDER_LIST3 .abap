*&---------------------------------------------------------------------*
*& Report ZSD_SALES_ORDER_LIST3
*&---------------------------------------------------------------------*
*& 程式說明：銷售訂單明細清單（類似 VA05）
*&   - 篩選條件：銷售組織 / 配銷通路 / 部門 / 銷售文件類型 / 文件日期 /
*&              銷售文件 / 買方 / 客戶採購單號 / 物料
*&   - 以 ALV（CL_SALV_TABLE）顯示：可排序、篩選、匯出 Excel、儲存版面
*&   - 點選銷售文件 → VA03；點選物料 → MM03
*&   - 依權限物件 V_VBAK_VKO（活動 03）過濾無權限資料
*&   - 選擇畫面與 ALV 欄位標題皆以中文寫在程式中，不需維護 Text elements
*&   - 顯示買方名稱（KNA1）與物料名稱（物料主檔 MAKT，依登入語言）
*& 系統需求：S/4HANA 或 SAP NetWeaver 7.40 SP08 以上
*&---------------------------------------------------------------------*
REPORT zsd_sales_order_list3.

TABLES: vbak, vbap.

*----------------------------------------------------------------------*
* 輸出結構（欄位順序同截圖）
*----------------------------------------------------------------------*
TYPES: BEGIN OF ty_out,
         bstnk  TYPE vbak-bstnk,   " Customer Reference
         audat  TYPE vbak-audat,   " Document Date
         auart  TYPE vbak-auart,   " Sales Document Type
         vbeln  TYPE vbak-vbeln,   " Sales Document
         posnr  TYPE vbap-posnr,   " Item
         kunnr  TYPE vbak-kunnr,   " Sold-To Party
         name1  TYPE kna1-name1,   " Sold-To 名稱
         matnr  TYPE vbap-matnr,   " Material
         maktx  TYPE makt-maktx,   " 物料名稱（物料主檔）
         arktx  TYPE vbap-arktx,   " 物料說明（訂單項目文字）
         kwmeng TYPE vbap-kwmeng,  " Order Quantity (Item)
         vrkme  TYPE vbap-vrkme,   " Sales Unit
         netwr  TYPE vbap-netwr,   " Net Value
         waerk  TYPE vbap-waerk,   " Currency
         vkorg  TYPE vbak-vkorg,   " Sales Organization
         vtweg  TYPE vbak-vtweg,   " Distribution Channel
         spart  TYPE vbak-spart,   " Division
       END OF ty_out,
       tt_out TYPE STANDARD TABLE OF ty_out WITH EMPTY KEY.

*----------------------------------------------------------------------*
* 選擇畫面
*----------------------------------------------------------------------*
" 區塊標題 gv_b01 由系統自動宣告，於 INITIALIZATION 填入中文
SELECTION-SCREEN BEGIN OF BLOCK b1 WITH FRAME TITLE gv_b01.
  SELECT-OPTIONS: s_vkorg FOR vbak-vkorg,
                  s_vtweg FOR vbak-vtweg,
                  s_spart FOR vbak-spart,
                  s_auart FOR vbak-auart,              " 輸入 OR 即可（內部值 TA）
                  s_audat FOR vbak-audat OBLIGATORY,
                  s_vbeln FOR vbak-vbeln,
                  s_kunnr FOR vbak-kunnr,
                  s_bstnk FOR vbak-bstnk,
                  s_matnr FOR vbap-matnr.
SELECTION-SCREEN END OF BLOCK b1.

*----------------------------------------------------------------------*
* 報表類別
*----------------------------------------------------------------------*
CLASS lcl_report DEFINITION FINAL.
  PUBLIC SECTION.
    METHODS run.

  PRIVATE SECTION.
    DATA: mt_out TYPE tt_out,
          mo_alv TYPE REF TO cl_salv_table.

    METHODS: get_data,
             check_authority,
             display,
             set_columns,
             on_link_click FOR EVENT link_click OF cl_salv_events_table
               IMPORTING row column.
ENDCLASS.

CLASS lcl_report IMPLEMENTATION.

  METHOD run.
    get_data( ).
    check_authority( ).

    IF mt_out IS INITIAL.
      MESSAGE '查無符合條件的資料' TYPE 'S' DISPLAY LIKE 'W'.
      RETURN.
    ENDIF.

    display( ).
  ENDMETHOD.

  METHOD get_data.
    SELECT k~bstnk, k~audat, k~auart, k~vbeln, p~posnr,
           k~kunnr, c~name1,
           p~matnr, m~maktx, p~arktx, p~kwmeng, p~vrkme, p~netwr, p~waerk,
           k~vkorg, k~vtweg, k~spart
      FROM vbak AS k
      INNER JOIN vbap AS p
        ON p~vbeln = k~vbeln
      LEFT OUTER JOIN kna1 AS c
        ON c~kunnr = k~kunnr
      LEFT OUTER JOIN makt AS m              " 物料名稱（登入語言）
        ON  m~matnr = p~matnr
        AND m~spras = @sy-langu
      WHERE k~vkorg IN @s_vkorg
        AND k~vtweg IN @s_vtweg
        AND k~spart IN @s_spart
        AND k~auart IN @s_auart
        AND k~audat IN @s_audat
        AND k~vbeln IN @s_vbeln
        AND k~kunnr IN @s_kunnr
        AND k~bstnk IN @s_bstnk
        AND p~matnr IN @s_matnr
      ORDER BY k~vbeln, p~posnr
      INTO CORRESPONDING FIELDS OF TABLE @mt_out.
  ENDMETHOD.

  METHOD check_authority.
    TYPES: BEGIN OF ty_org,
             vkorg TYPE vbak-vkorg,
             vtweg TYPE vbak-vtweg,
             spart TYPE vbak-spart,
           END OF ty_org.
    DATA: lt_org     TYPE SORTED TABLE OF ty_org WITH UNIQUE KEY vkorg vtweg spart,
          lv_removed TYPE abap_bool.

    " 收集不重複的 銷售組織 / 配銷通路 / 部門
    LOOP AT mt_out ASSIGNING FIELD-SYMBOL(<ls_out>).
      INSERT VALUE #( vkorg = <ls_out>-vkorg
                      vtweg = <ls_out>-vtweg
                      spart = <ls_out>-spart ) INTO TABLE lt_org.
    ENDLOOP.

    " 沒有顯示權限的銷售範圍，資料移除
    LOOP AT lt_org ASSIGNING FIELD-SYMBOL(<ls_org>).
      AUTHORITY-CHECK OBJECT 'V_VBAK_VKO'
        ID 'VKORG' FIELD <ls_org>-vkorg
        ID 'VTWEG' FIELD <ls_org>-vtweg
        ID 'SPART' FIELD <ls_org>-spart
        ID 'ACTVT' FIELD '03'.
      IF sy-subrc <> 0.
        DELETE mt_out WHERE vkorg = <ls_org>-vkorg
                        AND vtweg = <ls_org>-vtweg
                        AND spart = <ls_org>-spart.
        lv_removed = abap_true.
      ENDIF.
    ENDLOOP.

    IF lv_removed = abap_true.
      MESSAGE '部分資料因無權限已被排除' TYPE 'S'.
    ENDIF.
  ENDMETHOD.

  METHOD display.
    TRY.
        cl_salv_table=>factory(
          IMPORTING r_salv_table = mo_alv
          CHANGING  t_table      = mt_out ).
      CATCH cx_salv_msg INTO DATA(lx_msg).
        MESSAGE lx_msg TYPE 'S' DISPLAY LIKE 'E'.
        RETURN.
    ENDTRY.

    " 工具列：開啟全部標準功能（排序、篩選、匯出 Excel…）
    mo_alv->get_functions( )->set_all( abap_true ).

    " 顯示設定
    DATA(lo_display) = mo_alv->get_display_settings( ).
    lo_display->set_striped_pattern( abap_true ).
    lo_display->set_list_header( '銷售訂單明細清單' ).

    " 版面配置：允許使用者儲存 / 設定預設版面
    DATA(lo_layout) = mo_alv->get_layout( ).
    lo_layout->set_key( VALUE #( report = sy-repid ) ).
    lo_layout->set_save_restriction( if_salv_c_layout=>restrict_none ).
    lo_layout->set_default( abap_true ).

    set_columns( ).

    " 事件：點選連結
    DATA(lo_events) = mo_alv->get_event( ).
    SET HANDLER on_link_click FOR lo_events.

    mo_alv->display( ).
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

    " ALV 欄位中文標題（要改名稱，改這裡就好）
    lt_text = VALUE #(
      ( column = 'BSTNK'  text = '客戶採購單號' )
      ( column = 'AUDAT'  text = '文件日期' )
      ( column = 'AUART'  text = '銷售文件類型' )
      ( column = 'VBELN'  text = '銷售文件' )
      ( column = 'POSNR'  text = '項目' )
      ( column = 'KUNNR'  text = '買方' )
      ( column = 'NAME1'  text = '買方名稱' )
      ( column = 'MATNR'  text = '物料' )
      ( column = 'MAKTX'  text = '物料名稱' )
      ( column = 'ARKTX'  text = '物料說明' )
      ( column = 'KWMENG' text = '訂單數量' )
      ( column = 'VRKME'  text = '銷售單位' )
      ( column = 'NETWR'  text = '淨值' )
      ( column = 'WAERK'  text = '幣別' )
      ( column = 'VKORG'  text = '銷售組織' )
      ( column = 'VTWEG'  text = '配銷通路' )
      ( column = 'SPART'  text = '部門' ) ).

    TRY.
        LOOP AT lt_text ASSIGNING FIELD-SYMBOL(<ls_text>).
          lo_column = lo_cols->get_column( <ls_text>-column ).
          lo_column->set_short_text( CONV #( <ls_text>-text ) ).
          lo_column->set_medium_text( CONV #( <ls_text>-text ) ).
          lo_column->set_long_text( <ls_text>-text ).
        ENDLOOP.

        " 銷售文件、物料 設為可點選連結
        DATA(lo_col) = CAST cl_salv_column_table( lo_cols->get_column( 'VBELN' ) ).
        lo_col->set_cell_type( if_salv_c_cell_type=>hotspot ).

        lo_col = CAST cl_salv_column_table( lo_cols->get_column( 'MATNR' ) ).
        lo_col->set_cell_type( if_salv_c_cell_type=>hotspot ).

        " 數量 / 金額 的參考欄位
        lo_cols->get_column( 'KWMENG' )->set_quantity_column( 'VRKME' ).
        lo_cols->get_column( 'NETWR' )->set_currency_column( 'WAERK' ).

        " 配銷通路、部門 預設隱藏（可在版面配置中打開）
        lo_cols->get_column( 'VTWEG' )->set_visible( abap_false ).
        lo_cols->get_column( 'SPART' )->set_visible( abap_false ).

      CATCH cx_salv_error INTO DATA(lx_err).
        MESSAGE lx_err TYPE 'S' DISPLAY LIKE 'W'.
    ENDTRY.
  ENDMETHOD.

  METHOD on_link_click.
    READ TABLE mt_out INDEX row ASSIGNING FIELD-SYMBOL(<ls_out>).
    IF sy-subrc <> 0.
      RETURN.
    ENDIF.

    TRY.
        CASE column.
          WHEN 'VBELN'.
            SET PARAMETER ID 'AUN' FIELD <ls_out>-vbeln.
            CALL TRANSACTION 'VA03' WITH AUTHORITY-CHECK AND SKIP FIRST SCREEN.
          WHEN 'MATNR'.
            SET PARAMETER ID 'MAT' FIELD <ls_out>-matnr.
            CALL TRANSACTION 'MM03' WITH AUTHORITY-CHECK AND SKIP FIRST SCREEN.
        ENDCASE.
      CATCH cx_sy_authorization_error.
        MESSAGE '您沒有執行此交易代碼的權限' TYPE 'S' DISPLAY LIKE 'E'.
    ENDTRY.
  ENDMETHOD.

ENDCLASS.

*----------------------------------------------------------------------*
* 事件
*----------------------------------------------------------------------*
INITIALIZATION.
  " 選擇畫面中文標題（會覆蓋 Text elements 的選擇文字）
  gv_b01 = '選擇條件'.
  %_s_vkorg_%_app_%-text = '銷售組織'.
  %_s_vtweg_%_app_%-text = '配銷通路'.
  %_s_spart_%_app_%-text = '部門'.
  %_s_auart_%_app_%-text = '銷售文件類型'.
  %_s_audat_%_app_%-text = '文件日期'.
  %_s_vbeln_%_app_%-text = '銷售文件'.
  %_s_kunnr_%_app_%-text = '買方'.
  %_s_bstnk_%_app_%-text = '客戶採購單號'.
  %_s_matnr_%_app_%-text = '物料'.

  " 文件日期預設：本月 1 日 ~ 今天（避免一次撈全部資料）
  s_audat-sign     = 'I'.
  s_audat-option   = 'BT'.
  s_audat-low      = sy-datum.
  s_audat-low+6(2) = '01'.
  s_audat-high     = sy-datum.
  APPEND s_audat.

START-OF-SELECTION.
  NEW lcl_report( )->run( ).
