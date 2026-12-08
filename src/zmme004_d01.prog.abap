*&---------------------------------------------------------------------*
*& Include          ZMME004_D01
*&---------------------------------------------------------------------*
CLASS lcx_error DEFINITION INHERITING FROM cx_static_check FINAL.
  PUBLIC SECTION.
    METHODS constructor
      IMPORTING iv_text TYPE string.

    METHODS if_message~get_text REDEFINITION.

  PRIVATE SECTION.
    DATA mv_text TYPE string.
ENDCLASS.

*&---------------------------------------------------------------------*
*& Excel workbook (.xlsx) from the front end
*&---------------------------------------------------------------------*
CLASS lcl_workbook DEFINITION FINAL.
  PUBLIC SECTION.
    TYPES: tt_sheet TYPE STANDARD TABLE OF string_table WITH EMPTY KEY,
           BEGIN OF ty_numeric_cell,
             row_number    TYPE i,
             column_number TYPE i,
             value         TYPE string,
           END OF ty_numeric_cell,
           tt_numeric_cells TYPE HASHED TABLE OF ty_numeric_cell
             WITH UNIQUE KEY row_number column_number,
           BEGIN OF ty_sheet,
             rows          TYPE tt_sheet,
             numeric_cells TYPE tt_numeric_cells,
           END OF ty_sheet.

    CLASS-METHODS read_first_sheet
      IMPORTING iv_file         TYPE string
      RETURNING VALUE(rs_sheet) TYPE ty_sheet
      RAISING   lcx_error.

    CLASS-METHODS download_template
      RAISING lcx_error.

  PRIVATE SECTION.
    CONSTANTS c_template_file TYPE string VALUE 'ZMME004_Template.xlsx'.
    CONSTANTS c_spreadsheet_ns TYPE string VALUE
      'http://schemas.openxmlformats.org/spreadsheetml/2006/main'.
    CONSTANTS c_package_rels_ns TYPE string VALUE
      'http://schemas.openxmlformats.org/package/2006/relationships'.

    CLASS-METHODS create_template
      RETURNING VALUE(rv_workbook) TYPE xstring
      RAISING   zcx_excel.

    CLASS-METHODS open
      IMPORTING iv_file         TYPE string
                iv_workbook     TYPE xstring
      RETURNING VALUE(ro_excel) TYPE REF TO cl_fdt_xl_spreadsheet
      RAISING   lcx_error.

    CLASS-METHODS numeric_cells
      IMPORTING iv_workbook     TYPE xstring
                iv_sheet_name  TYPE string
      RETURNING VALUE(rt_cells) TYPE tt_numeric_cells.

    CLASS-METHODS sheet_part_name
      IMPORTING io_zip             TYPE REF TO cl_abap_zip
                iv_sheet_name      TYPE string
      RETURNING VALUE(rv_part_name) TYPE string.

    CLASS-METHODS read_zip_xml
      IMPORTING io_zip             TYPE REF TO cl_abap_zip
                iv_part_name       TYPE string
      RETURNING VALUE(ro_document) TYPE REF TO if_ixml_document.

    CLASS-METHODS upload
      IMPORTING iv_file           TYPE string
      RETURNING VALUE(rv_xstring) TYPE xstring
      RAISING   lcx_error.
ENDCLASS.

*&---------------------------------------------------------------------*
*& Batch classification (class type 023)
*&---------------------------------------------------------------------*
CLASS lcl_batch_char DEFINITION FINAL.
  PUBLIC SECTION.
    TYPES: BEGIN OF ty_char_text,
             atnam TYPE atnam,
             atbez TYPE atbez,
           END OF ty_char_text,
           tt_char_text TYPE STANDARD TABLE OF ty_char_text WITH EMPTY KEY.

    METHODS batch_class
      IMPORTING iv_matnr        TYPE matnr
      RETURNING VALUE(rv_class) TYPE klasse_d.

    METHODS characteristic_list
      IMPORTING iv_class       TYPE klasse_d OPTIONAL
      RETURNING VALUE(rt_list) TYPE tt_char_text.

    METHODS descriptions
      IMPORTING it_chars       TYPE tt_atnam
      RETURNING VALUE(rt_text) TYPE tt_char_text.

    METHODS preview
      IMPORTING iv_matnr         TYPE matnr
                iv_charg         TYPE charg_d
                it_values        TYPE tt_char_value
      RETURNING VALUE(rs_result) TYPE ty_result.

    METHODS update
      IMPORTING iv_matnr         TYPE matnr
                iv_charg         TYPE charg_d
                it_values        TYPE tt_char_value
                iv_upload        TYPE abap_bool DEFAULT abap_false
      RETURNING VALUE(rs_result) TYPE ty_result.

  PRIVATE SECTION.
    CONSTANTS: c_klart             TYPE klah-klart VALUE '023',
               c_blank             TYPE string     VALUE 'BLANK',
               c_separator         TYPE c          VALUE ';',
               c_text_lang         TYPE spras      VALUE 'E',
               c_relation_equal    TYPE atcod      VALUE '1',
               c_numeric_precision TYPE i          VALUE 15.

    TYPES: BEGIN OF ty_char_def,
             atnam TYPE atnam,
             atfor TYPE atfor,
             atein TYPE atein,
           END OF ty_char_def,
           tt_char_def TYPE SORTED TABLE OF ty_char_def WITH NON-UNIQUE KEY atnam.

    TYPES: BEGIN OF ty_class_cache,
             matnr TYPE matnr,
             class TYPE klasse_d,
           END OF ty_class_cache,
           BEGIN OF ty_char_cache,
             class TYPE klasse_d,
             chars TYPE tt_char_def,
           END OF ty_char_cache.

    TYPES: tt_num  TYPE STANDARD TABLE OF bapi1003_alloc_values_num  WITH EMPTY KEY,
           tt_char TYPE STANDARD TABLE OF bapi1003_alloc_values_char WITH EMPTY KEY,
           tt_curr TYPE STANDARD TABLE OF bapi1003_alloc_values_curr WITH EMPTY KEY,
           BEGIN OF ty_values,
             num  TYPE tt_num,
             char TYPE tt_char,
             curr TYPE tt_curr,
           END OF ty_values,
           BEGIN OF ty_prepared,
             object_key            TYPE bapi1003_key-object_long,
             class                 TYPE klasse_d,
             current               TYPE ty_values,
             proposed              TYPE ty_values,
             update_classification TYPE abap_bool,
             update_vendor_batch   TYPE abap_bool,
             vendor_batch          TYPE mch1-licha,
           END OF ty_prepared.

    DATA: mt_class_cache TYPE HASHED TABLE OF ty_class_cache WITH UNIQUE KEY matnr,
          mt_char_cache  TYPE HASHED TABLE OF ty_char_cache  WITH UNIQUE KEY class.

    METHODS class_chars
      IMPORTING iv_class        TYPE klasse_d
      RETURNING VALUE(rt_chars) TYPE tt_char_def.

    METHODS prepare_update
      IMPORTING iv_matnr           TYPE matnr
                iv_charg           TYPE charg_d
                it_values          TYPE tt_char_value
                iv_upload          TYPE abap_bool
      RETURNING VALUE(rs_prepared) TYPE ty_prepared
      RAISING   lcx_error.

    METHODS current_value_text
      IMPORTING is_values      TYPE ty_values
                iv_charact      TYPE atnam
                iv_type         TYPE atfor
      RETURNING VALUE(rv_text) TYPE string.

    METHODS numeric_value_text
      IMPORTING iv_from        TYPE f
                iv_to          TYPE f
                iv_relation    TYPE atcod
                iv_plain       TYPE abap_bool DEFAULT abap_false
      RETURNING VALUE(rv_text) TYPE string.

    METHODS excel_number_text
      IMPORTING iv_value       TYPE string
      RETURNING VALUE(rv_text) TYPE string.

    METHODS split_values
      IMPORTING it_values        TYPE tt_char_value
      RETURNING VALUE(rt_values) TYPE tt_char_value.

    METHODS apply_value
      IMPORTING is_char   TYPE ty_char_def
                iv_value  TYPE string
                iv_upload TYPE abap_bool
      CHANGING  cs_values TYPE ty_values
      RAISING   lcx_error.

    METHODS set_char_value
      IMPORTING is_char   TYPE ty_char_def
                iv_value  TYPE string
      CHANGING  ct_char   TYPE tt_char.

    METHODS to_number
      IMPORTING is_char         TYPE ty_char_def
                iv_value        TYPE string
      RETURNING VALUE(rv_value) TYPE f
      RAISING   lcx_error.

    METHODS to_date_text
      IMPORTING iv_text        TYPE string
      RETURNING VALUE(rv_text) TYPE string.
ENDCLASS.

*&---------------------------------------------------------------------*
*& Selection screen events
*&---------------------------------------------------------------------*
CLASS lcl_screen DEFINITION FINAL.
  PUBLIC SECTION.
    CLASS-METHODS init.
    CLASS-METHODS pbo.
    CLASS-METHODS pai.
    CLASS-METHODS f4_file.

    CLASS-METHODS f4_characteristic
      IMPORTING iv_field TYPE dynfnam.

    CLASS-METHODS char_values
      RETURNING VALUE(rt_values) TYPE tt_char_value.

  PRIVATE SECTION.
    CLASS-METHODS check_input.

    CLASS-METHODS read_screen_field
      IMPORTING iv_field        TYPE dynfnam
      RETURNING VALUE(rv_value) TYPE string.
ENDCLASS.

*&---------------------------------------------------------------------*
*& Main flow: collect rows, update, show result
*&---------------------------------------------------------------------*
CLASS lcl_app DEFINITION FINAL.
  PUBLIC SECTION.
    METHODS run.
    METHODS preview_pbo.
    METHODS preview_pai.

    CLASS-METHODS to_matnr
      IMPORTING iv_text         TYPE string
      RETURNING VALUE(rv_matnr) TYPE matnr.

  PRIVATE SECTION.
    DATA: mt_chars             TYPE tt_atnam,
          mt_rows              TYPE tt_batch_row,
          mv_update_requested TYPE abap_bool,
          mv_has_ready_rows    TYPE abap_bool,
          mo_preview_dock      TYPE REF TO cl_gui_docking_container,
          mo_preview_alv       TYPE REF TO cl_salv_table,
          mr_preview_output    TYPE REF TO data,
          mr_result_output     TYPE REF TO data.

    METHODS read_excel
      RAISING lcx_error.

    METHODS read_screen
      RAISING lcx_error.

    METHODS check_plant_authority
      RETURNING VALUE(rv_ok) TYPE abap_bool.

    METHODS preview_batches.

    METHODS display_preview
      RAISING cx_salv_msg cx_salv_not_found lcx_error.

    METHODS update_batches
      IMPORTING iv_upload TYPE abap_bool DEFAULT abap_false.

    METHODS show_result.

    METHODS open_batch_display FOR EVENT link_click OF cl_salv_events_table
      IMPORTING row column.

    METHODS build_output_table
      IMPORTING iv_preview      TYPE abap_bool DEFAULT abap_false
      RETURNING VALUE(rr_table) TYPE REF TO data.

    METHODS set_column_texts
      IMPORTING io_alv     TYPE REF TO cl_salv_table
                iv_preview TYPE abap_bool DEFAULT abap_false
      RAISING   cx_salv_not_found.

    METHODS set_column_text
      IMPORTING io_column TYPE REF TO cl_salv_column
                iv_text   TYPE csequence.

    METHODS column_name
      IMPORTING iv_index       TYPE i
                iv_prefix      TYPE c DEFAULT 'C'
      RETURNING VALUE(rv_name) TYPE lvc_fname.

    METHODS alpha_in
      IMPORTING iv_text  TYPE string
      EXPORTING ev_value TYPE clike.
ENDCLASS.
