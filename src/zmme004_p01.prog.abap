*&---------------------------------------------------------------------*
*& Include          ZMME004_P01
*&---------------------------------------------------------------------*
CLASS lcx_error IMPLEMENTATION.

  METHOD constructor.
    super->constructor( ).
    mv_text = iv_text.
  ENDMETHOD.

  METHOD if_message~get_text.
    result = mv_text.
  ENDMETHOD.

ENDCLASS.

*&---------------------------------------------------------------------*
*& Excel workbook (.xlsx) from the front end
*&---------------------------------------------------------------------*
CLASS lcl_workbook IMPLEMENTATION.

  METHOD download_template.
    DATA: lv_filename TYPE string,
          lv_path     TYPE string,
          lv_fullpath TYPE string,
          lv_action   TYPE i.

    DATA(lv_title) = CONV string( TEXT-t01 ).

    cl_gui_frontend_services=>file_save_dialog(
      EXPORTING
        window_title        = lv_title
        default_extension   = 'xlsx'
        default_file_name   = c_template_file
        file_filter         = 'Excel Workbook (*.xlsx)|*.xlsx|'
        prompt_on_overwrite = abap_true
      CHANGING
        filename            = lv_filename
        path                = lv_path
        fullpath            = lv_fullpath
        user_action         = lv_action
      EXCEPTIONS
        OTHERS              = 1 ).

    IF sy-subrc <> 0.
      RAISE EXCEPTION TYPE lcx_error
        EXPORTING iv_text = 'Cannot open the template save dialog'.
    ENDIF.

    IF lv_action <> cl_gui_frontend_services=>action_ok OR lv_fullpath IS INITIAL.
      RETURN.
    ENDIF.

    TRY.
        DATA(lv_workbook) = create_template( ).
      CATCH zcx_excel INTO DATA(lx_excel).
        RAISE EXCEPTION TYPE lcx_error
          EXPORTING iv_text = |Cannot create the Excel template ({ lx_excel->get_text( ) })|.
    ENDTRY.

    DATA(lt_binary)   = cl_bcs_convert=>xstring_to_solix( lv_workbook ).

    cl_gui_frontend_services=>gui_download(
      EXPORTING
        filename     = lv_fullpath
        filetype     = 'BIN'
        bin_filesize = xstrlen( lv_workbook )
      CHANGING
        data_tab     = lt_binary
      EXCEPTIONS
        OTHERS       = 1 ).

    IF sy-subrc <> 0.
      RAISE EXCEPTION TYPE lcx_error
        EXPORTING iv_text = |Cannot download { lv_filename }|.
    ENDIF.
  ENDMETHOD.

  METHOD create_template.
    DATA(lo_excel) = NEW zcl_excel( ).
    DATA(lo_sheet) = lo_excel->get_active_worksheet( ).
    lo_sheet->set_title( 'Template' ).

    " หัวกลุ่มคอลัมน์
    DATA(lo_fixed_group) = lo_excel->add_new_style( ).
    lo_fixed_group->font->name = 'Aptos Narrow'.
    CLEAR lo_fixed_group->font->scheme.
    lo_fixed_group->alignment->horizontal = zcl_excel_style_alignment=>c_horizontal_center.
    lo_fixed_group->alignment->vertical   = zcl_excel_style_alignment=>c_vertical_center.
    lo_fixed_group->fill->filltype        = zcl_excel_style_fill=>c_fill_solid.
    lo_fixed_group->fill->fgcolor-rgb     = 'FFE97132'.

    DATA(lo_dynamic_group) = lo_excel->add_new_style( io_clone_of = lo_fixed_group ).
    lo_dynamic_group->fill->fgcolor-rgb = 'FF4EA72E'.

    lo_sheet->set_merge( ip_range = 'B1:D1'
                         ip_value = 'Fix Field'
                         ip_style = lo_fixed_group->get_guid( ) ).
    lo_sheet->set_merge( ip_range = 'E1:I1'
                         ip_value = 'Dynamic Field Characteristic'
                         ip_style = lo_dynamic_group->get_guid( ) ).

    " หัวคอลัมน์
    DATA(lo_border) = NEW zcl_excel_style_border( ).
    lo_border->border_style = zcl_excel_style_border=>c_border_thin.

    DATA(lo_fixed_header) = lo_excel->add_new_style( ).
    lo_fixed_header->font->name            = 'Aptos Display'.
    lo_fixed_header->font->size            = 10.
    lo_fixed_header->borders->allborders   = lo_border.
    lo_fixed_header->alignment->horizontal = zcl_excel_style_alignment=>c_horizontal_left.
    lo_fixed_header->alignment->vertical   = zcl_excel_style_alignment=>c_vertical_center.
    CLEAR lo_fixed_header->font->scheme.

    DATA(lo_dynamic_header) = lo_excel->add_new_style( io_clone_of = lo_fixed_header ).
    lo_dynamic_header->font->name          = 'Leelawadee UI'.
    lo_dynamic_header->font->size          = '10.5'.
    lo_dynamic_header->alignment->vertical = zcl_excel_style_alignment=>c_vertical_top.
    lo_dynamic_header->fill->filltype      = zcl_excel_style_fill=>c_fill_solid.
    lo_dynamic_header->fill->fgcolor-rgb   = 'FFFFE5E5'.

    lo_sheet->set_cell( ip_columnrow = 'B2' ip_value = 'MATNR' ).
    lo_sheet->set_cell( ip_columnrow = 'C2' ip_value = 'PLANT' ).
    lo_sheet->set_cell( ip_columnrow = 'D2' ip_value = 'BATCH NUM' ).
    lo_sheet->set_cell( ip_columnrow = 'E2' ip_value = 'ZCHEM_C' ).
    lo_sheet->set_cell( ip_columnrow = 'F2' ip_value = 'ZCHEM_SI' ).
    lo_sheet->set_cell( ip_columnrow = 'G2' ip_value = 'ZCHEM_MN' ).
    lo_sheet->set_cell( ip_columnrow = 'H2' ip_value = 'ZCHEM_P' ).
    lo_sheet->set_cell( ip_columnrow = 'I2' ip_value = 'ZCHEM_S' ).
    lo_sheet->set_area_style( ip_range = 'B2:D2' ip_style = lo_fixed_header->get_guid( ) ).
    lo_sheet->set_area_style( ip_range = 'E2:I2' ip_style = lo_dynamic_header->get_guid( ) ).

    DATA(lo_marker) = lo_excel->add_new_style( ).
    lo_marker->font->name = 'Aptos Narrow'.
    lo_marker->font->bold = abap_true.
    CLEAR lo_marker->font->scheme.
    lo_sheet->set_cell( ip_columnrow = 'A2'
                        ip_value     = '**header'
                        ip_style     = lo_marker->get_guid( ) ).
    lo_sheet->set_cell( ip_columnrow = 'A3'
                        ip_value     = '**value'
                        ip_style     = lo_marker->get_guid( ) ).

    " ช่องกรอกข้อมูล
    DATA(lo_key_input) = lo_excel->add_new_style( ).
    lo_key_input->font->name                 = 'Aptos Narrow'.
    lo_key_input->borders->allborders        = lo_border.
    lo_key_input->number_format->format_code = zcl_excel_style_number_format=>c_format_text.
    CLEAR lo_key_input->font->scheme.

    DATA(lo_characteristic_input) = lo_excel->add_new_style( io_clone_of = lo_key_input ).
    lo_characteristic_input->number_format->format_code =
      zcl_excel_style_number_format=>c_format_general.
    lo_characteristic_input->alignment->horizontal = zcl_excel_style_alignment=>c_horizontal_center.

    lo_sheet->set_area_style( ip_range = 'B3:D5' ip_style = lo_key_input->get_guid( ) ).
    lo_sheet->set_area_style( ip_range = 'E3:I5' ip_style = lo_characteristic_input->get_guid( ) ).

    lo_sheet->set_column_width( ip_column = 'A' ip_width_fix = '11.9140625' ).
    lo_sheet->set_column_width( ip_column = 'B' ip_width_fix = '18.33203125' ).
    lo_sheet->set_column_width( ip_column = 'C' ip_width_fix = '11.9140625' ).
    lo_sheet->set_column_width( ip_column = 'D' ip_width_fix = '15.9140625' ).
    lo_sheet->set_column_width( ip_column = 'E' ip_width_fix = '13.83203125' ).
    lo_sheet->set_column_width( ip_column = 'F' ip_width_fix = '15.4140625' ).
    lo_sheet->set_column_width( ip_column = 'G' ip_width_fix = '16.08203125' ).
    lo_sheet->set_column_width( ip_column = 'H' ip_width_fix = '11.9140625' ).
    lo_sheet->set_column_width( ip_column = 'I' ip_width_fix = '11.9140625' ).

    DO 5 TIMES.
      lo_sheet->get_row( sy-index )->set_row_height( '16.5' ).
    ENDDO.
    lo_sheet->get_row( 2 )->set_row_height( 17 ).

    DATA(lo_writer) = NEW zcl_excel_writer_2007( ).
    rv_workbook = lo_writer->zif_excel_writer~write_file( lo_excel ).
  ENDMETHOD.

  METHOD read_first_sheet.
    FIELD-SYMBOLS <lt_sheet> TYPE STANDARD TABLE.

    DATA(lv_workbook) = upload( iv_file ).
    DATA(lo_excel) = open( iv_file     = iv_file
                          iv_workbook = lv_workbook ).

    lo_excel->if_fdt_doc_spreadsheet~get_worksheet_names(
      IMPORTING worksheet_names = DATA(lt_names) ).

    IF lt_names IS INITIAL.
      RAISE EXCEPTION TYPE lcx_error
        EXPORTING iv_text = |{ iv_file } has no worksheet|.
    ENDIF.

    DATA(lv_sheet_name) = lt_names[ 1 ].
    DATA(lr_sheet) = lo_excel->if_fdt_doc_spreadsheet~get_itab_from_worksheet( lv_sheet_name ).
    IF lr_sheet IS NOT BOUND.
      RAISE EXCEPTION TYPE lcx_error
        EXPORTING iv_text = |Cannot read the first worksheet of { iv_file }|.
    ENDIF.

    ASSIGN lr_sheet->* TO <lt_sheet>.

    LOOP AT <lt_sheet> ASSIGNING FIELD-SYMBOL(<ls_line>).
      APPEND INITIAL LINE TO rs_sheet-rows ASSIGNING FIELD-SYMBOL(<lt_cells>).

      DO.
        ASSIGN COMPONENT sy-index OF STRUCTURE <ls_line> TO FIELD-SYMBOL(<lv_cell>).
        IF sy-subrc <> 0.
          EXIT.
        ENDIF.

        DATA(lv_cell) = condense( val  = CONV string( <lv_cell> )
                                  from = `` ).
        APPEND lv_cell TO <lt_cells>.
      ENDDO.
    ENDLOOP.

    rs_sheet-numeric_cells = numeric_cells( iv_workbook   = lv_workbook
                                            iv_sheet_name = lv_sheet_name ).
  ENDMETHOD.

  METHOD open.
    TRY.
        ro_excel = NEW #( document_name = iv_file
                          xdocument     = iv_workbook ).
      CATCH cx_fdt_excel_core.
        RAISE EXCEPTION TYPE lcx_error
          EXPORTING iv_text = |{ iv_file } is not an Excel workbook (.xlsx)|.
    ENDTRY.
  ENDMETHOD.

  METHOD read_zip_xml.
    DATA lv_xml TYPE xstring.

    io_zip->get(
      EXPORTING
        name    = iv_part_name
      IMPORTING
        content = lv_xml
      EXCEPTIONS
        OTHERS  = 1 ).

    IF sy-subrc <> 0.
      RETURN.
    ENDIF.

    DATA(lo_ixml) = cl_ixml=>create( ).
    DATA(lo_stream_factory) = lo_ixml->create_stream_factory( ).
    DATA(lo_document) = lo_ixml->create_document( ).
    DATA(lo_parser) = lo_ixml->create_parser(
      stream_factory = lo_stream_factory
      istream        = lo_stream_factory->create_istream_xstring( string = lv_xml )
      document       = lo_document ).

    IF lo_parser->parse( ) = 0.
      ro_document = lo_document.
    ENDIF.
  ENDMETHOD.

  METHOD sheet_part_name.
    CONSTANTS lc_relation_namespace TYPE string VALUE
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships'.

    DATA(lo_workbook) = read_zip_xml( io_zip       = io_zip
                                     iv_part_name = 'xl/workbook.xml' ).
    DATA(lo_relations) = read_zip_xml( io_zip       = io_zip
                                      iv_part_name = 'xl/_rels/workbook.xml.rels' ).

    IF lo_workbook IS NOT BOUND OR lo_relations IS NOT BOUND.
      RETURN.
    ENDIF.

    DATA lv_sheet_id TYPE string.
    DATA(lo_sheets) = lo_workbook->get_elements_by_tag_name_ns( name = 'sheet'
                                                               uri  = c_spreadsheet_ns ).
    DATA(lo_sheet_iterator) = lo_sheets->create_iterator( ).

    DO.
      DATA(lo_sheet) = CAST if_ixml_element( lo_sheet_iterator->get_next( ) ).
      IF lo_sheet IS NOT BOUND.
        RETURN.
      ENDIF.
      IF lo_sheet->get_attribute_ns( name = 'name' ) = iv_sheet_name.
        lv_sheet_id = lo_sheet->get_attribute_ns( name = 'id' uri = lc_relation_namespace ).
        EXIT.
      ENDIF.
    ENDDO.

    IF lv_sheet_id IS INITIAL.
      RETURN.
    ENDIF.

    DATA(lo_parts) = lo_relations->get_elements_by_tag_name_ns( name = 'Relationship'
                                                               uri  = c_package_rels_ns ).
    DATA(lo_part_iterator) = lo_parts->create_iterator( ).

    DO.
      DATA(lo_part) = CAST if_ixml_element( lo_part_iterator->get_next( ) ).
      IF lo_part IS NOT BOUND.
        RETURN.
      ENDIF.
      IF lo_part->get_attribute_ns( name = 'Id' ) = lv_sheet_id.
        DATA(lv_target) = lo_part->get_attribute_ns( name = 'Target' ).
        IF lv_target IS NOT INITIAL.
          rv_part_name = COND #( WHEN lv_target(1) = '/' THEN lv_target+1
                                 ELSE |xl/{ lv_target }| ).
        ENDIF.
        RETURN.
      ENDIF.
    ENDDO.
  ENDMETHOD.

  METHOD numeric_cells.
    CONSTANTS lc_columns TYPE string VALUE 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'.

    DATA: lv_column_letters TYPE string,
          lv_row_digits     TYPE string.

    DATA(lo_zip) = NEW cl_abap_zip( ).
    lo_zip->load( EXPORTING zip = iv_workbook EXCEPTIONS OTHERS = 1 ).
    IF sy-subrc <> 0.
      RETURN.
    ENDIF.

    DATA(lv_part_name) = sheet_part_name( io_zip        = lo_zip
                                         iv_sheet_name = iv_sheet_name ).
    IF lv_part_name IS INITIAL.
      RETURN.
    ENDIF.

    DATA(lo_document) = read_zip_xml( io_zip       = lo_zip
                                     iv_part_name = lv_part_name ).
    IF lo_document IS NOT BOUND.
      RETURN.
    ENDIF.

    DATA(lo_cells) = lo_document->get_elements_by_tag_name_ns( name = 'c'
                                                              uri  = c_spreadsheet_ns ).
    DATA(lo_iterator) = lo_cells->create_iterator( ).

    DO.
      DATA(lo_cell) = CAST if_ixml_element( lo_iterator->get_next( ) ).
      IF lo_cell IS NOT BOUND.
        EXIT.
      ENDIF.

      DATA(lv_type) = lo_cell->get_attribute_ns( name = 't' ).
      IF lv_type IS NOT INITIAL AND lv_type <> 'n'.
        CONTINUE.
      ENDIF.

      DATA(lv_address) = lo_cell->get_attribute_ns( name = 'r' ).
      FIND PCRE '^([A-Z]{1,3})([1-9][0-9]{0,6})$' IN lv_address
        SUBMATCHES lv_column_letters lv_row_digits.
      IF sy-subrc <> 0.
        CONTINUE.
      ENDIF.

      DATA(lo_values) = lo_cell->get_elements_by_tag_name_ns( name = 'v'
                                                             uri  = c_spreadsheet_ns ).
      DATA(lo_value) = CAST if_ixml_element( lo_values->get_item( 0 ) ).
      IF lo_value IS NOT BOUND.
        CONTINUE.
      ENDIF.

      DATA(lv_column_number) = 0.
      DO strlen( lv_column_letters ) TIMES.
        DATA(lv_offset) = sy-index - 1.
        lv_column_number = lv_column_number * 26
                         + find( val = lc_columns sub = lv_column_letters+lv_offset(1) ) + 1.
      ENDDO.

      DATA(ls_numeric) = VALUE ty_numeric_cell( row_number    = CONV i( lv_row_digits )
                                                column_number = lv_column_number
                                                value         = lo_value->get_content_as_string( ) ).
      INSERT ls_numeric INTO TABLE rt_cells.
    ENDDO.
  ENDMETHOD.

  METHOD upload.
    DATA: lt_binary TYPE solix_tab,
          lv_size   TYPE i.

    cl_gui_frontend_services=>gui_upload(
      EXPORTING
        filename   = iv_file
        filetype   = 'BIN'
      IMPORTING
        filelength = lv_size
      CHANGING
        data_tab   = lt_binary
      EXCEPTIONS
        OTHERS     = 1 ).

    IF sy-subrc <> 0.
      RAISE EXCEPTION TYPE lcx_error
        EXPORTING iv_text = |Cannot read file { iv_file }|.
    ENDIF.

    rv_xstring = cl_bcs_convert=>solix_to_xstring( it_solix = lt_binary
                                                   iv_size  = lv_size ).
  ENDMETHOD.

ENDCLASS.

*&---------------------------------------------------------------------*
*& Batch classification (class type 023)
*&---------------------------------------------------------------------*
CLASS lcl_batch_char IMPLEMENTATION.

  METHOD batch_class.
    DATA: lv_objek      TYPE inob-objek,
          lv_kssk_objek TYPE kssk-objek.

    READ TABLE mt_class_cache INTO DATA(ls_cache) WITH TABLE KEY matnr = iv_matnr.
    IF sy-subrc = 0.
      rv_class = ls_cache-class.
      RETURN.
    ENDIF.

    lv_objek = iv_matnr.

    SELECT SINGLE cuobj
      FROM inob
      WHERE klart = @c_klart
        AND obtab = 'MARA'
        AND objek = @lv_objek
      INTO @DATA(lv_cuobj).

    IF sy-subrc = 0.
      lv_kssk_objek = lv_cuobj.

      SELECT SINGLE klah~class
        FROM kssk
        INNER JOIN klah ON klah~clint = kssk~clint
        WHERE kssk~objek = @lv_kssk_objek
          AND kssk~mafid = 'O'
          AND kssk~klart = @c_klart
        INTO @rv_class.
    ENDIF.

    INSERT VALUE #( matnr = iv_matnr
                    class = rv_class ) INTO TABLE mt_class_cache.
  ENDMETHOD.

  METHOD characteristic_list.
    DATA lt_class TYPE RANGE OF klasse_d.

    IF iv_class IS NOT INITIAL.
      lt_class = VALUE #( ( sign = 'I' option = 'EQ' low = iv_class ) ).
    ENDIF.

    SELECT DISTINCT cabn~atnam, cabnt~atbez
      FROM klah
      INNER JOIN ksml ON ksml~clint = klah~clint
      INNER JOIN cabn ON cabn~atinn = ksml~imerk
      LEFT OUTER JOIN cabnt ON  cabnt~atinn = cabn~atinn
                            AND cabnt~adzhl = cabn~adzhl
                            AND cabnt~spras = @c_text_lang
      WHERE klah~klart = @c_klart
        AND klah~class IN @lt_class
      ORDER BY cabn~atnam
      INTO TABLE @rt_list.
  ENDMETHOD.

  METHOD descriptions.
    DATA lt_atnam TYPE RANGE OF atnam.

    IF it_chars IS INITIAL.
      RETURN.
    ENDIF.

    lt_atnam = VALUE #( FOR lv_char IN it_chars
                        ( sign = 'I' option = 'EQ' low = lv_char ) ).

    SELECT cabn~atnam, cabnt~atbez
      FROM cabn
      INNER JOIN cabnt ON  cabnt~atinn = cabn~atinn
                       AND cabnt~adzhl = cabn~adzhl
      WHERE cabn~atnam  IN @lt_atnam
        AND cabnt~spras =  @c_text_lang
      INTO TABLE @rt_text.
  ENDMETHOD.

  METHOD class_chars.
    READ TABLE mt_char_cache INTO DATA(ls_cache) WITH TABLE KEY class = iv_class.
    IF sy-subrc = 0.
      rt_chars = ls_cache-chars.
      RETURN.
    ENDIF.

    SELECT DISTINCT cabn~atnam, cabn~atfor, cabn~atein
      FROM klah
      INNER JOIN ksml ON ksml~clint = klah~clint
      INNER JOIN cabn ON cabn~atinn = ksml~imerk
      WHERE klah~klart = @c_klart
        AND klah~class = @iv_class
      INTO TABLE @rt_chars.

    INSERT VALUE #( class = iv_class
                    chars = rt_chars ) INTO TABLE mt_char_cache.
  ENDMETHOD.

  METHOD preview.
    TRY.
        DATA(ls_prepared) = prepare_update( iv_matnr  = iv_matnr
                                            iv_charg  = iv_charg
                                            it_values = it_values
                                            iv_upload = abap_true ).
      CATCH lcx_error INTO DATA(lx_error).
        rs_result-status = lx_error->get_text( ).
        RETURN.
    ENDTRY.

    DATA(lt_chars) = class_chars( ls_prepared-class ).

    LOOP AT it_values INTO DATA(ls_input).
      DATA(lv_type) = VALUE atfor( lt_chars[ atnam = ls_input-charact ]-atfor OPTIONAL ).

      APPEND INITIAL LINE TO rs_result-preview_values ASSIGNING FIELD-SYMBOL(<lfs_value>).
      <lfs_value>-charact = ls_input-charact.
      <lfs_value>-current = current_value_text( is_values  = ls_prepared-current
                                                 iv_charact = ls_input-charact
                                                 iv_type    = lv_type ).
      <lfs_value>-excel   = ls_input-value.

      IF ls_input-value IS NOT INITIAL
        AND ( lv_type = 'NUM'
              OR ( ( lv_type = 'CHAR' OR lv_type IS INITIAL )
                   AND ls_input-excel_numeric = abap_true ) ).
        <lfs_value>-excel = excel_number_text( ls_input-value ).
      ENDIF.
    ENDLOOP.

    rs_result-ok     = abap_true.
    rs_result-status = 'Ready for update'.
  ENDMETHOD.

  METHOD prepare_update.
    DATA: lt_return              TYPE bapiret2_t,
          lv_vendor_batch_length TYPE i.

    rs_prepared-class = batch_class( iv_matnr ).
    IF rs_prepared-class IS INITIAL.
      RAISE EXCEPTION TYPE lcx_error
        EXPORTING iv_text = |Material { iv_matnr ALPHA = OUT } has no batch class (023)|.
    ENDIF.

    DATA(lv_factory) = SWITCH atnam( rs_prepared-class
      WHEN 'ZBATCH_Z10' THEN 'Z_BATCH_Z10_FACTORY'
      WHEN 'ZBATCH_Z20' THEN 'Z_BATCH_Z20_FACTORY'
      WHEN 'ZBATCH_Z30' THEN 'Z_BATCH_Z30_FACTORY'
      WHEN 'ZBATCH_Z40' THEN 'Z_BATCH_Z40_FACTORY'
      WHEN 'ZBATCH_Z50' THEN 'Z_BATCH_Z50_FACTORY'
      WHEN 'ZBATCH_Z60' THEN 'Z_BATCH_Z60_FACTORY'
      WHEN 'ZBATCH_Z80' THEN 'Z_BATCH_Z80_FACTORY' ).

    DATA(lt_input) = split_values( it_values ).
    DELETE lt_input WHERE value IS INITIAL.
    IF lt_input IS INITIAL.
      RAISE EXCEPTION TYPE lcx_error
        EXPORTING iv_text = 'No value to update'.
    ENDIF.

    rs_prepared-object_key    = iv_matnr.
    rs_prepared-object_key+40 = iv_charg.

    " ค่าปัจจุบันของ batch
    CALL FUNCTION 'BAPI_OBJCL_GETDETAIL'
      EXPORTING
        objecttable     = 'MCH1'
        classnum        = rs_prepared-class
        classtype       = c_klart
        objectkey_long  = rs_prepared-object_key
      TABLES
        allocvaluesnum  = rs_prepared-current-num
        allocvalueschar = rs_prepared-current-char
        allocvaluescurr = rs_prepared-current-curr
        return          = lt_return.

    IF iv_upload = abap_true.
      LOOP AT lt_return INTO DATA(ls_return) WHERE type = 'E' OR type = 'A' OR type = 'X'.
        RAISE EXCEPTION TYPE lcx_error
          EXPORTING iv_text = |Cannot read batch classification: { ls_return-message }|.
      ENDLOOP.
    ENDIF.

    " ใส่ค่าใหม่
    DATA(lt_chars) = class_chars( rs_prepared-class ).
    rs_prepared-proposed = rs_prepared-current.

    LOOP AT lt_input INTO DATA(ls_input).
      READ TABLE lt_chars INTO DATA(ls_char) WITH TABLE KEY atnam = ls_input-charact.
      IF sy-subrc <> 0.
        RAISE EXCEPTION TYPE lcx_error
          EXPORTING iv_text = |{ ls_input-charact } is not in class { rs_prepared-class }|.
      ENDIF.

      DATA(lv_value) = ls_input-value.
      IF iv_upload = abap_true AND ls_input-excel_numeric = abap_true AND ls_char-atfor = 'CHAR'.
        lv_value = excel_number_text( lv_value ).
      ENDIF.

      IF lv_factory IS NOT INITIAL AND ls_input-charact = lv_factory.
        rs_prepared-update_vendor_batch = abap_true.
        CLEAR rs_prepared-vendor_batch.

        IF to_upper( lv_value ) <> c_blank.
          DESCRIBE FIELD rs_prepared-vendor_batch LENGTH lv_vendor_batch_length IN CHARACTER MODE.
          IF strlen( lv_value ) > lv_vendor_batch_length.
            RAISE EXCEPTION TYPE lcx_error
              EXPORTING iv_text = |{ lv_factory } exceeds { lv_vendor_batch_length } characters for Vendor Batch|.
          ENDIF.
          rs_prepared-vendor_batch = lv_value.
        ENDIF.
        CONTINUE.
      ENDIF.

      rs_prepared-update_classification = abap_true.
      apply_value(
        EXPORTING
          is_char   = ls_char
          iv_value  = lv_value
          iv_upload = iv_upload
        CHANGING
          cs_values = rs_prepared-proposed ).
    ENDLOOP.
  ENDMETHOD.

  METHOD current_value_text.
    DATA lt_values TYPE string_table.

    LOOP AT is_values-char INTO DATA(ls_char) WHERE charact = iv_charact.
      DATA(lv_char) = COND string( WHEN ls_char-value_neutral_long IS NOT INITIAL
                                   THEN ls_char-value_neutral_long
                                   WHEN ls_char-value_char_long IS NOT INITIAL
                                   THEN ls_char-value_char_long
                                   ELSE ls_char-value_char ).
      APPEND lv_char TO lt_values.
    ENDLOOP.

    LOOP AT is_values-num INTO DATA(ls_num) WHERE charact = iv_charact.
      DATA(lv_number) = numeric_value_text( iv_from     = ls_num-value_from
                                            iv_to       = ls_num-value_to
                                            iv_relation = ls_num-value_relation
                                            iv_plain    = xsdbool( iv_type = 'NUM' ) ).
      APPEND lv_number TO lt_values.
    ENDLOOP.

    LOOP AT is_values-curr INTO DATA(ls_curr) WHERE charact = iv_charact.
      DATA(lv_amount) = numeric_value_text( iv_from     = ls_curr-value_from
                                            iv_to       = ls_curr-value_to
                                            iv_relation = ls_curr-value_relation ).
      APPEND lv_amount TO lt_values.
    ENDLOOP.

    rv_text = concat_lines_of( table = lt_values sep = `; ` ).
  ENDMETHOD.

  METHOD numeric_value_text.
    DATA(lv_from) = |{ CONV decfloat16( iv_from ) NUMBER = RAW }|.
    DATA(lv_to)   = |{ CONV decfloat16( iv_to ) NUMBER = RAW }|.

    IF iv_plain = abap_true.
      DATA(lv_from_display) = round( val  = CONV decfloat34( iv_from )
                                     prec = c_numeric_precision ).
      DATA(lv_to_display) = round( val  = CONV decfloat34( iv_to )
                                   prec = c_numeric_precision ).
      lv_from = |{ lv_from_display STYLE = SIMPLE }|.
      lv_to   = |{ lv_to_display STYLE = SIMPLE }|.
    ENDIF.

    " ATCOD ระบุว่ารวมค่าขอบของช่วงหรือไม่
    rv_text = SWITCH #( iv_relation
      WHEN '2' THEN |[{ lv_from }, { lv_to })|
      WHEN '3' THEN |[{ lv_from }, { lv_to }]|
      WHEN '4' THEN |({ lv_from }, { lv_to })|
      WHEN '5' THEN |({ lv_from }, { lv_to }]|
      WHEN '6' THEN |< { lv_from }|
      WHEN '7' THEN |<= { lv_from }|
      WHEN '8' THEN |> { lv_from }|
      WHEN '9' THEN |>= { lv_from }|
      ELSE lv_from ).
  ENDMETHOD.

  METHOD excel_number_text.
    SPLIT iv_value AT c_separator INTO TABLE DATA(lt_parts).

    LOOP AT lt_parts ASSIGNING FIELD-SYMBOL(<lv_part>).
      IF <lv_part> IS INITIAL OR to_upper( condense( <lv_part> ) ) = c_blank.
        CONTINUE.
      ENDIF.

      TRY.
          DATA(lv_number) = CONV decfloat34( <lv_part> ).
          DATA(lv_rounded) = round( val = lv_number prec = c_numeric_precision ).

          " ลดทศนิยมเฉพาะเมื่อยังได้ค่า FLTP เดิม
          IF CONV f( lv_number ) = CONV f( lv_rounded ).
            lv_number = lv_rounded.
          ENDIF.

          <lv_part> = |{ lv_number STYLE = SIMPLE }|.
        CATCH cx_sy_conversion_error cx_sy_arithmetic_error.
          CONTINUE.
      ENDTRY.
    ENDLOOP.

    rv_text = concat_lines_of( table = lt_parts sep = c_separator ).
  ENDMETHOD.

  METHOD update.
    DATA: lt_return        TYPE bapiret2_t,
          ls_commit        TYPE bapiret2,
          lv_update_failed TYPE abap_bool,
          lv_transaction   TYPE arfctid.

    TRY.
        DATA(ls_prepared) = prepare_update( iv_matnr  = iv_matnr
                                            iv_charg  = iv_charg
                                            it_values = it_values
                                            iv_upload = iv_upload ).
      CATCH lcx_error INTO DATA(lx_error).
        rs_result-status = lx_error->get_text( ).
        RETURN.
    ENDTRY.

    IF ls_prepared-update_vendor_batch = abap_true.
      " คุม commit ของ Batch Master และ Classification ร่วมกัน
      CALL FUNCTION 'TRANSACTION_BEGIN'
        IMPORTING
          transaction_id = lv_transaction.
      IF lv_transaction IS INITIAL.
        rs_result-status = 'Cannot start the Vendor Batch update transaction'.
        RETURN.
      ENDIF.
    ENDIF.

    " บันทึก
    IF ls_prepared-update_classification = abap_true.
      CALL FUNCTION 'BAPI_OBJCL_CHANGE'
        EXPORTING
          objecttable        = 'MCH1'
          classnum           = ls_prepared-class
          classtype          = c_klart
          objectkey_long     = ls_prepared-object_key
        TABLES
          allocvaluesnumnew  = ls_prepared-proposed-num
          allocvaluescharnew = ls_prepared-proposed-char
          allocvaluescurrnew = ls_prepared-proposed-curr
          return             = lt_return.
    ENDIF.

    LOOP AT lt_return INTO DATA(ls_return) WHERE type = 'E' OR type = 'A' OR type = 'X'.
      IF ls_return-type = 'X' AND iv_upload = abap_false AND ls_prepared-update_vendor_batch = abap_false.
        CONTINUE.
      ENDIF.

      lv_update_failed = abap_true.

      IF iv_upload = abap_true
        AND ( ls_return-message IS INITIAL
              OR ( ls_return-id = 'CL' AND ( ls_return-number = '117' OR ls_return-number = '769' ) ) ).
        CONTINUE.
      ENDIF.

      rs_result-status = ls_return-message.
      IF iv_upload = abap_true AND ls_return-id IS NOT INITIAL.
        rs_result-status = |{ ls_return-message } ({ ls_return-id } { ls_return-number })|.
      ENDIF.
      EXIT.
    ENDLOOP.

    IF lv_update_failed = abap_true.
      IF iv_upload = abap_true AND rs_result-status IS INITIAL.
        rs_result-status = 'Batch classification update failed'.
      ENDIF.
      IF ls_prepared-update_vendor_batch = abap_true.
        CALL FUNCTION 'TRANSACTION_ABORT'
          EXPORTING
            transaction_id = lv_transaction.
      ELSE.
        CALL FUNCTION 'BAPI_TRANSACTION_ROLLBACK'.
      ENDIF.
      RETURN.
    ENDIF.

    IF ls_prepared-update_vendor_batch = abap_true.
      DATA(ls_attributes)  = VALUE bapibatchatt( vendrbatch = ls_prepared-vendor_batch ).
      DATA(ls_attributesx) = VALUE bapibatchattx( vendrbatch = abap_true ).
      CLEAR lt_return.

      CALL FUNCTION 'BAPI_BATCH_CHANGE'
        EXPORTING
          material_long    = iv_matnr
          batch            = iv_charg
          batchattributes  = ls_attributes
          batchattributesx = ls_attributesx
        TABLES
          return           = lt_return.

      LOOP AT lt_return INTO ls_return WHERE type = 'E' OR type = 'A' OR type = 'X'.
        rs_result-status = |Vendor Batch update failed ({ ls_return-id } { ls_return-number }) { ls_return-message }|.
        CALL FUNCTION 'TRANSACTION_ABORT'
          EXPORTING
            transaction_id = lv_transaction.
        RETURN.
      ENDLOOP.
    ENDIF.

    CALL FUNCTION 'BAPI_TRANSACTION_COMMIT'
      EXPORTING
        wait   = abap_true
      IMPORTING
        return = ls_commit.

    IF ( iv_upload = abap_true OR ls_prepared-update_vendor_batch = abap_true )
      AND ls_commit-type CA 'EAX' AND ls_commit-type IS NOT INITIAL.
      rs_result-status = |Commit failed: { ls_commit-message }|.
      RETURN.
    ENDIF.

    rs_result = VALUE #( ok     = abap_true
                         status = 'Update batch classification completed' ).
    IF ls_prepared-update_vendor_batch = abap_true.
      rs_result-status = 'Update Vendor Batch completed'.
      IF ls_prepared-update_classification = abap_true.
        rs_result-status = 'Update batch classification and Vendor Batch completed'.
      ENDIF.
    ENDIF.
  ENDMETHOD.

  METHOD split_values.
    LOOP AT it_values INTO DATA(ls_value).
      IF ls_value-value NS c_separator.
        APPEND ls_value TO rt_values.
        CONTINUE.
      ENDIF.

      SPLIT ls_value-value AT c_separator INTO TABLE DATA(lt_parts).

      LOOP AT lt_parts INTO DATA(lv_part).
        APPEND VALUE #( charact = ls_value-charact
                        value   = condense( lv_part ) ) TO rt_values.
      ENDLOOP.
    ENDLOOP.
  ENDMETHOD.

  METHOD apply_value.
    IF to_upper( iv_value ) = c_blank.
      DELETE cs_values-char WHERE charact = is_char-atnam.
      DELETE cs_values-num  WHERE charact = is_char-atnam.
      DELETE cs_values-curr WHERE charact = is_char-atnam.
      RETURN.
    ENDIF.

    CASE is_char-atfor.
      WHEN 'CHAR' OR space.
        set_char_value( EXPORTING is_char  = is_char
                                  iv_value = iv_value
                        CHANGING  ct_char  = cs_values-char ).

      WHEN 'CURR'.
        DATA(lv_amount) = to_number( is_char  = is_char
                                     iv_value = iv_value ).

        READ TABLE cs_values-curr ASSIGNING FIELD-SYMBOL(<lfs_curr>)
          WITH KEY charact = is_char-atnam.
        IF sy-subrc <> 0 OR is_char-atein IS INITIAL.
          APPEND INITIAL LINE TO cs_values-curr ASSIGNING <lfs_curr>.
          <lfs_curr>-charact = is_char-atnam.
        ENDIF.

        IF iv_upload = abap_true AND <lfs_curr>-value_relation IS INITIAL.
          <lfs_curr>-value_relation = c_relation_equal.
        ENDIF.

        <lfs_curr>-value_from = lv_amount.

      WHEN OTHERS.
        DATA(lv_number) = to_number( is_char  = is_char
                                     iv_value = iv_value ).

        READ TABLE cs_values-num ASSIGNING FIELD-SYMBOL(<lfs_num>)
          WITH KEY charact = is_char-atnam.
        IF sy-subrc <> 0 OR is_char-atein IS INITIAL.
          APPEND INITIAL LINE TO cs_values-num ASSIGNING <lfs_num>.
          <lfs_num>-charact = is_char-atnam.
        ENDIF.

        IF iv_upload = abap_true AND <lfs_num>-value_relation IS INITIAL.
          <lfs_num>-value_relation = c_relation_equal.
        ENDIF.

        <lfs_num>-value_from = lv_number.
    ENDCASE.
  ENDMETHOD.

  METHOD set_char_value.
    READ TABLE ct_char ASSIGNING FIELD-SYMBOL(<ls_char>)
      WITH KEY charact = is_char-atnam.

    " single value ทับของเดิม, multiple value เพิ่มต่อท้าย
    IF sy-subrc <> 0 OR is_char-atein IS INITIAL.
      IF line_exists( ct_char[ charact            = is_char-atnam
                               value_neutral_long = iv_value ] ).
        RETURN.
      ENDIF.

      APPEND VALUE #( charact = is_char-atnam ) TO ct_char ASSIGNING <ls_char>.
    ENDIF.

    <ls_char>-value_char         = iv_value.
    <ls_char>-value_neutral      = iv_value.
    <ls_char>-value_char_long    = iv_value.
    <ls_char>-value_neutral_long = iv_value.
  ENDMETHOD.

  METHOD to_number.
    DATA(lv_text) = condense( iv_value ).

    IF is_char-atfor = 'DATE'.
      lv_text = to_date_text( lv_text ).
    ENDIF.

    TRY.
        rv_value = lv_text.
      CATCH cx_sy_conversion_error.
        RAISE EXCEPTION TYPE lcx_error
          EXPORTING iv_text = |{ is_char-atnam }: { iv_value } is not a valid value|.
    ENDTRY.
  ENDMETHOD.

  METHOD to_date_text.
    DATA lv_date TYPE d.

    " Excel ส่งวันที่มาเป็นเลข serial
    IF matches( val = iv_text pcre = `\d{1,5}` ).
      lv_date = CONV d( '18991230' ) + CONV i( iv_text ).
      rv_text = lv_date.

    ELSEIF matches( val = iv_text pcre = `\d{2}\.\d{2}\.\d{4}` ).
      rv_text = substring( val = iv_text off = 6 len = 4 )
             && substring( val = iv_text off = 3 len = 2 )
             && substring( val = iv_text off = 0 len = 2 ).

    ELSE.
      rv_text = iv_text.
    ENDIF.
  ENDMETHOD.

ENDCLASS.

*&---------------------------------------------------------------------*
*& Selection screen events
*&---------------------------------------------------------------------*
CLASS lcl_screen IMPLEMENTATION.

  METHOD init.
    b_clr1 = b_clr2 = b_clr3 = b_clr4 = b_clr5 = icon_cancel.
  ENDMETHOD.

  METHOD pbo.
    LOOP AT SCREEN INTO DATA(ls_screen).
      IF ( ls_screen-group1 = 'SCR' AND r_xls = abap_true )
      OR ( ls_screen-group1 = 'XLS' AND r_scr = abap_true ).
        ls_screen-active = 0.
        MODIFY SCREEN FROM ls_screen.
      ENDIF.
    ENDLOOP.
  ENDMETHOD.

  METHOD pai.
    CASE sscrfields-ucomm.
      WHEN 'CLR1'.
        CLEAR: p_atn1, p_val1.
      WHEN 'CLR2'.
        CLEAR: p_atn2, p_val2.
      WHEN 'CLR3'.
        CLEAR: p_atn3, p_val3.
      WHEN 'CLR4'.
        CLEAR: p_atn4, p_val4.
      WHEN 'CLR5'.
        CLEAR: p_atn5, p_val5.
      WHEN 'ZTPL'.
        IF r_xls = abap_true.
          TRY.
              lcl_workbook=>download_template( ).
            CATCH lcx_error INTO DATA(lx_error).
              MESSAGE lx_error TYPE 'S' DISPLAY LIKE 'E'.
          ENDTRY.
        ENDIF.
      WHEN 'ONLI'.
        check_input( ).
    ENDCASE.
  ENDMETHOD.

  METHOD f4_file.
    DATA: lt_files TYPE filetable,
          lv_rc    TYPE i.

    cl_gui_frontend_services=>file_open_dialog(
      EXPORTING
        window_title = 'Select an Excel workbook'
        file_filter  = 'Excel Workbook (*.xlsx)|*.xlsx'
      CHANGING
        file_table   = lt_files
        rc           = lv_rc
      EXCEPTIONS
        OTHERS       = 1 ).

    IF sy-subrc <> 0 OR lv_rc < 1.
      RETURN.
    ENDIF.

    p_file = lt_files[ 1 ]-filename.
  ENDMETHOD.

  METHOD f4_characteristic.
    DATA lv_class TYPE klasse_d.

    DATA(lo_classif) = NEW lcl_batch_char( ).

    " กรองตาม batch class ของ material
    DATA(lv_matnr) = lcl_app=>to_matnr( read_screen_field( 'P_MATNR' ) ).
    IF lv_matnr IS NOT INITIAL.
      lv_class = lo_classif->batch_class( lv_matnr ).
    ENDIF.

    DATA(lt_list)  = lo_classif->characteristic_list( lv_class ).
    DATA(lv_repid) = sy-repid.

    CALL FUNCTION 'F4IF_INT_TABLE_VALUE_REQUEST'
      EXPORTING
        retfield    = 'ATNAM'
        dynpprog    = lv_repid
        dynpnr      = sy-dynnr
        dynprofield = iv_field
        value_org   = 'S'
      TABLES
        value_tab   = lt_list
      EXCEPTIONS
        OTHERS      = 1.
  ENDMETHOD.

  METHOD char_values.
    rt_values = VALUE #( ( charact = p_atn1  value = p_val1 )
                         ( charact = p_atn2  value = p_val2 )
                         ( charact = p_atn3  value = p_val3 )
                         ( charact = p_atn4  value = p_val4 )
                         ( charact = p_atn5  value = p_val5 ) ).

    DELETE rt_values WHERE charact IS INITIAL.
  ENDMETHOD.

  METHOD check_input.
    DATA lv_message TYPE string.

    IF r_xls = abap_true.
      IF p_file IS INITIAL.
        MESSAGE 'Enter the file name' TYPE 'E'.
      ENDIF.
      RETURN.
    ENDIF.

    IF p_matnr IS INITIAL
    OR p_werks IS INITIAL
    OR s_charg[] IS INITIAL.
      MESSAGE 'Enter material, plant and batch' TYPE 'E'.
    ENDIF.

    DATA(lt_values) = char_values( ).
    IF lt_values IS INITIAL.
      MESSAGE 'Enter at least one characteristic' TYPE 'E'.
    ENDIF.

    LOOP AT lt_values INTO DATA(ls_value) WHERE value IS INITIAL.
      lv_message = |Enter a value for { ls_value-charact } (BLANK clears it)|.
      MESSAGE lv_message TYPE 'E'.
    ENDLOOP.
  ENDMETHOD.

  METHOD read_screen_field.
    DATA lt_fields TYPE STANDARD TABLE OF dynpread WITH EMPTY KEY.

    DATA(lv_repid) = sy-repid.
    lt_fields = VALUE #( ( fieldname = iv_field ) ).

    CALL FUNCTION 'DYNP_VALUES_READ'
      EXPORTING
        dyname     = lv_repid
        dynumb     = sy-dynnr
      TABLES
        dynpfields = lt_fields
      EXCEPTIONS
        OTHERS     = 1.

    IF sy-subrc = 0.
      rv_value = VALUE #( lt_fields[ 1 ]-fieldvalue OPTIONAL ).
    ENDIF.
  ENDMETHOD.

ENDCLASS.

*&---------------------------------------------------------------------*
*& Main flow: collect rows, update, show result
*&---------------------------------------------------------------------*
CLASS lcl_app IMPLEMENTATION.

  METHOD run.
    TRY.
        IF r_xls = abap_true.
          read_excel( ).
        ELSE.
          read_screen( ).
        ENDIF.
      CATCH lcx_error INTO DATA(lx_error).
        MESSAGE lx_error TYPE 'S' DISPLAY LIKE 'E'.
        RETURN.
    ENDTRY.

    IF mt_rows IS INITIAL.
      MESSAGE 'No data for updating' TYPE 'S' DISPLAY LIKE 'E'.
      RETURN.
    ENDIF.

    IF check_plant_authority( ) = abap_false.
      RETURN.
    ENDIF.

    IF r_xls = abap_true.
      preview_batches( ).
      sscrfields-functxt_01 = TEXT-b05.
      CALL SELECTION-SCREEN 0100.
      CLEAR sscrfields-functxt_01.

      IF mv_update_requested = abap_true.
        update_batches( iv_upload = abap_true ).
        show_result( ).
      ENDIF.

      RETURN.
    ENDIF.

    update_batches( ).
    show_result( ).
  ENDMETHOD.

  METHOD preview_pbo.
    DATA lt_exclude TYPE STANDARD TABLE OF sy-ucomm WITH EMPTY KEY.

    IF mo_preview_dock IS NOT BOUND.
      TRY.
          display_preview( ).
        CATCH cx_salv_msg cx_salv_not_found lcx_error INTO DATA(lx_error).
          CLEAR mo_preview_alv.
          MESSAGE lx_error TYPE 'S' DISPLAY LIKE 'E'.
      ENDTRY.
    ENDIF.

    lt_exclude = VALUE #( ( 'ONLI' ) ( 'CRET' ) ( 'WB_EXEC' )
                          ( 'SJOB' ) ( 'PRIN' ) ( 'SPOS' ) ( 'GET' ) ).

    IF mv_has_ready_rows = abap_false OR mo_preview_alv IS NOT BOUND.
      APPEND 'FC01' TO lt_exclude.
    ENDIF.

    CALL FUNCTION 'RS_SET_SELSCREEN_STATUS'
      EXPORTING
        p_status  = sy-pfkey
      TABLES
        p_exclude = lt_exclude.
  ENDMETHOD.

  METHOD display_preview.
    FIELD-SYMBOLS <lt_output> TYPE STANDARD TABLE.

    CREATE OBJECT mo_preview_dock
      EXPORTING
        repid    = sy-repid
        dynnr    = sy-dynnr
        side     = cl_gui_docking_container=>dock_at_top
        ratio    = 85
        lifetime = cl_gui_control=>lifetime_dynpro
      EXCEPTIONS
        OTHERS   = 1.

    IF sy-subrc <> 0.
      RAISE EXCEPTION TYPE lcx_error
        EXPORTING iv_text = 'Cannot open the Excel preview'.
    ENDIF.

    mr_preview_output = build_output_table( iv_preview = abap_true ).
    ASSIGN mr_preview_output->* TO <lt_output>.

    cl_salv_table=>factory(
      EXPORTING
        r_container  = mo_preview_dock
      IMPORTING
        r_salv_table = mo_preview_alv
      CHANGING
        t_table      = <lt_output> ).

    mo_preview_alv->get_functions( )->set_all( ).
    mo_preview_alv->get_display_settings( )->set_striped_pattern( abap_true ).
    set_column_texts( io_alv     = mo_preview_alv
                      iv_preview = abap_true ).
    mo_preview_alv->display( ).

    cl_gui_cfw=>flush( EXCEPTIONS OTHERS = 1 ).
    IF sy-subrc <> 0.
      RAISE EXCEPTION TYPE lcx_error
        EXPORTING iv_text = 'Cannot display the Excel preview'.
    ENDIF.
  ENDMETHOD.

  METHOD preview_pai.
    IF sscrfields-ucomm = 'FC01' AND mv_has_ready_rows = abap_true AND mo_preview_alv IS BOUND.
      mv_update_requested = abap_true.
      CLEAR sscrfields-ucomm.
      LEAVE TO SCREEN 0.
    ENDIF.
  ENDMETHOD.

  METHOD to_matnr.
    DATA(lv_input) = to_upper( condense( iv_text ) ).

    CALL FUNCTION 'CONVERSION_EXIT_MATN1_INPUT'
      EXPORTING
        input        = lv_input
      IMPORTING
        output       = rv_matnr
      EXCEPTIONS
        length_error = 1
        OTHERS       = 2.

    IF sy-subrc <> 0.
      CLEAR rv_matnr.
    ENDIF.
  ENDMETHOD.

  METHOD read_excel.
    TYPES: BEGIN OF ty_column,
             index   TYPE i,
             charact TYPE atnam,
           END OF ty_column.

    DATA lt_columns TYPE STANDARD TABLE OF ty_column WITH EMPTY KEY.

    DATA(ls_sheet) = lcl_workbook=>read_first_sheet( CONV #( p_file ) ).
    DATA(lt_sheet) = ls_sheet-rows.
    DATA(lv_header_row) = 1.
    DATA(lv_material_col) = 1.

    DATA(lt_marked_header) = VALUE string_table( lt_sheet[ 2 ] OPTIONAL ).
    DATA(lv_marker) = VALUE string( lt_marked_header[ 1 ] OPTIONAL ).

    IF to_upper( lv_marker ) = '**HEADER'.
      DATA(lv_material_header) = VALUE string( lt_marked_header[ 2 ] OPTIONAL ).
      DATA(lv_plant_header)    = VALUE string( lt_marked_header[ 3 ] OPTIONAL ).
      DATA(lv_batch_header)    = VALUE string( lt_marked_header[ 4 ] OPTIONAL ).

      IF to_upper( lv_material_header ) <> 'MATNR'
        OR to_upper( lv_plant_header ) <> 'PLANT'
        OR ( to_upper( lv_batch_header ) <> 'BATCH NUM'
             AND to_upper( lv_batch_header ) <> 'BATCH' ).
        RAISE EXCEPTION TYPE lcx_error
          EXPORTING iv_text = 'Row 2 must contain MATNR, PLANT and BATCH NUM in columns B to D'.
      ENDIF.

      lv_header_row   = 2.
      lv_material_col = 2.
    ENDIF.

    DATA(lv_plant_col) = lv_material_col + 1.
    DATA(lv_batch_col) = lv_material_col + 2.
    DATA(lv_char_col)  = lv_material_col + 3.
    DATA(lv_data_row)  = lv_header_row + 1.
    DATA(lt_header)   = VALUE string_table( lt_sheet[ lv_header_row ] OPTIONAL ).

    " หัวคอลัมน์ Characteristic
    LOOP AT lt_header INTO DATA(lv_header) FROM lv_char_col.
      IF lv_header IS NOT INITIAL.
        DATA(lv_input_col) = sy-tabix.
        APPEND INITIAL LINE TO lt_columns ASSIGNING FIELD-SYMBOL(<lfs_column>).
        <lfs_column>-index   = lv_input_col.
        <lfs_column>-charact = to_upper( lv_header ).
      ENDIF.
    ENDLOOP.

    IF lt_columns IS INITIAL.
      RAISE EXCEPTION TYPE lcx_error
        EXPORTING iv_text = |Row { lv_header_row } of the worksheet has no characteristic column|.
    ENDIF.

    mt_chars = VALUE #( FOR ls_col IN lt_columns ( ls_col-charact ) ).

    " ข้อมูล Batch
    LOOP AT lt_sheet INTO DATA(lt_cells) FROM lv_data_row.
      DATA(lv_row_number) = sy-tabix.
      DATA(lv_matnr) = VALUE string( lt_cells[ lv_material_col ] OPTIONAL ).
      DATA(lv_plant) = VALUE string( lt_cells[ lv_plant_col ] OPTIONAL ).
      DATA(lv_batch) = VALUE string( lt_cells[ lv_batch_col ] OPTIONAL ).

      IF lv_matnr IS INITIAL AND lv_plant IS INITIAL AND lv_batch IS INITIAL.
        CONTINUE.
      ENDIF.

      APPEND INITIAL LINE TO mt_rows ASSIGNING FIELD-SYMBOL(<ls_row>).

      <ls_row>-matnr = to_matnr( lv_matnr ).
      alpha_in( EXPORTING iv_text  = to_upper( lv_plant )
                IMPORTING ev_value = <ls_row>-werks ).
      alpha_in( EXPORTING iv_text  = to_upper( lv_batch )
                IMPORTING ev_value = <ls_row>-charg ).

      LOOP AT lt_columns INTO DATA(ls_column).
        APPEND INITIAL LINE TO <ls_row>-values ASSIGNING FIELD-SYMBOL(<lfs_value>).
        <lfs_value>-charact = ls_column-charact.
        <lfs_value>-value   = VALUE #( lt_cells[ ls_column-index ] OPTIONAL ).

        READ TABLE ls_sheet-numeric_cells ASSIGNING FIELD-SYMBOL(<lfs_numeric_cell>)
          WITH TABLE KEY row_number    = lv_row_number
                         column_number = ls_column-index.
        <lfs_value>-excel_numeric = xsdbool( sy-subrc = 0
                                           AND <lfs_numeric_cell>-value = <lfs_value>-value ).
      ENDLOOP.
    ENDLOOP.
  ENDMETHOD.

  METHOD read_screen.
    DATA(lt_values) = lcl_screen=>char_values( ).

    mt_chars = VALUE #( FOR ls_value IN lt_values ( ls_value-charact ) ).

    SELECT charg
      FROM mcha
      WHERE matnr = @p_matnr
        AND werks = @p_werks
        AND charg IN @s_charg
      ORDER BY charg
      INTO TABLE @DATA(lt_batch).

    IF lt_batch IS INITIAL.
      RAISE EXCEPTION TYPE lcx_error
        EXPORTING iv_text = 'No batch found for the selection'.
    ENDIF.

    mt_rows = VALUE #( FOR ls_batch IN lt_batch
                       ( matnr  = p_matnr
                         werks  = p_werks
                         charg  = ls_batch-charg
                         values = lt_values ) ).
  ENDMETHOD.

  METHOD check_plant_authority.
    DATA lt_plant TYPE SORTED TABLE OF werks_d WITH UNIQUE KEY table_line.

    LOOP AT mt_rows INTO DATA(ls_row).
      INSERT ls_row-werks INTO TABLE lt_plant.
    ENDLOOP.

    LOOP AT lt_plant INTO DATA(lv_werks).
      AUTHORITY-CHECK OBJECT 'M_MATE_WRK'
        ID 'WERKS' FIELD lv_werks
        ID 'ACTVT' FIELD '03'.

      IF sy-subrc <> 0.
        MESSAGE s855(m3) WITH lv_werks DISPLAY LIKE 'E'.
        RETURN.
      ENDIF.
    ENDLOOP.

    rv_ok = abap_true.
  ENDMETHOD.

  METHOD preview_batches.
    DATA(lo_classif) = NEW lcl_batch_char( ).

    LOOP AT mt_rows ASSIGNING FIELD-SYMBOL(<lfs_row>).
      DATA(ls_result) = lo_classif->preview( iv_matnr  = <lfs_row>-matnr
                                             iv_charg  = <lfs_row>-charg
                                             it_values = <lfs_row>-values ).

      <lfs_row>-preview_ready  = ls_result-ok.
      <lfs_row>-preview_values = ls_result-preview_values.
      <lfs_row>-icon           = COND #( WHEN ls_result-ok = abap_true
                                           THEN icon_yellow_light
                                           ELSE icon_red_light ).
      <lfs_row>-status         = ls_result-status.

      IF ls_result-ok = abap_true.
        mv_has_ready_rows = abap_true.
      ENDIF.
    ENDLOOP.
  ENDMETHOD.

  METHOD update_batches.
    DATA(lo_classif) = NEW lcl_batch_char( ).
    DATA(lv_total)   = lines( mt_rows ).

    LOOP AT mt_rows ASSIGNING FIELD-SYMBOL(<ls_row>).
      IF iv_upload = abap_true AND <ls_row>-preview_ready = abap_false.
        CONTINUE.
      ENDIF.

      cl_progress_indicator=>progress_indicate(
        i_text      = |Batch { <ls_row>-charg }|
        i_processed = sy-tabix
        i_total     = lv_total ).

      DATA(ls_result) = lo_classif->update( iv_matnr  = <ls_row>-matnr
                                            iv_charg  = <ls_row>-charg
                                            it_values = <ls_row>-values
                                            iv_upload = iv_upload ).

      <ls_row>-icon   = COND #( WHEN ls_result-ok = abap_true
                                THEN icon_green_light
                                ELSE icon_red_light ).
      <ls_row>-status = ls_result-status.
    ENDLOOP.
  ENDMETHOD.

  METHOD show_result.
    FIELD-SYMBOLS <lt_output> TYPE STANDARD TABLE.

    mr_result_output = build_output_table( ).
    ASSIGN mr_result_output->* TO <lt_output>.

    TRY.
        cl_salv_table=>factory( IMPORTING r_salv_table = DATA(lo_alv)
                                CHANGING  t_table      = <lt_output> ).

        lo_alv->get_functions( )->set_all( ).
        lo_alv->get_display_settings( )->set_striped_pattern( abap_true ).
        set_column_texts( lo_alv ).

        DATA(lo_batch) = CAST cl_salv_column_table( lo_alv->get_columns( )->get_column( 'CHARG' ) ).
        lo_batch->set_cell_type( if_salv_c_cell_type=>hotspot ).

        DATA(lo_events) = lo_alv->get_event( ).
        SET HANDLER open_batch_display FOR lo_events.
        lo_alv->display( ).

      CATCH cx_salv_msg cx_salv_not_found INTO DATA(lx_salv).
        MESSAGE lx_salv TYPE 'S' DISPLAY LIKE 'E'.
    ENDTRY.

    CLEAR mr_result_output.
  ENDMETHOD.

  METHOD open_batch_display.
    DATA ls_batch TYPE ty_batch_row.
    FIELD-SYMBOLS <lt_output> TYPE STANDARD TABLE.

    CHECK column = 'CHARG' AND row > 0 AND mr_result_output IS BOUND.

    ASSIGN mr_result_output->* TO <lt_output>.
    READ TABLE <lt_output> INDEX row ASSIGNING FIELD-SYMBOL(<lfs_output>).
    CHECK sy-subrc = 0.

    MOVE-CORRESPONDING <lfs_output> TO ls_batch.
    CHECK ls_batch-matnr IS NOT INITIAL AND ls_batch-charg IS NOT INITIAL.

    SET PARAMETER ID 'MAT' FIELD ls_batch-matnr.
    SET PARAMETER ID 'WRK' FIELD ls_batch-werks.
    SET PARAMETER ID 'CHA' FIELD ls_batch-charg.

    TRY.
        CALL TRANSACTION 'MSC3N' WITH AUTHORITY-CHECK AND SKIP FIRST SCREEN.
      CATCH cx_sy_authorization_error INTO DATA(lx_authorization).
        MESSAGE lx_authorization TYPE 'S' DISPLAY LIKE 'E'.
    ENDTRY.
  ENDMETHOD.

  METHOD build_output_table.
    FIELD-SYMBOLS <lt_output> TYPE STANDARD TABLE.

    DATA(lo_string) = cl_abap_elemdescr=>get_string( ).

    " คอลัมน์คงที่ + หนึ่งคอลัมน์ต่อ characteristic
    DATA(lt_comp) = VALUE cl_abap_structdescr=>component_table(
      ( name = 'ICON'  type = CAST #( cl_abap_typedescr=>describe_by_name( 'ICON_D' ) ) )
      ( name = 'MATNR' type = CAST #( cl_abap_typedescr=>describe_by_name( 'MATNR' ) ) )
      ( name = 'WERKS' type = CAST #( cl_abap_typedescr=>describe_by_name( 'WERKS_D' ) ) )
      ( name = 'CHARG' type = CAST #( cl_abap_typedescr=>describe_by_name( 'CHARG_D' ) ) ) ).

    DO lines( mt_chars ) TIMES.
      DATA(lv_index) = sy-index.
      IF iv_preview = abap_true.
        APPEND INITIAL LINE TO lt_comp ASSIGNING FIELD-SYMBOL(<lfs_current_column>).
        <lfs_current_column>-name = column_name( iv_index = lv_index iv_prefix = 'O' ).
        <lfs_current_column>-type = lo_string.
      ENDIF.

      APPEND INITIAL LINE TO lt_comp ASSIGNING FIELD-SYMBOL(<lfs_input_column>).
      <lfs_input_column>-name = column_name( lv_index ).
      <lfs_input_column>-type = lo_string.
    ENDDO.

    APPEND INITIAL LINE TO lt_comp ASSIGNING FIELD-SYMBOL(<lfs_status_column>).
    <lfs_status_column>-name = 'STATUS'.
    <lfs_status_column>-type = lo_string.

    DATA(lo_table) = cl_abap_tabledescr=>create( cl_abap_structdescr=>get( lt_comp ) ).
    CREATE DATA rr_table TYPE HANDLE lo_table.
    ASSIGN rr_table->* TO <lt_output>.

    LOOP AT mt_rows INTO DATA(ls_row).
      APPEND INITIAL LINE TO <lt_output> ASSIGNING FIELD-SYMBOL(<ls_output>).
      MOVE-CORRESPONDING ls_row TO <ls_output>.

      LOOP AT mt_chars INTO DATA(lv_char).
        lv_index = sy-tabix.
        DATA(lv_column) = column_name( lv_index ).
        ASSIGN COMPONENT lv_column OF STRUCTURE <ls_output> TO FIELD-SYMBOL(<lv_value>).
        <lv_value> = VALUE string( ls_row-values[ charact = lv_char ]-value OPTIONAL ).

        IF ls_row-preview_ready = abap_true.
          DATA(ls_preview) = VALUE ty_preview_value(
            ls_row-preview_values[ charact = lv_char ] OPTIONAL ).
          <lv_value> = ls_preview-excel.
        ENDIF.

        IF iv_preview = abap_true AND ls_row-preview_ready = abap_true.
          lv_column = column_name( iv_index = lv_index iv_prefix = 'O' ).
          ASSIGN COMPONENT lv_column OF STRUCTURE <ls_output> TO <lv_value>.
          <lv_value> = ls_preview-current.
        ENDIF.
      ENDLOOP.
    ENDLOOP.
  ENDMETHOD.

  METHOD set_column_texts.
    DATA(lo_columns) = io_alv->get_columns( ).
    lo_columns->set_optimize( ).

    DATA(lo_icon) = CAST cl_salv_column_table( lo_columns->get_column( 'ICON' ) ).
    lo_icon->set_icon( abap_true ).

    set_column_text( io_column = lo_columns->get_column( 'ICON' )
                     iv_text   = 'Type' ).
    set_column_text( io_column = lo_columns->get_column( 'STATUS' )
                     iv_text   = 'Message' ).

    DATA(lt_text) = NEW lcl_batch_char( )->descriptions( mt_chars ).

    LOOP AT mt_chars INTO DATA(lv_char).
      DATA(lv_index) = sy-tabix.
      DATA(lv_text)  = VALUE atbez( lt_text[ atnam = lv_char ]-atbez DEFAULT lv_char ).
      DATA(lv_input_text) = CONV string( lv_text ).

      IF iv_preview = abap_true.
        DATA(lv_current_column) = column_name( iv_index = lv_index iv_prefix = 'O' ).
        set_column_text( io_column = lo_columns->get_column( lv_current_column )
                         iv_text   = |Current { lv_text }| ).
        lv_input_text = |Excel { lv_text }|.
      ENDIF.

      DATA(lv_column) = column_name( lv_index ).
      set_column_text( io_column = lo_columns->get_column( lv_column )
                       iv_text   = lv_input_text ).
    ENDLOOP.
  ENDMETHOD.

  METHOD set_column_text.
    io_column->set_short_text( CONV #( iv_text ) ).
    io_column->set_medium_text( CONV #( iv_text ) ).
    io_column->set_long_text( CONV #( iv_text ) ).
  ENDMETHOD.

  METHOD column_name.
    rv_name = |{ iv_prefix }{ iv_index WIDTH = 3 ALIGN = RIGHT PAD = '0' }|.
  ENDMETHOD.

  METHOD alpha_in.
    CALL FUNCTION 'CONVERSION_EXIT_ALPHA_INPUT'
      EXPORTING
        input  = iv_text
      IMPORTING
        output = ev_value.
  ENDMETHOD.

ENDCLASS.
