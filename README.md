REPORT zelvr_ztable_get_data.

* ---------------------------------------------------------
* 1. CLASS DEFINITION (The Blueprint)
* ---------------------------------------------------------
CLASS lcl_table_migrator DEFINITION FINAL.
  PUBLIC SECTION.
    " The constructor accepts the file path and RFC destination
    METHODS constructor
      IMPORTING
        iv_file_path TYPE rlgrap-filename
        iv_rfc_dest  TYPE rfcdest.

    " The main method to start the whole process
    METHODS execute.

  PRIVATE SECTION.
    " Global class variables (Attributes)
    DATA mv_file_path  TYPE rlgrap-filename.
    DATA mt_table_list TYPE STANDARD TABLE OF tabname16.
    DATA mv_dest       TYPE rfcdest.

    " Modularized logic pieces (Methods)
    METHODS read_excel_file.
    METHODS process_single_table
      IMPORTING
        iv_tabname TYPE tabname16.
ENDCLASS.

* ---------------------------------------------------------
* 2. CLASS IMPLEMENTATION (The Actual Logic)
* ---------------------------------------------------------
CLASS lcl_table_migrator IMPLEMENTATION.

  METHOD constructor.
    mv_file_path = iv_file_path.
    mv_dest      = iv_rfc_dest. " Set the RFC destination from selection screen
  ENDMETHOD.

  METHOD execute.
    " Step 1: Read Excel and populate the table list
    read_excel_file( ).

    IF mt_table_list IS INITIAL.
      MESSAGE 'Excel file is empty or no valid tables found.' TYPE 'E'.
    ENDIF.

    " Step 2: Master loop to process each table
    LOOP AT mt_table_list INTO DATA(lv_tabname).
      process_single_table( iv_tabname = lv_tabname ).
    ENDLOOP.

    WRITE: / '---------------------------------------------------'.
    WRITE: / 'All tables processed.'.
  ENDMETHOD.

  METHOD read_excel_file.
    DATA: lt_excel_data TYPE STANDARD TABLE OF alsmex_tabline.

    " Read the Excel file
    CALL FUNCTION 'ALSM_EXCEL_TO_INTERNAL_TABLE'
      EXPORTING
        filename                = mv_file_path
        i_begin_col             = 1
        i_begin_row             = 1
        i_end_col               = 1
        i_end_row               = 9999
      TABLES
        intern                  = lt_excel_data
      EXCEPTIONS
        inconsistent_parameters = 1
        upload_ole              = 2
        OTHERS                  = 3.

    IF sy-subrc <> 0.
      MESSAGE 'Error reading Excel file. Check file path or format.' TYPE 'E'.
    ENDIF.

    " Loop through Excel data and save to class attribute
    LOOP AT lt_excel_data INTO DATA(ls_excel_data).
      APPEND ls_excel_data-value TO mt_table_list.
    ENDLOOP.
  ENDMETHOD.

  METHOD process_single_table.
    DATA: lt_itab          TYPE STANDARD TABLE OF ztab_struct,
          dref_table       TYPE REF TO data,
          dref_line        TYPE REF TO data,
          lv_total_updated TYPE i VALUE 0.

    FIELD-SYMBOLS: <fs_table> TYPE STANDARD TABLE,
                   <fs_wa>    TYPE any.

    WRITE: / '---------------------------------------------------'.
    WRITE: / 'Processing Table:', iv_tabname.

    " --- A. DATA EXTRACTION ---
    CALL FUNCTION 'ZDYNA1' DESTINATION mv_dest
      EXPORTING
        tbma_val = iv_tabname
      TABLES
        itab     = lt_itab.

    IF lt_itab[] IS INITIAL.
      WRITE: / '-> SKIP: No records found in source system.'.
      RETURN. " Exits this method and moves to the next table in the loop
    ENDIF.

    " --- B. S/4HANA DYNAMIC TABLE GENERATION ---
    TRY.
        CREATE DATA dref_table TYPE TABLE OF (iv_tabname).
        ASSIGN dref_table->* TO <fs_table>.

        CREATE DATA dref_line LIKE LINE OF <fs_table>.
        ASSIGN dref_line->* TO <fs_wa>.
      CATCH cx_sy_create_data_error.
        WRITE: / '-> ERROR: Invalid Table Name or Structure mismatch.'.
        RETURN.
    ENDTRY.

    " --- C. KERNEL GROUPING & DB CHUNKING ---
    SORT lt_itab BY row_n col_n.

    LOOP AT lt_itab INTO DATA(ls_group) GROUP BY ( row = ls_group-row_n ).
      CLEAR <fs_wa>.

      LOOP AT GROUP ls_group ASSIGNING FIELD-SYMBOL(<fs_cell>).
        ASSIGN COMPONENT <fs_cell>-col_n OF STRUCTURE <fs_wa> TO FIELD-SYMBOL(<fs_field>).
        IF sy-subrc = 0.
          IF <fs_cell>-col_n = 1.
            <fs_field> = sy-mandt. " Force Client
          ELSE.
            <fs_field> = <fs_cell>-value.
          ENDIF.
        ENDIF.
      ENDLOOP.

      APPEND <fs_wa> TO <fs_table>.
      lv_total_updated = lv_total_updated + 1.

      " DB Chunking
      IF lines( <fs_table> ) >= 10000.
        MODIFY (iv_tabname) FROM TABLE <fs_table>.
        IF sy-subrc = 0.
          COMMIT WORK.
        ENDIF.
        CLEAR <fs_table>.
      ENDIF.
    ENDLOOP.

    " --- D. FINAL DATABASE UPDATE ---
    IF <fs_table> IS NOT INITIAL.
      MODIFY (iv_tabname) FROM TABLE <fs_table>.
      IF sy-subrc = 0.
        COMMIT WORK.
      ENDIF.
    ENDIF.

    WRITE: / '-> SUCCESS:', lv_total_updated, 'records updated.'.
  ENDMETHOD.

ENDCLASS.

* ---------------------------------------------------------
* 3. SELECTION SCREEN & PROGRAM EXECUTION
* ---------------------------------------------------------
SELECTION-SCREEN BEGIN OF BLOCK b1 WITH FRAME TITLE TEXT-001.
  PARAMETERS p_file TYPE rlgrap-filename OBLIGATORY.
  PARAMETERS p_rfc  TYPE rfcdest OBLIGATORY. " Added RFC destination input
SELECTION-SCREEN END OF BLOCK b1.

AT SELECTION-SCREEN ON VALUE-REQUEST FOR p_file.
  CALL FUNCTION 'F4_FILENAME'
    EXPORTING
      field_name = 'P_FILE'
    IMPORTING
      file_name  = p_file.

START-OF-SELECTION.
  " Create the object and pass both the file path and RFC destination
  DATA(lo_migrator) = NEW lcl_table_migrator(
    iv_file_path = p_file
    iv_rfc_dest  = p_rfc
  ).

  " Run the execution method
  lo_migrator->execute( ).
