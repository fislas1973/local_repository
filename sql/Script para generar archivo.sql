DECLARE
 NUMERO number:=0;
 P_ERRBUFF             VARCHAR2(2000) := NULL;
 P_ERRCODE             NUMBER         := NULL;
 l_er_code             VARCHAR2(2000) := NULL;
 l_error               VARCHAR2(2000) := NULL;
 vGlobalCumQty        NUMBER         := 1;
 vRealCumQty          NUMBER         := 0;
 v_ht_getsteel_weight NUMBER         := 0;
  --MANDA DATOS AL LOG
PROCEDURE p_print_log ( P_DATO IN  VARCHAR2, P_OPCION IN VARCHAR2) IS          
  BEGIN
   IF fnd_global.conc_request_id = -1 THEN
        DBMS_OUTPUT.PUT_LINE(P_DATO);
   ELSE
    IF P_OPCION = 'L' THEN

        fnd_file.put_line(fnd_file.log, P_DATO);

    ELSIF P_OPCION = 'O' THEN

        fnd_file.put_line(fnd_file.output, P_DATO);

    ELSE


        fnd_file.put_line(fnd_file.output, P_DATO);

    END IF;
   END IF;	


  EXCEPTION     
    WHEN OTHERS THEN
      l_error := SQLERRM;
      l_er_code := SQLCODE;
      P_ERRCODE :=2;
      P_ERRBUFF :='Error en P_PRIN_LOG datos: ' ||SQLERRM|| ' - '||l_er_code;
      --p_print_log(P_ERRBUFF,'L'); 
      IF fnd_global.conc_request_id = -1 THEN
        DBMS_OUTPUT.PUT_LINE(P_ERRBUFF);
       ELSE
        fnd_file.put_line(fnd_file.log, P_ERRBUFF);
       END IF;

  END; 
 --************************************************************************************************************
    FUNCTION f_admin_archivo (p_archivo VARCHAR2, p_dir VARCHAR ) RETURN NUMBER
    IS
        l_file_id           NUMBER;
        l_filename          VARCHAR2(255) := 'your_file_name.pdf'; -- Name of the file on the DB server
        l_dir_name          VARCHAR2(100) := 'YOUR_DB_DIRECTORY'; -- Name of the Oracle DIRECTORY object
        l_blob_data         BLOB;
        l_fnd_user_id       NUMBER := FND_PROFILE.VALUE('USER_ID'); -- Current User ID
        l_document_id       NUMBER;
        l_rowid             ROWID;
        l_short_datatype_id NUMBER := 1; -- Datatype for 'FILE' attachments
        fils                BFILE;
        blob_length         NUMBER;

    BEGIN
        p_print_log('INICIA ADMIN_ARCHIVO '||to_char(sysdate,'RRRR/MM/DD HH24:MI:SS'),'L');
        --Asigna datos del archivo
        l_filename := p_archivo;
        l_dir_name := p_dir;
        -- 1. Get the next file ID from the sequence
        SELECT FND_LOBS_S.NEXTVAL INTO l_file_id FROM DUAL;

        -- 2. Insert a new row into FND_LOBS with an EMPTY_BLOB() locator
        INSERT INTO APPS.FND_LOBS (
            file_id, file_name, file_content_type, upload_date, expiration_date,
            program_name, program_tag, file_data, LANGUAGE, oracle_charset, file_format
        ) VALUES (
            l_file_id, l_filename, 'application/csv', SYSDATE, NULL,
            'FNDATTCH', NULL, EMPTY_BLOB(), 'US', 'UTF8', 'binary'
        ) RETURNING file_data INTO l_blob_data;

        -- 3. Load the physical file from the database server directory into the BLOB
        fils := BFILENAME(l_dir_name, l_filename);
        DBMS_LOB.FILEOPEN(fils, DBMS_LOB.LOB_READONLY);
        blob_length := DBMS_LOB.GETLENGTH(fils);
        p_print_log('Tamaño del archivo '||blob_length,'L');
        DBMS_LOB.LOADFROMFILE(l_blob_data, fils, blob_length);
        DBMS_LOB.FILECLOSE(fils);

        -- 4. Update the row with the loaded BLOB data (if not using RETURNING clause)
        -- UPDATE APPS.FND_LOBS SET file_data = l_blob_data WHERE file_id = l_file_id;

        -- 5. Commit the transaction for FND_LOBS
        COMMIT;

        -- 6. (Optional/Common) Link the LOB to an application entity using FND_DOCUMENTS_PKG
        -- This step connects the file to a specific record in an application form (e.g., a Purchase Order)
        /*
        FND_DOCUMENTS_PKG.INSERT_ROW(
            X_ROWID => l_rowid,
            X_DOCUMENT_ID => l_document_id, -- Need sequence for this too
            ...
            X_MEDIA_ID => l_file_id, -- Link the file ID here
            ...
        );
        COMMIT;
        */

        --DBMS_OUTPUT.PUT_LINE('File ' || l_filename || ' created in FND_LOBS with File ID: ' || l_file_id);
        p_print_log('File ' || l_filename || ' created in FND_LOBS with File ID: ' || l_file_id,'L');
        p_print_log('FINALIZA ADMIN_ARCHIVO '||to_char(sysdate,'RRRR/MM/DD HH24:MI:SS'),'L');
        RETURN l_file_id;

    EXCEPTION
        WHEN OTHERS THEN
            --DBMS_OUTPUT.PUT_LINE('Error: ' || SQLERRM);
            p_print_log('Error: ' || SQLERRM,'L');
            -- Clean up open LOB handles in case of error
            IF DBMS_LOB.ISOPEN(fils) = 1 THEN
                DBMS_LOB.FILECLOSE(fils);
            END IF;
            IF DBMS_LOB.ISOPEN(l_blob_data) = 1 THEN
                DBMS_LOB.CLOSE(l_blob_data);
            END IF;
            ROLLBACK;
            RETURN 0;
    END;


    --************************************************************************************************************

    FUNCTION f_genera_excel  RETURN BOOLEAN
          IS
          v_fh        UTL_FILE.FILE_TYPE;
          v_dir       VARCHAR2(30) := 'EBS_TEMP';
          lv_inicial NUMBER:= 1;
          lv_final   NUMBER:= 2;
          lv_hoja CHAR(30):='';
          --lv_mes2 CHAR(2):='';
          lv_consulta VARCHAR2(7000):=NULL;
          --'TEST_DIR'
          lv_blob_length NUMBER:=NULL;
          lv_archivo_id  NUMBER:=NULL;
          lv_CONC2    NUMBER:= FND_GLOBAL.CONC_REQUEST_ID;

          v_file      VARCHAR2(300) :=  'XXHT_CST_SCRAPT_'||to_char(lv_CONC2)||'_1.xls';
          PROCEDURE run_query(p_sql IN VARCHAR2) IS
            v_v_val     VARCHAR2(4000);
            v_n_val     NUMBER;
            v_d_val     DATE;
            v_ret       NUMBER;
            c           NUMBER;
            d           NUMBER;
            col_cnt     INTEGER;
            f           BOOLEAN;
            rec_tab     DBMS_SQL.DESC_TAB;
            col_num     NUMBER;
          BEGIN
            c := DBMS_SQL.OPEN_CURSOR;
            -- parse the SQL statement
            DBMS_SQL.PARSE(c, p_sql, DBMS_SQL.NATIVE);
            -- start execution of the SQL statement
            d := DBMS_SQL.EXECUTE(c);
            -- get a description of the returned columns
            DBMS_SQL.DESCRIBE_COLUMNS(c, col_cnt, rec_tab);
            -- bind variables to columns
            FOR j in 1..col_cnt
            LOOP
              CASE rec_tab(j).col_type
                WHEN 1 THEN DBMS_SQL.DEFINE_COLUMN(c,j,v_v_val,4000);
                WHEN 2 THEN DBMS_SQL.DEFINE_COLUMN(c,j,v_n_val);
                WHEN 12 THEN DBMS_SQL.DEFINE_COLUMN(c,j,v_d_val);
              ELSE
                DBMS_SQL.DEFINE_COLUMN(c,j,v_v_val,4000);
              END CASE;
            END LOOP;
            -- Output the column headers
            UTL_FILE.PUT_LINE(v_fh,'<ss:Row>');
            FOR j in 1..col_cnt
            LOOP
              UTL_FILE.PUT_LINE(v_fh,'<ss:Cell>');
              UTL_FILE.PUT_LINE(v_fh,'<ss:Data ss:Type="String">'||rec_tab(j).col_name||'</ss:Data>');
              UTL_FILE.PUT_LINE(v_fh,'</ss:Cell>');
            END LOOP;
            UTL_FILE.PUT_LINE(v_fh,'</ss:Row>');
            -- Output the data
            LOOP
              v_ret := DBMS_SQL.FETCH_ROWS(c);
              EXIT WHEN v_ret = 0;
              UTL_FILE.PUT_LINE(v_fh,'<ss:Row>');
              FOR j in 1..col_cnt
              LOOP
                CASE rec_tab(j).col_type
                  WHEN 1 THEN DBMS_SQL.COLUMN_VALUE(c,j,v_v_val);
                              UTL_FILE.PUT_LINE(v_fh,'<ss:Cell>');
                              UTL_FILE.PUT_LINE(v_fh,'<ss:Data ss:Type="String">'||v_v_val||'</ss:Data>');
                              UTL_FILE.PUT_LINE(v_fh,'</ss:Cell>');
                  WHEN 2 THEN DBMS_SQL.COLUMN_VALUE(c,j,v_n_val);
                              UTL_FILE.PUT_LINE(v_fh,'<ss:Cell>');
                              UTL_FILE.PUT_LINE(v_fh,'<ss:Data ss:Type="Number">'||to_char(v_n_val)||'</ss:Data>');
                              UTL_FILE.PUT_LINE(v_fh,'</ss:Cell>');
                  WHEN 12 THEN DBMS_SQL.COLUMN_VALUE(c,j,v_d_val);
                              UTL_FILE.PUT_LINE(v_fh,'<ss:Cell ss:StyleID="OracleDate">');
                              UTL_FILE.PUT_LINE(v_fh,'<ss:Data ss:Type="DateTime">'||to_char(v_d_val,'YYYY-MM-DD"T"HH24:MI:SS')||'</ss:Data>');
                              UTL_FILE.PUT_LINE(v_fh,'</ss:Cell>');
                ELSE
                  DBMS_SQL.COLUMN_VALUE(c,j,v_v_val);
                  UTL_FILE.PUT_LINE(v_fh,'<ss:Cell>');
                  UTL_FILE.PUT_LINE(v_fh,'<ss:Data ss:Type="String">'||v_v_val||'</ss:Data>');
                  UTL_FILE.PUT_LINE(v_fh,'</ss:Cell>');
                END CASE;
              END LOOP;
              UTL_FILE.PUT_LINE(v_fh,'</ss:Row>');
            END LOOP;
            DBMS_SQL.CLOSE_CURSOR(c);
          END;
          --
          PROCEDURE start_workbook IS
          BEGIN
            UTL_FILE.PUT_LINE(v_fh,'<?xml version="1.0"?>');
            UTL_FILE.PUT_LINE(v_fh,'<ss:Workbook xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">');
          END;
          PROCEDURE end_workbook IS
          BEGIN
            UTL_FILE.PUT_LINE(v_fh,'</ss:Workbook>');
          END;
          --
          PROCEDURE start_worksheet(p_sheetname IN VARCHAR2) IS
          BEGIN
            UTL_FILE.PUT_LINE(v_fh,'<ss:Worksheet ss:Name="'||p_sheetname||'">');
            UTL_FILE.PUT_LINE(v_fh,'<ss:Table>');
          END;
          PROCEDURE end_worksheet IS
          BEGIN
            UTL_FILE.PUT_LINE(v_fh,'</ss:Table>');
            UTL_FILE.PUT_LINE(v_fh,'</ss:Worksheet>');
          END;
          --
          PROCEDURE set_date_style IS
          BEGIN
            UTL_FILE.PUT_LINE(v_fh,'<ss:Styles>');
            UTL_FILE.PUT_LINE(v_fh,'<ss:Style ss:ID="OracleDate">');
            UTL_FILE.PUT_LINE(v_fh,'<ss:NumberFormat ss:Format="dd/mm/yyyy\ hh:mm:ss"/>');
            UTL_FILE.PUT_LINE(v_fh,'</ss:Style>');
            UTL_FILE.PUT_LINE(v_fh,'</ss:Styles>');
          END;

        BEGIN
          p_print_log('INICIA EXCELL '||to_char(sysdate,'RRRR/MM/DD HH24:MI:SS'),'L');
          
          

          v_fh := UTL_FILE.FOPEN(upper(v_dir),v_file,'w',32767);
          start_workbook;
          set_date_style;
          
          FOR c_tipos IN 
          ( SELECT distinct (object_type) object_type
            FROM dba_objects
          )
           LOOP
          
          
          p_print_log('object_type ','L');

          lv_consulta := 'SELECT 
                           *                                               
                          FROM dba_objects
                          WHERE 1=1
                          AND ROWNUM <= 100
                          AND object_type = '''||c_tipos.object_type|| '''  
                          ';



              p_print_log('Consulta : '||lv_consulta,'L'); 
              -- Inicia la hoja
              --p_print_log('Hoja :'||c_periodo.period_name,'L'); 
              start_worksheet(c_tipos.object_type||' - '||'Detalle');

              run_query(lv_consulta );

              
              --p_print_log('CONSULTA : '||lv_consulta,'L');
              run_query(lv_consulta);           

              end_worksheet;
              
              
          END LOOP;
          end_workbook;
          --lv_blob_length := DBMS_LOB.GETLENGTH(v_fh);
          UTL_FILE.FCLOSE(v_fh);
          p_print_log('FINALIZA EXCELL '||to_char(sysdate,'RRRR/MM/DD HH24:MI:SS'),'L');
          lv_archivo_id := f_admin_archivo (v_file, v_dir );

          p_print_log('ID DEL ARCHIVO '||lv_archivo_id,'L');
          UTL_FILE.FREMOVE(upper(v_dir), v_file);
          RETURN TRUE;

        EXCEPTION WHEN OTHERS THEN
              l_error := SQLERRM;
              l_er_code := SQLCODE;
              P_ERRCODE :=2;
              P_ERRBUFF :='Error al Generar Excell: '||SQLERRM|| ' - '||l_er_code;
              --if  dbms_lob.isopen(v_fh) = 1 then
               --dbms_lob.close(v_fh);
              --end if; 
              p_print_log(P_ERRBUFF,'L');
              p_print_log(lv_consulta,'L');
              UTL_FILE.FCLOSE(v_fh);
              RETURN FALSE;

        END;

    --*************************************************************************
 
BEGIN

IF f_genera_excel  THEN
      p_print_log('EXCELL EJECUTADO ','L'); 
ELSE
     p_print_log('EXCELL NO EJECUTADO ','L'); 
END IF;

END;