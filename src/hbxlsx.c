/*--------------------------------------------------------------------------
  hbxlsx.c
  Puente Harbour <-> motor xlsxcore. Cada XLSX_WORKBOOK* viaja hacia/desde
  Harbour como un item "pointer" opaco (hb_retptr / hb_parptr), el mismo
  patron que usan la mayoria de bindings C de Harbour (hbcurl, hbssl, etc).
  Desde .prg el handle es un valor que solo se pasa de ida y vuelta; no se
  debe usar aritmetica ni inspeccion sobre el en Harbour.

  Build: usar hbmk2 (incluye automaticamente hbapi.h). Si se compila
  manualmente con bcc770, agregar el include path de Harbour, tipicamente
  algo como:  -I%HB_DIR%\include
--------------------------------------------------------------------------*/
#include "hbapi.h"
#include "hbapiitm.h"
#include "xlsxcore.h"
#include "xlsxwrite.h"

/* ---------------------------------------------------------------------
   hWb := XlsxOpen( cPath )
   Devuelve un handle opaco (o NIL si no se pudo abrir).
--------------------------------------------------------------------- */
HB_FUNC( XLSXOPEN )
{
    XLSX_WORKBOOK * pWb = xlsx_open( hb_parc( 1 ) );
    if( pWb )
        hb_retptr( pWb );
    else
        hb_ret();   /* NIL */
}

/* ---------------------------------------------------------------------
   XlsxClose( hWb )
--------------------------------------------------------------------- */
HB_FUNC( XLSXCLOSE )
{
    XLSX_WORKBOOK * pWb = (XLSX_WORKBOOK *) hb_parptr( 1 );
    if( pWb )
        xlsx_close( pWb );
}

/* ---------------------------------------------------------------------
   nHojas := XlsxSheetCount( hWb )
--------------------------------------------------------------------- */
HB_FUNC( XLSXSHEETCOUNT )
{
    XLSX_WORKBOOK * pWb = (XLSX_WORKBOOK *) hb_parptr( 1 );
    hb_retni( pWb ? xlsx_sheet_count( pWb ) : 0 );
}

/* ---------------------------------------------------------------------
   cNombre := XlsxSheetName( hWb, nSheet )   -- nSheet base 1 (como el resto)
--------------------------------------------------------------------- */
HB_FUNC( XLSXSHEETNAME )
{
    XLSX_WORKBOOK * pWb = (XLSX_WORKBOOK *) hb_parptr( 1 );
    hb_retc( pWb ? xlsx_sheet_name( pWb, hb_parni( 2 ) - 1 ) : "" );
}

/* ---------------------------------------------------------------------
   nFilas := XlsxMaxRow( hWb, nSheet )   -- nSheet base 1
--------------------------------------------------------------------- */
HB_FUNC( XLSXMAXROW )
{
    XLSX_WORKBOOK * pWb = (XLSX_WORKBOOK *) hb_parptr( 1 );
    hb_retni( pWb ? xlsx_max_row( pWb, hb_parni( 2 ) - 1 ) : 0 );
}

/* ---------------------------------------------------------------------
   nCols := XlsxMaxCol( hWb, nSheet )   -- nSheet base 1
--------------------------------------------------------------------- */
HB_FUNC( XLSXMAXCOL )
{
    XLSX_WORKBOOK * pWb = (XLSX_WORKBOOK *) hb_parptr( 1 );
    hb_retni( pWb ? xlsx_max_col( pWb, hb_parni( 2 ) - 1 ) : 0 );
}

/* ---------------------------------------------------------------------
   cTexto := XlsxCellText( hWb, nSheet, nRow, nCol )  -- todo base 1
   (nSheet en la API C es base 0, se ajusta aqui para que .prg use
   siempre base 1 como el resto de Harbour/FiveWin)
--------------------------------------------------------------------- */
HB_FUNC( XLSXCELLTEXT )
{
    XLSX_WORKBOOK * pWb = (XLSX_WORKBOOK *) hb_parptr( 1 );
    if( pWb )
        hb_retc( xlsx_cell_text( pWb, hb_parni( 2 ) - 1, hb_parni( 3 ), hb_parni( 4 ) ) );
    else
        hb_retc( "" );
}

/* ---------------------------------------------------------------------
   nTipo := XlsxCellType( hWb, nSheet, nRow, nCol )
   0=vacia 1=texto 2=numero 3=booleano 4=error  (ver XLSX_CELLTYPE)
--------------------------------------------------------------------- */
HB_FUNC( XLSXCELLTYPE )
{
    XLSX_WORKBOOK * pWb = (XLSX_WORKBOOK *) hb_parptr( 1 );
    hb_retni( pWb ? (int) xlsx_cell_type( pWb, hb_parni( 2 ) - 1, hb_parni( 3 ), hb_parni( 4 ) ) : 0 );
}

/* ---------------------------------------------------------------------
   cFormula := XlsxCellFormula( hWb, nSheet, nRow, nCol )  -- todo base 1
   Devuelve el texto de la formula SIN el "=" inicial, o "" si la celda
   no tiene formula.
--------------------------------------------------------------------- */
HB_FUNC( XLSXCELLFORMULA )
{
    XLSX_WORKBOOK * pWb = (XLSX_WORKBOOK *) hb_parptr( 1 );
    if( pWb )
        hb_retc( xlsx_cell_formula( pWb, hb_parni( 2 ) - 1, hb_parni( 3 ), hb_parni( 4 ) ) );
    else
        hb_retc( "" );
}

/* ---------------------------------------------------------------------
   nColSpan := XlsxCellColSpan( hWb, nSheet, nRow, nCol )  -- todo base 1
   Si la celda es la ancla de una fusion, cuantas columnas abarca (>=1).
--------------------------------------------------------------------- */
HB_FUNC( XLSXCELLCOLSPAN )
{
    XLSX_WORKBOOK * pWb = (XLSX_WORKBOOK *) hb_parptr( 1 );
    hb_retni( pWb ? xlsx_cell_colspan( pWb, hb_parni( 2 ) - 1, hb_parni( 3 ), hb_parni( 4 ) ) : 1 );
}

/* ---------------------------------------------------------------------
   nRowSpan := XlsxCellRowSpan( hWb, nSheet, nRow, nCol )  -- todo base 1
--------------------------------------------------------------------- */
HB_FUNC( XLSXCELLROWSPAN )
{
    XLSX_WORKBOOK * pWb = (XLSX_WORKBOOK *) hb_parptr( 1 );
    hb_retni( pWb ? xlsx_cell_rowspan( pWb, hb_parni( 2 ) - 1, hb_parni( 3 ), hb_parni( 4 ) ) : 1 );
}

/* ---------------------------------------------------------------------
   nWidthPx := XlsxColWidthPx( hWb, nSheet, nCol )  -- nSheet/nCol base 1
   Ancho de columna en pixeles, tal como esta definido en el archivo, o
   -1 si esa columna no tiene un ancho explicito (dejar que el grid lo
   calcule automaticamente en ese caso).
--------------------------------------------------------------------- */
HB_FUNC( XLSXCOLWIDTHPX )
{
    XLSX_WORKBOOK * pWb = (XLSX_WORKBOOK *) hb_parptr( 1 );
    hb_retni( pWb ? xlsx_col_width_px( pWb, hb_parni( 2 ) - 1, hb_parni( 3 ) ) : -1 );
}

/* ---------------------------------------------------------------------
   nAltoPx := XlsxRowHeightPx( hWb, nSheet, nRow )  -- todo base 1
--------------------------------------------------------------------- */
HB_FUNC( XLSXROWHEIGHTPX )
{
    XLSX_WORKBOOK * pWb = (XLSX_WORKBOOK *) hb_parptr( 1 );
    hb_retni( pWb ? xlsx_row_height_px( pWb, hb_parni( 2 ) - 1, hb_parni( 3 ) ) : -1 );
}

/* ---------------------------------------------------------------------
   lBold := XlsxCellBold( hWb, nSheet, nRow, nCol )  -- todo base 1
--------------------------------------------------------------------- */
HB_FUNC( XLSXCELLBOLD )
{
    XLSX_WORKBOOK * pWb = (XLSX_WORKBOOK *) hb_parptr( 1 );
    hb_retl( pWb ? xlsx_cell_bold( pWb, hb_parni( 2 ) - 1, hb_parni( 3 ), hb_parni( 4 ) ) : 0 );
}

/* ---------------------------------------------------------------------
   nColorRGB := XlsxCellFontColor( hWb, nSheet, nRow, nCol )  -- base 1
   0xRRGGBB, o -1 si no esta definido explicitamente en el archivo.
--------------------------------------------------------------------- */
HB_FUNC( XLSXCELLFONTCOLOR )
{
    XLSX_WORKBOOK * pWb = (XLSX_WORKBOOK *) hb_parptr( 1 );
    hb_retni( pWb ? xlsx_cell_font_color( pWb, hb_parni( 2 ) - 1, hb_parni( 3 ), hb_parni( 4 ) ) : -1 );
}

/* ---------------------------------------------------------------------
   nColorRGB := XlsxCellBackColor( hWb, nSheet, nRow, nCol )  -- base 1
--------------------------------------------------------------------- */
HB_FUNC( XLSXCELLBACKCOLOR )
{
    XLSX_WORKBOOK * pWb = (XLSX_WORKBOOK *) hb_parptr( 1 );
    hb_retni( pWb ? xlsx_cell_back_color( pWb, hb_parni( 2 ) - 1, hb_parni( 3 ), hb_parni( 4 ) ) : -1 );
}

/* ---------------------------------------------------------------------
   nAlign := XlsxCellAlign( hWb, nSheet, nRow, nCol )  -- todo base 1
   0=sin especificar (General) 1=izquierda 2=centro 3=derecha
--------------------------------------------------------------------- */
HB_FUNC( XLSXCELLALIGN )
{
    XLSX_WORKBOOK * pWb = (XLSX_WORKBOOK *) hb_parptr( 1 );
    hb_retni( pWb ? xlsx_cell_align( pWb, hb_parni( 2 ) - 1, hb_parni( 3 ), hb_parni( 4 ) ) : 0 );
}

/* ---------------------------------------------------------------------
   cNombre := XlsxCellFontName( hWb, nSheet, nRow, nCol )  -- todo base 1
   "" si el archivo no lo especifico explicitamente.
--------------------------------------------------------------------- */
HB_FUNC( XLSXCELLFONTNAME )
{
    XLSX_WORKBOOK * pWb = (XLSX_WORKBOOK *) hb_parptr( 1 );
    if( pWb )
        hb_retc( xlsx_cell_font_name( pWb, hb_parni( 2 ) - 1, hb_parni( 3 ), hb_parni( 4 ) ) );
    else
        hb_retc( "" );
}

/* ---------------------------------------------------------------------
   nTamanio := XlsxCellFontSize( hWb, nSheet, nRow, nCol )  -- base 1
   Tamanio en puntos, o -1 si no esta especificado.
--------------------------------------------------------------------- */
HB_FUNC( XLSXCELLFONTSIZE )
{
    XLSX_WORKBOOK * pWb = (XLSX_WORKBOOK *) hb_parptr( 1 );
    hb_retnd( pWb ? xlsx_cell_font_size( pWb, hb_parni( 2 ) - 1, hb_parni( 3 ), hb_parni( 4 ) ) : -1.0 );
}

/* ---------------------------------------------------------------------
   aRowCol := XlsxRefToRowCol( "AB12" )   -> { nRow, nCol } o {0,0} si invalida
--------------------------------------------------------------------- */
HB_FUNC( XLSXREFTOROWCOL )
{
    int iRow = 0, iCol = 0;
    PHB_ITEM pArray = hb_itemArrayNew( 2 );

    xlsx_ref_to_rowcol( hb_parc( 1 ), &iRow, &iCol );

    hb_arraySetNI( pArray, 1, iRow );
    hb_arraySetNI( pArray, 2, iCol );
    hb_itemReturnRelease( pArray );
}

/* =======================================================================
   Motor de ESCRITURA (xlsxwrite.c) -- crear/editar/guardar un .xlsx nuevo
   ======================================================================= */

/* ---------------------------------------------------------------------
   hW := XlsxwCreate()
   Handle opaco de un workbook nuevo, vacio, en memoria.
--------------------------------------------------------------------- */
HB_FUNC( XLSXWCREATE )
{
    hb_retptr( xlsxw_create() );
}

/* ---------------------------------------------------------------------
   nSheet := XlsxwAddSheet( hW, cNombre )   -- devuelve indice base 1
--------------------------------------------------------------------- */
HB_FUNC( XLSXWADDSHEET )
{
    XLSXW_WORKBOOK * pWb = (XLSXW_WORKBOOK *) hb_parptr( 1 );
    hb_retni( pWb ? xlsxw_add_sheet( pWb, hb_parc( 2 ) ) + 1 : 0 );
}

/* ---------------------------------------------------------------------
   XlsxwSetCell( hW, nSheet, nRow, nCol, cTexto )   -- todo base 1
--------------------------------------------------------------------- */
HB_FUNC( XLSXWSETCELL )
{
    XLSXW_WORKBOOK * pWb = (XLSXW_WORKBOOK *) hb_parptr( 1 );
    if( pWb )
        xlsxw_set_cell( pWb, hb_parni( 2 ) - 1, hb_parni( 3 ), hb_parni( 4 ), hb_parc( 5 ) );
}

/* ---------------------------------------------------------------------
   lOk := XlsxwSave( hW, cPath )
--------------------------------------------------------------------- */
HB_FUNC( XLSXWSAVE )
{
    XLSXW_WORKBOOK * pWb = (XLSXW_WORKBOOK *) hb_parptr( 1 );
    hb_retl( pWb ? xlsxw_save( pWb, hb_parc( 2 ) ) : 0 );
}

/* ---------------------------------------------------------------------
   XlsxwFree( hW )
--------------------------------------------------------------------- */
HB_FUNC( XLSXWFREE )
{
    XLSXW_WORKBOOK * pWb = (XLSXW_WORKBOOK *) hb_parptr( 1 );
    if( pWb )
        xlsxw_free( pWb );
}
