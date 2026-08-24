/*--------------------------------------------------------------------------
  xlsxwrite.c
  Ver xlsxwrite.h.
--------------------------------------------------------------------------*/
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include <ctype.h>
#include "xlsxwrite.h"
#include "zipwrite.h"

/* ---------------------------------------------------------------- */
/* buffer de texto acumulable (independiente del de xlsxcore.c, para  */
/* mantener este modulo autocontenido)                                */
/* ---------------------------------------------------------------- */
typedef struct { char * data; int len; int cap; } WSTRBUF;

static void wsb_init( WSTRBUF * sb )
{
    sb->cap  = 256;
    sb->len  = 0;
    sb->data = (char *) malloc( sb->cap );
    sb->data[0] = '\0';
}
static void wsb_append( WSTRBUF * sb, const char * szText )
{
    int iAddLen = (int) strlen( szText );
    if( sb->len + iAddLen + 1 > sb->cap )
    {
        while( sb->len + iAddLen + 1 > sb->cap ) sb->cap *= 2;
        sb->data = (char *) realloc( sb->data, sb->cap );
    }
    memcpy( sb->data + sb->len, szText, iAddLen + 1 );
    sb->len += iAddLen;
}
static void wsb_free( WSTRBUF * sb ) { free( sb->data ); }

static char * xwstrdup( const char * s )
{
    char * p = (char *) malloc( strlen( s ) + 1 );
    strcpy( p, s );
    return p;
}

/* ---------------------------------------------------------------- */
/* estructuras internas                                              */
/* ---------------------------------------------------------------- */
typedef struct
{
    char *   szName;
    WSTRBUF  sheetDataXml;   /* XML de <row>...</row> ya armado */
    int      iCurRow;        /* 0 = ninguna fila abierta todavia */
} XLSXW_SHEET;

struct _XLSXW_WORKBOOK
{
    XLSXW_SHEET * pSheets;
    int           iCount;
    int           iCapacity;
};

/* ---------------------------------------------------------------- */
/* helpers                                                           */
/* ---------------------------------------------------------------- */

/* fila/col (base 1) -> referencia "AB12" */
static void rowcol_to_ref( int iRow, int iCol, char * szOut )
{
    char szCol[ 8 ];
    int  iLen = 0;
    int  n = iCol;

    while( n > 0 )
    {
        int rem = ( n - 1 ) % 26;
        szCol[ iLen++ ] = (char) ( 'A' + rem );
        n = ( n - 1 ) / 26;
    }
    /* szCol quedo al reves, lo damos vuelta al copiar */
    {
        int i;
        int p = 0;
        for( i = iLen - 1; i >= 0; i-- )
            szOut[ p++ ] = szCol[ i ];
        p += sprintf( szOut + p, "%d", iRow );
        szOut[ p ] = '\0';
    }
}

/* Escapa &, <, > para XML. szOut debe ser lo bastante grande
   (peor caso: 6x el largo de entrada, por &amp; ). */
static void xml_escape( const char * szIn, char * szOut )
{
    const char * p = szIn;
    char * o = szOut;
    while( *p )
    {
        switch( *p )
        {
            case '&': memcpy( o, "&amp;", 5 );  o += 5; break;
            case '<': memcpy( o, "&lt;", 4 );   o += 4; break;
            case '>': memcpy( o, "&gt;", 4 );   o += 4; break;
            default:  *o++ = *p; break;
        }
        p++;
    }
    *o = '\0';
}

/* Detecta si szText es un numero "limpio" (sin espacios ni basura).
   Vacio o NULL no cuenta como numero. */
static int looks_like_number( const char * szText )
{
    char * pEnd;
    double d;

    if( ! szText || ! szText[0] ) return 0;

    d = strtod( szText, &pEnd );
    (void) d;

    return ( *pEnd == '\0' );
}

/* ---------------------------------------------------------------- */
/* API publica                                                       */
/* ---------------------------------------------------------------- */

XLSXW_WORKBOOK * xlsxw_create( void )
{
    XLSXW_WORKBOOK * wb = (XLSXW_WORKBOOK *) calloc( 1, sizeof( XLSXW_WORKBOOK ) );
    wb->iCapacity = 8;
    wb->pSheets = (XLSXW_SHEET *) calloc( wb->iCapacity, sizeof( XLSXW_SHEET ) );
    return wb;
}

int xlsxw_add_sheet( XLSXW_WORKBOOK * wb, const char * szName )
{
    XLSXW_SHEET * pS;

    if( wb->iCount >= wb->iCapacity )
    {
        wb->iCapacity *= 2;
        wb->pSheets = (XLSXW_SHEET *) realloc( wb->pSheets, sizeof( XLSXW_SHEET ) * wb->iCapacity );
    }

    pS = &wb->pSheets[ wb->iCount ];
    pS->szName = xwstrdup( szName );
    wsb_init( &pS->sheetDataXml );
    pS->iCurRow = 0;

    wb->iCount++;
    return wb->iCount - 1;
}

void xlsxw_set_cell( XLSXW_WORKBOOK * wb, int iSheetIdx, int iRow, int iCol,
                      const char * szText )
{
    XLSXW_SHEET * pS;
    char szRef[ 16 ];
    char szRowTag[ 32 ];

    if( iSheetIdx < 0 || iSheetIdx >= wb->iCount ) return;
    if( ! szText || ! szText[0] ) return;   /* celda vacia: no se emite */

    pS = &wb->pSheets[ iSheetIdx ];

    if( iRow != pS->iCurRow )
    {
        if( pS->iCurRow != 0 )
            wsb_append( &pS->sheetDataXml, "</row>" );
        sprintf( szRowTag, "<row r=\"%d\">", iRow );
        wsb_append( &pS->sheetDataXml, szRowTag );
        pS->iCurRow = iRow;
    }

    rowcol_to_ref( iRow, iCol, szRef );

    if( looks_like_number( szText ) )
    {
        char * szCell = (char *) malloc( strlen( szRef ) + strlen( szText ) + 32 );
        sprintf( szCell, "<c r=\"%s\"><v>%s</v></c>", szRef, szText );
        wsb_append( &pS->sheetDataXml, szCell );
        free( szCell );
    }
    else
    {
        char * szEsc = (char *) malloc( strlen( szText ) * 6 + 1 );
        char * szCell;
        xml_escape( szText, szEsc );
        szCell = (char *) malloc( strlen( szRef ) + strlen( szEsc ) + 64 );
        sprintf( szCell, "<c r=\"%s\" t=\"inlineStr\"><is><t xml:space=\"preserve\">%s</t></is></c>",
                 szRef, szEsc );
        wsb_append( &pS->sheetDataXml, szCell );
        free( szEsc );
        free( szCell );
    }
}

int xlsxw_save( XLSXW_WORKBOOK * wb, const char * szPath )
{
    ZIPW_FILE * zw;
    WSTRBUF     buf;
    int         i;

    zw = zipw_open( szPath );
    if( ! zw ) return 0;

    /* --- [Content_Types].xml --- */
    wsb_init( &buf );
    wsb_append( &buf,
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
        "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
        "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
        "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
        "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" );
    for( i = 0; i < wb->iCount; i++ )
    {
        char szPart[ 256 ];
        sprintf( szPart,
            "<Override PartName=\"/xl/worksheets/sheet%d.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>",
            i + 1 );
        wsb_append( &buf, szPart );
    }
    wsb_append( &buf, "</Types>" );
    zipw_add_entry( zw, "[Content_Types].xml", (unsigned char *) buf.data, buf.len );
    wsb_free( &buf );

    /* --- _rels/.rels --- */
    wsb_init( &buf );
    wsb_append( &buf,
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>"
        "</Relationships>" );
    zipw_add_entry( zw, "_rels/.rels", (unsigned char *) buf.data, buf.len );
    wsb_free( &buf );

    /* --- xl/workbook.xml --- */
    wsb_init( &buf );
    wsb_append( &buf,
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
        "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
        "<sheets>" );
    for( i = 0; i < wb->iCount; i++ )
    {
        char szEsc[ 256 ];
        char szEntry[ 400 ];
        xml_escape( wb->pSheets[ i ].szName, szEsc );
        sprintf( szEntry, "<sheet name=\"%s\" sheetId=\"%d\" r:id=\"rId%d\"/>",
                 szEsc, i + 1, i + 1 );
        wsb_append( &buf, szEntry );
    }
    wsb_append( &buf, "</sheets></workbook>" );
    zipw_add_entry( zw, "xl/workbook.xml", (unsigned char *) buf.data, buf.len );
    wsb_free( &buf );

    /* --- xl/_rels/workbook.xml.rels --- */
    wsb_init( &buf );
    wsb_append( &buf,
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" );
    for( i = 0; i < wb->iCount; i++ )
    {
        char szEntry[ 200 ];
        sprintf( szEntry,
            "<Relationship Id=\"rId%d\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet%d.xml\"/>",
            i + 1, i + 1 );
        wsb_append( &buf, szEntry );
    }
    wsb_append( &buf, "</Relationships>" );
    zipw_add_entry( zw, "xl/_rels/workbook.xml.rels", (unsigned char *) buf.data, buf.len );
    wsb_free( &buf );

    /* --- xl/worksheets/sheetN.xml --- */
    for( i = 0; i < wb->iCount; i++ )
    {
        char          szName[ 64 ];
        XLSXW_SHEET * pS = &wb->pSheets[ i ];

        if( pS->iCurRow != 0 )
        {
            wsb_append( &pS->sheetDataXml, "</row>" );
            pS->iCurRow = 0;   /* evita cerrar de nuevo si se llamara 2 veces */
        }

        wsb_init( &buf );
        wsb_append( &buf,
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
            "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
            "<sheetData>" );
        wsb_append( &buf, pS->sheetDataXml.data );
        wsb_append( &buf, "</sheetData></worksheet>" );

        sprintf( szName, "xl/worksheets/sheet%d.xml", i + 1 );
        zipw_add_entry( zw, szName, (unsigned char *) buf.data, buf.len );
        wsb_free( &buf );
    }

    return zipw_close( zw );
}

void xlsxw_free( XLSXW_WORKBOOK * wb )
{
    int i;
    if( ! wb ) return;
    for( i = 0; i < wb->iCount; i++ )
    {
        free( wb->pSheets[ i ].szName );
        wsb_free( &wb->pSheets[ i ].sheetDataXml );
    }
    free( wb->pSheets );
    free( wb );
}
