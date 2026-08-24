/*--------------------------------------------------------------------------
  xlsxcore.c
  Ver xlsxcore.h. Orquesta zipread.c + xmlparse.c para entender el paquete
  OOXML de un .xlsx: workbook.xml (lista de hojas) + rels (mapeo rId ->
  archivo fisico) + sharedStrings.xml (tabla de cadenas) + sheetN.xml
  (celdas de cada hoja).
--------------------------------------------------------------------------*/
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include <ctype.h>
#include "zipread.h"
#include "xmlparse.h"
#include "xlsxcore.h"

/* ---------------------------------------------------------------- */
/* buffer de texto acumulable (para juntar <t> dentro de <si>/<is>) */
/* ---------------------------------------------------------------- */
typedef struct { char * data; int len; int cap; } STRBUF;

static void sb_init( STRBUF * sb )
{
    sb->cap  = 32;
    sb->len  = 0;
    sb->data = (char *) malloc( sb->cap );
    sb->data[0] = '\0';
}
static void sb_reset( STRBUF * sb ) { sb->len = 0; sb->data[0] = '\0'; }
static void sb_append( STRBUF * sb, const char * szText )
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
static void sb_free( STRBUF * sb ) { free( sb->data ); }

static char * xstrdup( const char * s )
{
    char * p = (char *) malloc( strlen( s ) + 1 );
    strcpy( p, s );
    return p;
}

/* ---------------------------------------------------------------- */
/* helper: leer una entrada del zip como texto (NUL-terminado)       */
/* ---------------------------------------------------------------- */
static char * read_zip_text( ZIP_FILE * pZip, const char * szName )
{
    ZIP_ENTRY * pE = zip_find( pZip, szName );
    unsigned long ulSize;
    if( ! pE ) return NULL;
    return (char *) zip_extract( pZip, pE, &ulSize );
}

/* ---------------------------------------------------------------- */
/* referencia "AB12" -> fila/col base 1                              */
/* ---------------------------------------------------------------- */
int xlsx_ref_to_rowcol( const char * szRef, int * piRow, int * piCol )
{
    int iCol = 0;
    int iRow = 0;
    const char * p = szRef;

    while( *p && isalpha( (unsigned char) *p ) )
    {
        iCol = iCol * 26 + ( toupper( (unsigned char) *p ) - 'A' + 1 );
        p++;
    }
    if( iCol == 0 || ! *p ) return 0;

    while( *p && isdigit( (unsigned char) *p ) )
    {
        iRow = iRow * 10 + ( *p - '0' );
        p++;
    }
    if( iRow == 0 ) return 0;

    *piRow = iRow;
    *piCol = iCol;
    return 1;
}

/* ================================================================ */
/* PASO 1: sharedStrings.xml                                        */
/* ================================================================ */
typedef struct
{
    char *** pArr;
    int *    piCount;
    int *    piCap;
    int      bInSi;
    STRBUF   buf;
} SST_STATE;

static void sst_start( void * ud, const char * szTag, XML_ATTR * a, int n, int self )
{
    SST_STATE * st = (SST_STATE *) ud;
    (void) a; (void) n; (void) self;
    if( strcmp( szTag, "si" ) == 0 )
    {
        st->bInSi = 1;
        sb_reset( &st->buf );
    }
}
static void sst_end( void * ud, const char * szTag )
{
    SST_STATE * st = (SST_STATE *) ud;
    if( strcmp( szTag, "si" ) == 0 )
    {
        if( *st->piCount >= *st->piCap )
        {
            *st->piCap *= 2;
            *st->pArr = (char **) realloc( *st->pArr, sizeof( char * ) * ( *st->piCap ) );
        }
        (*st->pArr)[ *st->piCount ] = xstrdup( st->buf.data );
        (*st->piCount)++;
        st->bInSi = 0;
    }
}
static void sst_text( void * ud, const char * szText )
{
    SST_STATE * st = (SST_STATE *) ud;
    if( st->bInSi )
        sb_append( &st->buf, szText );
}

static void parse_shared_strings( char * pXml, XLSX_WORKBOOK * pWb )
{
    SST_STATE     st;
    XML_CALLBACKS cb;
    int           iCap = 64;

    pWb->pSharedStrings     = (char **) malloc( sizeof( char * ) * iCap );
    pWb->iSharedStringCount = 0;

    st.pArr     = &pWb->pSharedStrings;
    st.piCount  = &pWb->iSharedStringCount;
    st.piCap    = &iCap;
    st.bInSi    = 0;
    sb_init( &st.buf );

    cb.fnStart = sst_start;
    cb.fnEnd   = sst_end;
    cb.fnText  = sst_text;
    cb.pUserData = &st;

    xml_parse( pXml, &cb );
    sb_free( &st.buf );
}

/* ================================================================ */
/* PASO 2: workbook.xml -> lista de hojas (nombre + r:id) en orden   */
/* ================================================================ */
typedef struct { char szName[128]; char szRid[32]; } WB_SHEET_REF;

typedef struct
{
    WB_SHEET_REF * pArr;
    int            iCount;
    int            iCap;
} WBX_STATE;

static void wbx_start( void * ud, const char * szTag, XML_ATTR * a, int n, int self )
{
    WBX_STATE * st = (WBX_STATE *) ud;
    int i;
    (void) self;
    if( strcmp( szTag, "sheet" ) == 0 )
    {
        WB_SHEET_REF ref;
        ref.szName[0] = '\0';
        ref.szRid[0]  = '\0';
        for( i = 0; i < n; i++ )
        {
            if( strcmp( a[i].szName, "name" ) == 0 )
                strncpy( ref.szName, a[i].szValue, sizeof( ref.szName ) - 1 );
            else if( strcmp( a[i].szName, "id" ) == 0 )   /* viene de r:id, ya sin prefijo */
                strncpy( ref.szRid, a[i].szValue, sizeof( ref.szRid ) - 1 );
        }
        if( st->iCount >= st->iCap )
        {
            st->iCap *= 2;
            st->pArr = (WB_SHEET_REF *) realloc( st->pArr, sizeof( WB_SHEET_REF ) * st->iCap );
        }
        st->pArr[ st->iCount ] = ref;
        st->iCount++;
    }
}
static void wbx_end( void * ud, const char * szTag )  { (void) ud; (void) szTag; }
static void wbx_text( void * ud, const char * szText ) { (void) ud; (void) szText; }

/* ================================================================ */
/* PASO 3: xl/_rels/workbook.xml.rels -> mapa rId -> ruta fisica     */
/* ================================================================ */
typedef struct { char szId[32]; char szTarget[256]; } REL_ENTRY;
typedef struct { REL_ENTRY * pArr; int iCount; int iCap; } RELS_STATE;

static void rel_start( void * ud, const char * szTag, XML_ATTR * a, int n, int self )
{
    RELS_STATE * st = (RELS_STATE *) ud;
    int i;
    (void) self;
    if( strcmp( szTag, "Relationship" ) == 0 )
    {
        REL_ENTRY e;
        e.szId[0] = '\0';
        e.szTarget[0] = '\0';
        for( i = 0; i < n; i++ )
        {
            if( strcmp( a[i].szName, "Id" ) == 0 )
                strncpy( e.szId, a[i].szValue, sizeof( e.szId ) - 1 );
            else if( strcmp( a[i].szName, "Target" ) == 0 )
                strncpy( e.szTarget, a[i].szValue, sizeof( e.szTarget ) - 1 );
        }
        if( st->iCount >= st->iCap )
        {
            st->iCap *= 2;
            st->pArr = (REL_ENTRY *) realloc( st->pArr, sizeof( REL_ENTRY ) * st->iCap );
        }
        st->pArr[ st->iCount ] = e;
        st->iCount++;
    }
}
static void rel_end( void * ud, const char * szTag )  { (void) ud; (void) szTag; }
static void rel_text( void * ud, const char * szText ) { (void) ud; (void) szText; }

/* Target puede venir como "/xl/worksheets/sheet1.xml" (absoluto) o
   "worksheets/sheet1.xml" (relativo a la carpeta xl/). Normalizamos
   a la ruta tal como aparece dentro del zip. */
static void build_zip_path( const char * szTarget, char * szOut, int iOutSize )
{
    if( szTarget[0] == '/' )
        strncpy( szOut, szTarget + 1, iOutSize - 1 );
    else
    {
        strncpy( szOut, "xl/", iOutSize - 1 );
        strncat( szOut, szTarget, iOutSize - strlen( szOut ) - 1 );
    }
}

/* ================================================================ */
/* PASO 3.5: xl/styles.xml -> decimales por celda                    */
/* ================================================================ */

/* Formatos built-in de Excel (subconjunto -- solo los numericos que
   nos interesan para contar decimales; los de fecha/hora se detectan
   aparte y se dejan sin tocar). Ver ECMA-376 Parte 1, 18.8.30. */
static const char * builtin_numfmt_code( int id )
{
    switch( id )
    {
        case 1:  return "0";
        case 2:  return "0.00";
        case 3:  return "#,##0";
        case 4:  return "#,##0.00";
        case 9:  return "0%";
        case 10: return "0.00%";
        case 11: return "0.00E+00";
        case 14: return "mm-dd-yy";     /* fecha */
        case 15: return "d-mmm-yy";     /* fecha */
        case 16: return "d-mmm";        /* fecha */
        case 17: return "mmm-yy";       /* fecha */
        case 18: return "h:mm AM/PM";   /* hora */
        case 19: return "h:mm:ss AM/PM";/* hora */
        case 20: return "h:mm";         /* hora */
        case 21: return "h:mm:ss";      /* hora */
        case 22: return "m/d/yy h:mm";  /* fecha+hora */
        case 37: return "#,##0 ;(#,##0)";
        case 38: return "#,##0 ;[Red](#,##0)";
        case 39: return "#,##0.00;(#,##0.00)";
        case 40: return "#,##0.00;[Red](#,##0.00)";
        case 45: return "mm:ss";        /* hora */
        case 46: return "[h]:mm:ss";    /* hora */
        case 47: return "mmss.0";       /* hora */
        case 49: return "@";            /* texto */
        default: return NULL;           /* 0 = General, u otros no mapeados */
    }
}

/* Detecta si un codigo de formato es de fecha/hora (para NO tocarlo --
   eso requeriria convertir el numero de serie de Excel a fecha, fuera
   de alcance de esta entrega). Busca letras y/m/d/h/s fuera de literales
   entre comillas y fuera de [corchetes] (colores/duracion). */
static int format_is_date_or_time( const char * szCode )
{
    const char * p = szCode;
    int bInQuote = 0;
    int bInBracket = 0;
    for( ; *p; p++ )
    {
        if( *p == '"' ) { bInQuote = !bInQuote; continue; }
        if( bInQuote ) continue;
        if( *p == '[' ) { bInBracket = 1; continue; }
        if( *p == ']' ) { bInBracket = 0; continue; }
        if( bInBracket ) continue;
        if( *p == 'y' || *p == 'Y' || *p == 'm' || *p == 'M' ||
            *p == 'd' || *p == 'D' || *p == 'h' || *p == 'H' || *p == 's' || *p == 'S' )
            return 1;
    }
    return 0;
}

/* Cuenta cuantos decimales fijos define un codigo de formato (solo la
   primer seccion, para numeros positivos). Devuelve -1 si no hay punto
   decimal (formato entero, o no reconocido). */
static int format_decimal_places( const char * szCode )
{
    const char * pDot = NULL;
    const char * p;
    int iCount;

    for( p = szCode; *p && *p != ';'; p++ )
        if( *p == '.' ) pDot = p;

    if( ! pDot ) return -1;

    iCount = 0;
    p = pDot + 1;
    while( *p == '0' || *p == '#' )
    {
        iCount++;
        p++;
    }
    return iCount;
}

/* Resuelve un numFmtId (built-in o personalizado) a su codigo de texto.
   Devuelve NULL si no se pudo resolver (formato General u otro no
   reconocido -- en ese caso no se reformatea la celda). */
static const char * resolve_numfmt_code( XLSX_WORKBOOK * pWb, int iNumFmtId )
{
    const char * szCode = builtin_numfmt_code( iNumFmtId );
    int i;

    if( szCode ) return szCode;

    for( i = 0; i < pWb->iCustomNumFmtCount; i++ )
        if( pWb->pCustomNumFmtIds[i] == iNumFmtId )
            return pWb->pCustomNumFmtCodes[i];

    return NULL;
}

/* "FFRRGGBB" (ARGB, lo mas comun) o "RRGGBB" -> 0xRRGGBB. -1 si el
   texto no tiene la longitud esperada (p.ej. vacio, o un color indexado
   que no vino como texto hex). */
static int parse_argb_hex( const char * sz )
{
    size_t iLen = strlen( sz );
    if( iLen == 8 ) sz += 2;        /* saltar los 2 chars de alpha */
    else if( iLen != 6 ) return -1;
    return (int) strtoul( sz, NULL, 16 );
}

typedef struct
{
    XLSX_WORKBOOK * pWb;
    int             bInNumFmts;
    int             bInCellXfs;
    int             iCustomCap;
    int             iCellXfCap;

    /* <xf> dentro de <cellXfs> -- puede venir autocontenido (<xf .../>)
       o con hijos (<xf ...><alignment .../></xf>), asi que no podemos
       comprometer la entrada hasta saber cual de los dos casos es. */
    int             bInXf;
    int             iPendingNumFmtId;
    int             iPendingFontId;
    int             iPendingFillId;
    int             iPendingAlign;

    /* <fonts> */
    int             bInFonts;
    int             bInFont;       /* dentro de un <font>...</font> individual */
    int             iCurFontBold;
    int             iCurFontColor;
    char            szCurFontName[ 64 ];
    double          dCurFontSize;
    int             iFontCap;

    /* <fills> */
    int             bInFills;
    int             bInPatternFill;
    int             bCurFillIsSolid;
    int             iCurFillColor;
    int             iFillCap;
} STYLES_STATE;

/* Vuelca la entrada de cellXf "pendiente" a los arreglos del workbook.
   Se llama tanto para <xf .../> autocontenido (desde styles_start) como
   para <xf>...</xf> con hijos (desde styles_end). */
static void commit_pending_xf( STYLES_STATE * st )
{
    XLSX_WORKBOOK * pWb = st->pWb;

    if( pWb->iCellXfCount >= st->iCellXfCap )
    {
        st->iCellXfCap *= 2;
        pWb->pCellXfNumFmtIds = (int *) realloc( pWb->pCellXfNumFmtIds, sizeof(int) * st->iCellXfCap );
        pWb->pCellXfFontIds   = (int *) realloc( pWb->pCellXfFontIds, sizeof(int) * st->iCellXfCap );
        pWb->pCellXfFillIds   = (int *) realloc( pWb->pCellXfFillIds, sizeof(int) * st->iCellXfCap );
        pWb->pCellXfAligns    = (int *) realloc( pWb->pCellXfAligns, sizeof(int) * st->iCellXfCap );
    }
    pWb->pCellXfNumFmtIds[ pWb->iCellXfCount ] = st->iPendingNumFmtId;
    pWb->pCellXfFontIds[ pWb->iCellXfCount ]   = st->iPendingFontId;
    pWb->pCellXfFillIds[ pWb->iCellXfCount ]   = st->iPendingFillId;
    pWb->pCellXfAligns[ pWb->iCellXfCount ]    = st->iPendingAlign;
    pWb->iCellXfCount++;
}

static void styles_start( void * ud, const char * szTag, XML_ATTR * a, int n, int self )
{
    STYLES_STATE * st = (STYLES_STATE *) ud;
    XLSX_WORKBOOK * pWb = st->pWb;
    int i;

    if( strcmp( szTag, "numFmts" ) == 0 )
    {
        st->bInNumFmts = 1;
    }
    else if( strcmp( szTag, "cellXfs" ) == 0 )
    {
        st->bInCellXfs = 1;
    }
    else if( strcmp( szTag, "fonts" ) == 0 )
    {
        st->bInFonts = 1;
    }
    else if( strcmp( szTag, "fills" ) == 0 )
    {
        st->bInFills = 1;
    }
    else if( strcmp( szTag, "numFmt" ) == 0 && st->bInNumFmts )
    {
        int iId = 0;
        const char * szCode = "";
        for( i = 0; i < n; i++ )
        {
            if( strcmp( a[i].szName, "numFmtId" ) == 0 )
                iId = atoi( a[i].szValue );
            else if( strcmp( a[i].szName, "formatCode" ) == 0 )
                szCode = a[i].szValue;
        }
        if( pWb->iCustomNumFmtCount >= st->iCustomCap )
        {
            st->iCustomCap *= 2;
            pWb->pCustomNumFmtIds  = (int *) realloc( pWb->pCustomNumFmtIds, sizeof(int) * st->iCustomCap );
            pWb->pCustomNumFmtCodes = (char **) realloc( pWb->pCustomNumFmtCodes, sizeof(char*) * st->iCustomCap );
        }
        pWb->pCustomNumFmtIds[ pWb->iCustomNumFmtCount ]  = iId;
        pWb->pCustomNumFmtCodes[ pWb->iCustomNumFmtCount ] = xstrdup( szCode );
        pWb->iCustomNumFmtCount++;
    }
    else if( strcmp( szTag, "xf" ) == 0 && st->bInCellXfs )
    {
        st->iPendingNumFmtId = 0;
        st->iPendingFontId   = 0;
        st->iPendingFillId   = 0;
        st->iPendingAlign    = 0;
        for( i = 0; i < n; i++ )
        {
            if( strcmp( a[i].szName, "numFmtId" ) == 0 )
                st->iPendingNumFmtId = atoi( a[i].szValue );
            else if( strcmp( a[i].szName, "fontId" ) == 0 )
                st->iPendingFontId = atoi( a[i].szValue );
            else if( strcmp( a[i].szName, "fillId" ) == 0 )
                st->iPendingFillId = atoi( a[i].szValue );
        }
        if( self )
            commit_pending_xf( st );   /* <xf .../> sin hijos: ya sabemos todo */
        else
            st->bInXf = 1;              /* <xf ...> con hijos: esperar </xf>   */
    }
    else if( strcmp( szTag, "alignment" ) == 0 && st->bInXf )
    {
        for( i = 0; i < n; i++ )
        {
            if( strcmp( a[i].szName, "horizontal" ) == 0 )
            {
                if( strcmp( a[i].szValue, "left" ) == 0 )
                    st->iPendingAlign = 1;
                else if( strcmp( a[i].szValue, "center" ) == 0 || strcmp( a[i].szValue, "centerContinuous" ) == 0 )
                    st->iPendingAlign = 2;
                else if( strcmp( a[i].szValue, "right" ) == 0 )
                    st->iPendingAlign = 3;
                else if( strcmp( a[i].szValue, "justify" ) == 0 || strcmp( a[i].szValue, "fill" ) == 0 ||
                         strcmp( a[i].szValue, "distributed" ) == 0 )
                    st->iPendingAlign = 1;   /* aproximado a izquierda */
            }
        }
    }
    else if( strcmp( szTag, "font" ) == 0 && st->bInFonts )
    {
        st->bInFont = 1;
        st->iCurFontBold  = 0;
        st->iCurFontColor = -1;
        st->szCurFontName[0] = '\0';
        st->dCurFontSize = -1.0;
    }
    else if( strcmp( szTag, "b" ) == 0 && st->bInFont )
    {
        /* <b/> presente = negrita (salvo val="0" explicito, poco comun) */
        int bVal = 1;
        for( i = 0; i < n; i++ )
            if( strcmp( a[i].szName, "val" ) == 0 && strcmp( a[i].szValue, "0" ) == 0 )
                bVal = 0;
        st->iCurFontBold = bVal;
    }
    else if( strcmp( szTag, "color" ) == 0 && st->bInFont )
    {
        for( i = 0; i < n; i++ )
            if( strcmp( a[i].szName, "rgb" ) == 0 )
                st->iCurFontColor = parse_argb_hex( a[i].szValue );
    }
    else if( strcmp( szTag, "name" ) == 0 && st->bInFont )
    {
        for( i = 0; i < n; i++ )
            if( strcmp( a[i].szName, "val" ) == 0 )
                strncpy( st->szCurFontName, a[i].szValue, sizeof( st->szCurFontName ) - 1 );
    }
    else if( strcmp( szTag, "sz" ) == 0 && st->bInFont )
    {
        for( i = 0; i < n; i++ )
            if( strcmp( a[i].szName, "val" ) == 0 )
                st->dCurFontSize = atof( a[i].szValue );
    }
    else if( strcmp( szTag, "fill" ) == 0 && st->bInFills )
    {
        st->bCurFillIsSolid = 0;
        st->iCurFillColor    = -1;
    }
    else if( strcmp( szTag, "patternFill" ) == 0 && st->bInFills )
    {
        st->bInPatternFill = 1;
        for( i = 0; i < n; i++ )
            if( strcmp( a[i].szName, "patternType" ) == 0 && strcmp( a[i].szValue, "solid" ) == 0 )
                st->bCurFillIsSolid = 1;
    }
    else if( strcmp( szTag, "fgColor" ) == 0 && st->bInPatternFill && st->bCurFillIsSolid )
    {
        for( i = 0; i < n; i++ )
            if( strcmp( a[i].szName, "rgb" ) == 0 )
                st->iCurFillColor = parse_argb_hex( a[i].szValue );
    }
}
static void styles_end( void * ud, const char * szTag )
{
    STYLES_STATE * st = (STYLES_STATE *) ud;
    XLSX_WORKBOOK * pWb = st->pWb;

    if( strcmp( szTag, "numFmts" ) == 0 ) st->bInNumFmts = 0;
    else if( strcmp( szTag, "cellXfs" ) == 0 ) st->bInCellXfs = 0;
    else if( strcmp( szTag, "fonts" ) == 0 ) st->bInFonts = 0;
    else if( strcmp( szTag, "fills" ) == 0 ) st->bInFills = 0;
    else if( strcmp( szTag, "patternFill" ) == 0 ) st->bInPatternFill = 0;
    else if( strcmp( szTag, "xf" ) == 0 && st->bInXf )
    {
        commit_pending_xf( st );   /* <xf ...>...</xf> con hijos: recien ahora */
        st->bInXf = 0;
    }
    else if( strcmp( szTag, "font" ) == 0 && st->bInFonts )
    {
        if( pWb->iFontCount >= st->iFontCap )
        {
            st->iFontCap *= 2;
            pWb->pFontBold  = (int *) realloc( pWb->pFontBold, sizeof(int) * st->iFontCap );
            pWb->pFontColor = (int *) realloc( pWb->pFontColor, sizeof(int) * st->iFontCap );
            pWb->pFontName  = (char **) realloc( pWb->pFontName, sizeof(char*) * st->iFontCap );
            pWb->pFontSize  = (double *) realloc( pWb->pFontSize, sizeof(double) * st->iFontCap );
        }
        pWb->pFontBold[ pWb->iFontCount ]  = st->iCurFontBold;
        pWb->pFontColor[ pWb->iFontCount ] = st->iCurFontColor;
        pWb->pFontName[ pWb->iFontCount ]  = xstrdup( st->szCurFontName );
        pWb->pFontSize[ pWb->iFontCount ]  = st->dCurFontSize;
        pWb->iFontCount++;
        st->bInFont = 0;
    }
    else if( strcmp( szTag, "fill" ) == 0 && st->bInFills )
    {
        if( pWb->iFillCount >= st->iFillCap )
        {
            st->iFillCap *= 2;
            pWb->pFillColor = (int *) realloc( pWb->pFillColor, sizeof(int) * st->iFillCap );
        }
        pWb->pFillColor[ pWb->iFillCount ] = st->bCurFillIsSolid ? st->iCurFillColor : -1;
        pWb->iFillCount++;
    }
}
static void styles_text( void * ud, const char * szText ) { (void) ud; (void) szText; }

static void parse_styles( char * pXml, XLSX_WORKBOOK * pWb )
{
    STYLES_STATE  st;
    XML_CALLBACKS cb;

    st.pWb = pWb;
    st.bInNumFmts = 0;
    st.bInCellXfs = 0;
    st.iCustomCap = 16;
    st.iCellXfCap = 16;
    st.bInXf = 0;
    st.bInFonts = 0;
    st.bInFont  = 0;
    st.iFontCap = 16;
    st.bInFills = 0;
    st.bInPatternFill  = 0;
    st.bCurFillIsSolid = 0;
    st.iCurFillColor   = -1;
    st.iFillCap = 16;

    pWb->pCustomNumFmtIds   = (int *) malloc( sizeof(int) * st.iCustomCap );
    pWb->pCustomNumFmtCodes = (char **) malloc( sizeof(char*) * st.iCustomCap );
    pWb->iCustomNumFmtCount = 0;
    pWb->pCellXfNumFmtIds   = (int *) malloc( sizeof(int) * st.iCellXfCap );
    pWb->pCellXfFontIds     = (int *) malloc( sizeof(int) * st.iCellXfCap );
    pWb->pCellXfFillIds     = (int *) malloc( sizeof(int) * st.iCellXfCap );
    pWb->pCellXfAligns      = (int *) malloc( sizeof(int) * st.iCellXfCap );
    pWb->iCellXfCount       = 0;
    pWb->pFontBold  = (int *) malloc( sizeof(int) * st.iFontCap );
    pWb->pFontColor = (int *) malloc( sizeof(int) * st.iFontCap );
    pWb->pFontName  = (char **) malloc( sizeof(char*) * st.iFontCap );
    pWb->pFontSize  = (double *) malloc( sizeof(double) * st.iFontCap );
    pWb->iFontCount = 0;
    pWb->pFillColor = (int *) malloc( sizeof(int) * st.iFillCap );
    pWb->iFillCount = 0;

    cb.fnStart = styles_start;
    cb.fnEnd   = styles_end;
    cb.fnText  = styles_text;
    cb.pUserData = &st;

    xml_parse( pXml, &cb );
}

/* ================================================================ */
/* PASO 4: sheetN.xml -> celdas                                     */
/* ================================================================ */
typedef struct
{
    XLSX_SHEET *    pSheet;
    XLSX_WORKBOOK * pWb;
    int      iCurRow, iCurCol;
    int      iCurStyle;   /* atributo s="N" de <c> -- indice en cellXfs, para decimales */
    char     szCurType[16];
    int      bInV, bInT, bInF;
    STRBUF   buf;    /* acumula el contenido de <v> o <t> */
    STRBUF   bufF;   /* acumula el contenido de <f> (formula), si hay */
} SHEET_STATE;

static void append_cell( XLSX_SHEET * pSheet, int iRow, int iCol, XLSX_CELLTYPE eType,
                          const char * szText, double dNumber, const char * szFormula, int iStyleIdx )
{
    XLSX_CELL * pC;
    if( pSheet->iCellCount >= pSheet->iCellCapacity )
    {
        pSheet->iCellCapacity = pSheet->iCellCapacity ? pSheet->iCellCapacity * 2 : 64;
        pSheet->pCells = (XLSX_CELL *) realloc( pSheet->pCells,
                              sizeof( XLSX_CELL ) * pSheet->iCellCapacity );
    }
    pC = &pSheet->pCells[ pSheet->iCellCount ];
    pC->iRow    = iRow;
    pC->iCol    = iCol;
    pC->eType   = eType;
    pC->szText  = xstrdup( szText );
    pC->dNumber = dNumber;
    pC->szFormula = ( szFormula && szFormula[0] ) ? xstrdup( szFormula ) : NULL;
    pC->iStyleIdx = iStyleIdx;
    pSheet->iCellCount++;

    if( iRow > pSheet->iMaxRow ) pSheet->iMaxRow = iRow;
    if( iCol > pSheet->iMaxCol ) pSheet->iMaxCol = iCol;
}

static void sheet_start( void * ud, const char * szTag, XML_ATTR * a, int n, int self )
{
    SHEET_STATE * st = (SHEET_STATE *) ud;
    int i;
    (void) self;

    if( strcmp( szTag, "row" ) == 0 )
    {
        int    iRowNum = 0;
        double dHt = -1.0;
        for( i = 0; i < n; i++ )
        {
            if( strcmp( a[i].szName, "r" ) == 0 )
                iRowNum = atoi( a[i].szValue );
            else if( strcmp( a[i].szName, "ht" ) == 0 )
                dHt = atof( a[i].szValue );
        }
        if( iRowNum > 0 && dHt >= 0.0 )
        {
            XLSX_SHEET * pS = st->pSheet;
            if( pS->iRowHeightCount >= pS->iRowHeightCapacity )
            {
                pS->iRowHeightCapacity = pS->iRowHeightCapacity ? pS->iRowHeightCapacity * 2 : 16;
                pS->pRowHeights = (XLSX_ROWHEIGHT *) realloc( pS->pRowHeights,
                                       sizeof( XLSX_ROWHEIGHT ) * pS->iRowHeightCapacity );
            }
            pS->pRowHeights[ pS->iRowHeightCount ].iRow = iRowNum;
            pS->pRowHeights[ pS->iRowHeightCount ].dHeightPts = dHt;
            pS->iRowHeightCount++;
        }
    }
    else if( strcmp( szTag, "c" ) == 0 )
    {
        st->iCurRow = 0; st->iCurCol = 0;
        st->iCurStyle = 0;
        st->szCurType[0] = '\0';
        sb_reset( &st->buf );
        sb_reset( &st->bufF );
        for( i = 0; i < n; i++ )
        {
            if( strcmp( a[i].szName, "r" ) == 0 )
                xlsx_ref_to_rowcol( a[i].szValue, &st->iCurRow, &st->iCurCol );
            else if( strcmp( a[i].szName, "t" ) == 0 )
                strncpy( st->szCurType, a[i].szValue, sizeof( st->szCurType ) - 1 );
            else if( strcmp( a[i].szName, "s" ) == 0 )
                st->iCurStyle = atoi( a[i].szValue );
        }
    }
    else if( strcmp( szTag, "v" ) == 0 )
    {
        st->bInV = 1;
    }
    else if( strcmp( szTag, "t" ) == 0 )
    {
        st->bInT = 1;
    }
    else if( strcmp( szTag, "f" ) == 0 )
    {
        st->bInF = 1;
    }
    else if( strcmp( szTag, "mergeCell" ) == 0 )
    {
        const char * szRef = NULL;
        for( i = 0; i < n; i++ )
            if( strcmp( a[i].szName, "ref" ) == 0 )
                szRef = a[i].szValue;

        if( szRef )
        {
            char szBuf[ 32 ];
            char * pColon;
            int    iR1 = 0, iC1 = 0, iR2 = 0, iC2 = 0;

            strncpy( szBuf, szRef, sizeof( szBuf ) - 1 );
            szBuf[ sizeof( szBuf ) - 1 ] = '\0';
            pColon = strchr( szBuf, ':' );

            if( pColon )
            {
                *pColon = '\0';
                xlsx_ref_to_rowcol( szBuf, &iR1, &iC1 );
                xlsx_ref_to_rowcol( pColon + 1, &iR2, &iC2 );
            }
            else
            {
                xlsx_ref_to_rowcol( szBuf, &iR1, &iC1 );
                iR2 = iR1; iC2 = iC1;
            }

            if( iR1 > 0 && iC1 > 0 && iR2 > 0 && iC2 > 0 )
            {
                XLSX_SHEET * pS = st->pSheet;
                if( pS->iMergeCount >= pS->iMergeCapacity )
                {
                    pS->iMergeCapacity = pS->iMergeCapacity ? pS->iMergeCapacity * 2 : 8;
                    pS->pMerges = (XLSX_MERGE *) realloc( pS->pMerges,
                                       sizeof( XLSX_MERGE ) * pS->iMergeCapacity );
                }
                pS->pMerges[ pS->iMergeCount ].iRow1 = iR1;
                pS->pMerges[ pS->iMergeCount ].iCol1 = iC1;
                pS->pMerges[ pS->iMergeCount ].iRow2 = iR2;
                pS->pMerges[ pS->iMergeCount ].iCol2 = iC2;
                pS->iMergeCount++;
            }
        }
    }
    else if( strcmp( szTag, "col" ) == 0 )
    {
        int    iMin = 0, iMax = 0;
        double dWidth = -1.0;
        int    bHasWidth = 0;

        for( i = 0; i < n; i++ )
        {
            if( strcmp( a[i].szName, "min" ) == 0 )
                iMin = atoi( a[i].szValue );
            else if( strcmp( a[i].szName, "max" ) == 0 )
                iMax = atoi( a[i].szValue );
            else if( strcmp( a[i].szName, "width" ) == 0 )
            {
                dWidth = atof( a[i].szValue );
                bHasWidth = 1;
            }
        }

        if( bHasWidth && iMin > 0 && iMax > 0 )
        {
            XLSX_SHEET * pS = st->pSheet;
            if( pS->iColWidthCount >= pS->iColWidthCapacity )
            {
                pS->iColWidthCapacity = pS->iColWidthCapacity ? pS->iColWidthCapacity * 2 : 8;
                pS->pColWidths = (XLSX_COLWIDTH *) realloc( pS->pColWidths,
                                     sizeof( XLSX_COLWIDTH ) * pS->iColWidthCapacity );
            }
            pS->pColWidths[ pS->iColWidthCount ].iColMin = iMin;
            pS->pColWidths[ pS->iColWidthCount ].iColMax = iMax;
            pS->pColWidths[ pS->iColWidthCount ].dWidth  = dWidth;
            pS->iColWidthCount++;
        }
    }
}

static void sheet_end( void * ud, const char * szTag )
{
    SHEET_STATE * st = (SHEET_STATE *) ud;

    if( strcmp( szTag, "v" ) == 0 )
    {
        st->bInV = 0;
    }
    else if( strcmp( szTag, "t" ) == 0 )
    {
        st->bInT = 0;
    }
    else if( strcmp( szTag, "f" ) == 0 )
    {
        st->bInF = 0;
    }
    else if( strcmp( szTag, "c" ) == 0 )
    {
        if( st->iCurRow > 0 && st->iCurCol > 0 && ( st->buf.len > 0 || st->bufF.len > 0 ) )
        {
            const char * szF = ( st->bufF.len > 0 ) ? st->bufF.data : NULL;

            if( strcmp( st->szCurType, "s" ) == 0 )
            {
                int iIdx = atoi( st->buf.data );
                const char * szStr = ( iIdx >= 0 && iIdx < st->pWb->iSharedStringCount )
                                      ? st->pWb->pSharedStrings[ iIdx ] : "";
                append_cell( st->pSheet, st->iCurRow, st->iCurCol, XLCT_STRING, szStr, 0.0, szF, st->iCurStyle );
            }
            else if( strcmp( st->szCurType, "inlineStr" ) == 0 || strcmp( st->szCurType, "str" ) == 0 )
            {
                append_cell( st->pSheet, st->iCurRow, st->iCurCol, XLCT_STRING, st->buf.data, 0.0, szF, st->iCurStyle );
            }
            else if( strcmp( st->szCurType, "b" ) == 0 )
            {
                double d = atof( st->buf.data );
                append_cell( st->pSheet, st->iCurRow, st->iCurCol, XLCT_BOOL,
                             d != 0.0 ? "TRUE" : "FALSE", d, szF, st->iCurStyle );
            }
            else if( strcmp( st->szCurType, "e" ) == 0 )
            {
                append_cell( st->pSheet, st->iCurRow, st->iCurCol, XLCT_ERROR, st->buf.data, 0.0, szF, st->iCurStyle );
            }
            else   /* numero (t ausente o t="n"), o formula sin valor cacheado */
            {
                double d = atof( st->buf.data );
                char   szFormatted[ 64 ];
                const char * szFinal = st->buf.data;

                /* Buscar cuantos decimales indica el estilo de esta celda
                   (styles.xml) y reformatear el numero si corresponde --
                   el <v> crudo del XML puede tener mas o menos precision
                   que lo que Excel realmente muestra. No se toca si el
                   formato es de fecha/hora (fuera de alcance) o si no se
                   pudo resolver el numFmtId. */
                if( st->iCurStyle >= 0 && st->iCurStyle < st->pWb->iCellXfCount )
                {
                    int          iNumFmtId = st->pWb->pCellXfNumFmtIds[ st->iCurStyle ];
                    const char * szFmtCode = resolve_numfmt_code( st->pWb, iNumFmtId );

                    if( szFmtCode && ! format_is_date_or_time( szFmtCode ) )
                    {
                        int iDecimals = format_decimal_places( szFmtCode );
                        if( iDecimals >= 0 )
                        {
                            sprintf( szFormatted, "%.*f", iDecimals, d );
                            szFinal = szFormatted;
                        }
                    }
                }

                append_cell( st->pSheet, st->iCurRow, st->iCurCol, XLCT_NUMBER, szFinal, d, szF, st->iCurStyle );
            }
        }
    }
}

static void sheet_text( void * ud, const char * szText )
{
    SHEET_STATE * st = (SHEET_STATE *) ud;
    if( st->bInV || st->bInT )
        sb_append( &st->buf, szText );
    else if( st->bInF )
        sb_append( &st->bufF, szText );
}

static void parse_sheet_xml( char * pXml, XLSX_SHEET * pSheet, XLSX_WORKBOOK * pWb )
{
    SHEET_STATE   st;
    XML_CALLBACKS cb;

    st.pSheet = pSheet;
    st.pWb    = pWb;
    st.bInV = 0; st.bInT = 0; st.bInF = 0;
    sb_init( &st.buf );
    sb_init( &st.bufF );

    cb.fnStart = sheet_start;
    cb.fnEnd   = sheet_end;
    cb.fnText  = sheet_text;
    cb.pUserData = &st;

    xml_parse( pXml, &cb );
    sb_free( &st.buf );
    sb_free( &st.bufF );
}

/* ================================================================ */
/* PASO 5: indice hash de celdas (fila,col) -> puntero a XLSX_CELL   */
/* ================================================================ */
typedef struct
{
    int bUsed;
    int iRow;
    int iCol;
    int iCellIdx;   /* indice dentro de pSheet->pCells */
} CELL_INDEX_SLOT;

static unsigned long hash_rowcol( int iRow, int iCol )
{
    /* combinacion tipo Knuth, no necesita ser una clave unica: los choques
       se resuelven comparando fila/col reales al recuperar el slot */
    unsigned long h = (unsigned long) iRow * 2654435761UL;
    h ^= (unsigned long) iCol * 2246822519UL;
    return h;
}

static int next_pow2( int n )
{
    int p = 16;
    while( p < n ) p *= 2;
    return p;
}

static void build_cell_index( XLSX_SHEET * pSheet )
{
    int iSize = next_pow2( pSheet->iCellCount * 2 );
    CELL_INDEX_SLOT * pTable = (CELL_INDEX_SLOT *) calloc( iSize, sizeof( CELL_INDEX_SLOT ) );
    int i;

    for( i = 0; i < pSheet->iCellCount; i++ )
    {
        unsigned long h = hash_rowcol( pSheet->pCells[i].iRow, pSheet->pCells[i].iCol );
        int iSlot = (int) ( h & (unsigned long) ( iSize - 1 ) );

        while( pTable[ iSlot ].bUsed )   /* linear probing */
            iSlot = ( iSlot + 1 ) & ( iSize - 1 );

        pTable[ iSlot ].bUsed    = 1;
        pTable[ iSlot ].iRow     = pSheet->pCells[i].iRow;
        pTable[ iSlot ].iCol     = pSheet->pCells[i].iCol;
        pTable[ iSlot ].iCellIdx = i;
    }

    pSheet->pIndex     = pTable;
    pSheet->iIndexSize = iSize;
}

/* ================================================================ */
/* PASO 6: carga perezosa -- parsea el XML de una hoja recien la     */
/* primera vez que se le pide algun dato (fila, columna o celda)     */
/* ================================================================ */
static void ensure_sheet_loaded( XLSX_WORKBOOK * pWb, int iSheetIdx )
{
    XLSX_SHEET * pSheet;
    char *       pSheetXml;

    if( iSheetIdx < 0 || iSheetIdx >= pWb->iSheetCount ) return;
    pSheet = &pWb->pSheets[ iSheetIdx ];
    if( pSheet->bLoaded ) return;

    pSheet->bLoaded = 1;   /* marcar ANTES de parsear: si la hoja viene vacia
                              (sin szZipPath) no queremos reintentar en cada
                              llamada */
#ifdef XLSXCORE_DEBUG
    fprintf( stderr, "[xlsxcore] parseando hoja %d (\"%s\") bajo demanda\n",
             iSheetIdx, pSheet->szName );
#endif
    if( ! pSheet->szZipPath || ! pSheet->szZipPath[0] ) return;

    pSheetXml = read_zip_text( (ZIP_FILE *) pWb->pZipHandle, pSheet->szZipPath );
    if( pSheetXml )
    {
        parse_sheet_xml( pSheetXml, pSheet, pWb );
        free( pSheetXml );
    }
}

/* ================================================================ */
/* API publica                                                       */
/* ================================================================ */
XLSX_WORKBOOK * xlsx_open( const char * szPath )
{
    ZIP_FILE *      pZip;
    XLSX_WORKBOOK * pWb;
    char *          pWorkbookXml;
    char *          pRelsXml;
    char *          pSstXml;
    char *          pStylesXml;
    WBX_STATE       wbx;
    RELS_STATE      rels;
    XML_CALLBACKS   cb;
    int             i;

    pZip = zip_open( szPath );
    if( ! pZip ) return NULL;

    pWb = (XLSX_WORKBOOK *) calloc( 1, sizeof( XLSX_WORKBOOK ) );
    pWb->pZipHandle = pZip;

    /* --- sharedStrings.xml (puede no existir si no hay texto alguno) --- */
    pSstXml = read_zip_text( pZip, "xl/sharedStrings.xml" );
    if( pSstXml )
    {
        parse_shared_strings( pSstXml, pWb );
        free( pSstXml );
    }
    else
    {
        pWb->pSharedStrings = NULL;
        pWb->iSharedStringCount = 0;
    }

    /* --- styles.xml (decimales por celda; puede no existir) --- */
    pStylesXml = read_zip_text( pZip, "xl/styles.xml" );
    if( pStylesXml )
    {
        parse_styles( pStylesXml, pWb );
        free( pStylesXml );
    }
    else
    {
        pWb->pCellXfNumFmtIds = NULL;
        pWb->pCellXfFontIds = NULL;
        pWb->pCellXfFillIds = NULL;
        pWb->pCellXfAligns = NULL;
        pWb->iCellXfCount = 0;
        pWb->pCustomNumFmtIds = NULL;
        pWb->pCustomNumFmtCodes = NULL;
        pWb->iCustomNumFmtCount = 0;
        pWb->pFontBold = NULL;
        pWb->pFontColor = NULL;
        pWb->pFontName = NULL;
        pWb->pFontSize = NULL;
        pWb->iFontCount = 0;
        pWb->pFillColor = NULL;
        pWb->iFillCount = 0;
    }

    /* --- workbook.xml: lista de hojas en orden --- */
    pWorkbookXml = read_zip_text( pZip, "xl/workbook.xml" );
    if( ! pWorkbookXml ) { xlsx_close( pWb ); return NULL; }

    wbx.iCap = 16; wbx.iCount = 0;
    wbx.pArr = (WB_SHEET_REF *) malloc( sizeof( WB_SHEET_REF ) * wbx.iCap );
    cb.fnStart = wbx_start; cb.fnEnd = wbx_end; cb.fnText = wbx_text; cb.pUserData = &wbx;
    xml_parse( pWorkbookXml, &cb );
    free( pWorkbookXml );

    /* --- rels: rId -> ruta fisica --- */
    pRelsXml = read_zip_text( pZip, "xl/_rels/workbook.xml.rels" );
    rels.iCap = 16; rels.iCount = 0;
    rels.pArr = (REL_ENTRY *) malloc( sizeof( REL_ENTRY ) * rels.iCap );
    if( pRelsXml )
    {
        cb.fnStart = rel_start; cb.fnEnd = rel_end; cb.fnText = rel_text; cb.pUserData = &rels;
        xml_parse( pRelsXml, &cb );
        free( pRelsXml );
    }

    /* --- guardar referencia a cada hoja (SIN parsear su XML todavia) --- */
    pWb->iSheetCount = wbx.iCount;
    pWb->pSheets = (XLSX_SHEET *) calloc( wbx.iCount, sizeof( XLSX_SHEET ) );

    for( i = 0; i < wbx.iCount; i++ )
    {
        int j;
        char szTarget[256] = "";
        char szZipPath[300] = "";

        for( j = 0; j < rels.iCount; j++ )
        {
            if( strcmp( rels.pArr[j].szId, wbx.pArr[i].szRid ) == 0 )
            {
                strcpy( szTarget, rels.pArr[j].szTarget );
                break;
            }
        }

        pWb->pSheets[i].szName = xstrdup( wbx.pArr[i].szName );
        pWb->pSheets[i].bLoaded = 0;
        pWb->pSheets[i].iMaxRow = 0;
        pWb->pSheets[i].iMaxCol = 0;
        pWb->pSheets[i].pCells  = NULL;
        pWb->pSheets[i].iCellCount = 0;
        pWb->pSheets[i].iCellCapacity = 0;
        pWb->pSheets[i].pIndex  = NULL;
        pWb->pSheets[i].iIndexSize = 0;

        if( szTarget[0] )
            build_zip_path( szTarget, szZipPath, sizeof( szZipPath ) );

        pWb->pSheets[i].szZipPath = xstrdup( szZipPath );   /* puede quedar "" */
    }

    free( wbx.pArr );
    free( rels.pArr );

    /* El zip se mantiene ABIERTO: cada hoja se parsea recien cuando se
       accede a ella por primera vez (ver ensure_sheet_loaded). */
    return pWb;
}

void xlsx_close( XLSX_WORKBOOK * pWb )
{
    int i, j;
    if( ! pWb ) return;

    for( i = 0; i < pWb->iSheetCount; i++ )
    {
        for( j = 0; j < pWb->pSheets[i].iCellCount; j++ )
        {
            free( pWb->pSheets[i].pCells[j].szText );
            if( pWb->pSheets[i].pCells[j].szFormula )
                free( pWb->pSheets[i].pCells[j].szFormula );
        }
        free( pWb->pSheets[i].pCells );
        free( pWb->pSheets[i].szName );
        free( pWb->pSheets[i].szZipPath );
        if( pWb->pSheets[i].pIndex )
            free( pWb->pSheets[i].pIndex );
        if( pWb->pSheets[i].pMerges )
            free( pWb->pSheets[i].pMerges );
        if( pWb->pSheets[i].pColWidths )
            free( pWb->pSheets[i].pColWidths );
        if( pWb->pSheets[i].pRowHeights )
            free( pWb->pSheets[i].pRowHeights );
    }
    free( pWb->pSheets );

    for( i = 0; i < pWb->iSharedStringCount; i++ )
        free( pWb->pSharedStrings[i] );
    free( pWb->pSharedStrings );

    for( i = 0; i < pWb->iCustomNumFmtCount; i++ )
        free( pWb->pCustomNumFmtCodes[i] );
    free( pWb->pCustomNumFmtCodes );
    free( pWb->pCustomNumFmtIds );
    free( pWb->pCellXfNumFmtIds );
    free( pWb->pCellXfFontIds );
    free( pWb->pCellXfFillIds );
    free( pWb->pCellXfAligns );
    free( pWb->pFontBold );
    free( pWb->pFontColor );
    if( pWb->pFontName )
    {
        for( i = 0; i < pWb->iFontCount; i++ )
            free( pWb->pFontName[i] );
        free( pWb->pFontName );
    }
    free( pWb->pFontSize );
    free( pWb->pFillColor );

    if( pWb->pZipHandle )
        zip_close( (ZIP_FILE *) pWb->pZipHandle );

    free( pWb );
}

int xlsx_sheet_count( XLSX_WORKBOOK * pWb ) { return pWb->iSheetCount; }

const char * xlsx_sheet_name( XLSX_WORKBOOK * pWb, int iSheetIdx )
{
    if( iSheetIdx < 0 || iSheetIdx >= pWb->iSheetCount ) return "";
    return pWb->pSheets[ iSheetIdx ].szName;
}

int xlsx_max_row( XLSX_WORKBOOK * pWb, int iSheetIdx )
{
    if( iSheetIdx < 0 || iSheetIdx >= pWb->iSheetCount ) return 0;
    ensure_sheet_loaded( pWb, iSheetIdx );
    return pWb->pSheets[ iSheetIdx ].iMaxRow;
}
int xlsx_max_col( XLSX_WORKBOOK * pWb, int iSheetIdx )
{
    if( iSheetIdx < 0 || iSheetIdx >= pWb->iSheetCount ) return 0;
    ensure_sheet_loaded( pWb, iSheetIdx );
    return pWb->pSheets[ iSheetIdx ].iMaxCol;
}

static XLSX_CELL * find_cell( XLSX_WORKBOOK * pWb, int iSheetIdx, int iRow, int iCol )
{
    XLSX_SHEET *      pS;
    CELL_INDEX_SLOT * pTable;
    int               iSlot;
    unsigned long     h;

    if( iSheetIdx < 0 || iSheetIdx >= pWb->iSheetCount ) return NULL;

    ensure_sheet_loaded( pWb, iSheetIdx );
    pS = &pWb->pSheets[ iSheetIdx ];

    if( pS->iCellCount == 0 ) return NULL;
    if( ! pS->pIndex ) build_cell_index( pS );

    pTable = (CELL_INDEX_SLOT *) pS->pIndex;
    h = hash_rowcol( iRow, iCol );
    iSlot = (int) ( h & (unsigned long) ( pS->iIndexSize - 1 ) );

    while( pTable[ iSlot ].bUsed )
    {
        if( pTable[ iSlot ].iRow == iRow && pTable[ iSlot ].iCol == iCol )
            return &pS->pCells[ pTable[ iSlot ].iCellIdx ];
        iSlot = ( iSlot + 1 ) & ( pS->iIndexSize - 1 );
    }
    return NULL;
}

const char * xlsx_cell_text( XLSX_WORKBOOK * pWb, int iSheetIdx, int iRow, int iCol )
{
    XLSX_CELL * pC = find_cell( pWb, iSheetIdx, iRow, iCol );
    return pC ? pC->szText : "";
}

XLSX_CELLTYPE xlsx_cell_type( XLSX_WORKBOOK * pWb, int iSheetIdx, int iRow, int iCol )
{
    XLSX_CELL * pC = find_cell( pWb, iSheetIdx, iRow, iCol );
    return pC ? pC->eType : XLCT_EMPTY;
}

const char * xlsx_cell_formula( XLSX_WORKBOOK * pWb, int iSheetIdx, int iRow, int iCol )
{
    XLSX_CELL * pC = find_cell( pWb, iSheetIdx, iRow, iCol );
    return ( pC && pC->szFormula ) ? pC->szFormula : "";
}

int xlsx_cell_colspan( XLSX_WORKBOOK * pWb, int iSheetIdx, int iRow, int iCol )
{
    XLSX_SHEET * pS;
    int i;

    if( iSheetIdx < 0 || iSheetIdx >= pWb->iSheetCount ) return 1;
    ensure_sheet_loaded( pWb, iSheetIdx );
    pS = &pWb->pSheets[ iSheetIdx ];

    for( i = 0; i < pS->iMergeCount; i++ )
    {
        if( pS->pMerges[i].iRow1 == iRow && pS->pMerges[i].iCol1 == iCol )
            return pS->pMerges[i].iCol2 - pS->pMerges[i].iCol1 + 1;
    }
    return 1;
}

int xlsx_cell_rowspan( XLSX_WORKBOOK * pWb, int iSheetIdx, int iRow, int iCol )
{
    XLSX_SHEET * pS;
    int i;

    if( iSheetIdx < 0 || iSheetIdx >= pWb->iSheetCount ) return 1;
    ensure_sheet_loaded( pWb, iSheetIdx );
    pS = &pWb->pSheets[ iSheetIdx ];

    for( i = 0; i < pS->iMergeCount; i++ )
    {
        if( pS->pMerges[i].iRow1 == iRow && pS->pMerges[i].iCol1 == iCol )
            return pS->pMerges[i].iRow2 - pS->pMerges[i].iRow1 + 1;
    }
    return 1;
}

/* Formula estandar de Excel para convertir "unidades de caracter" a
   pixeles, para la fuente default (Calibri 11 en Excel moderno), cuyo
   "Maximum Digit Width" (MDW) es 7 pixeles:
       pixeles = Truncate( ( (256*ancho + Truncate(128/MDW)) / 256 ) * MDW )
   Referencia: ECMA-376 y documentacion de openpyxl/xlsxwriter sobre el
   calculo de anchos de columna. No es exacto para otras fuentes/tamanios
   default, pero es la aproximacion estandar que usan la mayoria de las
   herramientas. */
static int col_width_units_to_pixels( double dWidth )
{
    const int iMDW = 7;
    double    d = ( ( 256.0 * dWidth + (double)( 128 / iMDW ) ) / 256.0 ) * (double) iMDW;
    return (int) d;
}

int xlsx_col_width_px( XLSX_WORKBOOK * pWb, int iSheetIdx, int iCol )
{
    XLSX_SHEET * pS;
    int i;

    if( iSheetIdx < 0 || iSheetIdx >= pWb->iSheetCount ) return -1;
    ensure_sheet_loaded( pWb, iSheetIdx );
    pS = &pWb->pSheets[ iSheetIdx ];

    for( i = 0; i < pS->iColWidthCount; i++ )
    {
        if( iCol >= pS->pColWidths[i].iColMin && iCol <= pS->pColWidths[i].iColMax )
            return col_width_units_to_pixels( pS->pColWidths[i].dWidth );
    }
    return -1;
}

int xlsx_cell_bold( XLSX_WORKBOOK * pWb, int iSheetIdx, int iRow, int iCol )
{
    XLSX_CELL * pC = find_cell( pWb, iSheetIdx, iRow, iCol );
    int iFontId;

    if( ! pC ) return 0;
    if( pC->iStyleIdx < 0 || pC->iStyleIdx >= pWb->iCellXfCount ) return 0;

    iFontId = pWb->pCellXfFontIds[ pC->iStyleIdx ];
    if( iFontId < 0 || iFontId >= pWb->iFontCount ) return 0;

    return pWb->pFontBold[ iFontId ];
}

int xlsx_cell_font_color( XLSX_WORKBOOK * pWb, int iSheetIdx, int iRow, int iCol )
{
    XLSX_CELL * pC = find_cell( pWb, iSheetIdx, iRow, iCol );
    int iFontId;

    if( ! pC ) return -1;
    if( pC->iStyleIdx < 0 || pC->iStyleIdx >= pWb->iCellXfCount ) return -1;

    iFontId = pWb->pCellXfFontIds[ pC->iStyleIdx ];
    if( iFontId < 0 || iFontId >= pWb->iFontCount ) return -1;

    return pWb->pFontColor[ iFontId ];
}

int xlsx_cell_back_color( XLSX_WORKBOOK * pWb, int iSheetIdx, int iRow, int iCol )
{
    XLSX_CELL * pC = find_cell( pWb, iSheetIdx, iRow, iCol );
    int iFillId;

    if( ! pC ) return -1;
    if( pC->iStyleIdx < 0 || pC->iStyleIdx >= pWb->iCellXfCount ) return -1;

    iFillId = pWb->pCellXfFillIds[ pC->iStyleIdx ];
    if( iFillId < 0 || iFillId >= pWb->iFillCount ) return -1;

    return pWb->pFillColor[ iFillId ];
}

int xlsx_cell_align( XLSX_WORKBOOK * pWb, int iSheetIdx, int iRow, int iCol )
{
    XLSX_CELL * pC = find_cell( pWb, iSheetIdx, iRow, iCol );

    if( ! pC ) return 0;
    if( pC->iStyleIdx < 0 || pC->iStyleIdx >= pWb->iCellXfCount ) return 0;

    return pWb->pCellXfAligns[ pC->iStyleIdx ];
}

const char * xlsx_cell_font_name( XLSX_WORKBOOK * pWb, int iSheetIdx, int iRow, int iCol )
{
    XLSX_CELL * pC = find_cell( pWb, iSheetIdx, iRow, iCol );
    int iFontId;

    if( ! pC ) return "";
    if( pC->iStyleIdx < 0 || pC->iStyleIdx >= pWb->iCellXfCount ) return "";

    iFontId = pWb->pCellXfFontIds[ pC->iStyleIdx ];
    if( iFontId < 0 || iFontId >= pWb->iFontCount ) return "";

    return pWb->pFontName[ iFontId ] ? pWb->pFontName[ iFontId ] : "";
}

double xlsx_cell_font_size( XLSX_WORKBOOK * pWb, int iSheetIdx, int iRow, int iCol )
{
    XLSX_CELL * pC = find_cell( pWb, iSheetIdx, iRow, iCol );
    int iFontId;

    if( ! pC ) return -1.0;
    if( pC->iStyleIdx < 0 || pC->iStyleIdx >= pWb->iCellXfCount ) return -1.0;

    iFontId = pWb->pCellXfFontIds[ pC->iStyleIdx ];
    if( iFontId < 0 || iFontId >= pWb->iFontCount ) return -1.0;

    return pWb->pFontSize[ iFontId ];
}

int xlsx_row_height_px( XLSX_WORKBOOK * pWb, int iSheetIdx, int iRow )
{
    XLSX_SHEET * pS;
    int i;

    if( iSheetIdx < 0 || iSheetIdx >= pWb->iSheetCount ) return -1;
    ensure_sheet_loaded( pWb, iSheetIdx );
    pS = &pWb->pSheets[ iSheetIdx ];

    for( i = 0; i < pS->iRowHeightCount; i++ )
    {
        if( pS->pRowHeights[i].iRow == iRow )
            return (int) ( pS->pRowHeights[i].dHeightPts * 96.0 / 72.0 + 0.5 );
    }
    return -1;
}
