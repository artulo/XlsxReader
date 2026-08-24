/*--------------------------------------------------------------------------
  xlsxcore.h
  API publica del motor de lectura XLSX. Esta es la capa que se expone
  a Harbour via HB_FUNC (ver hbxlsx.c en el siguiente milestone).

  Modelo de datos: cada hoja se guarda como lista de celdas dispersa
  (no matriz densa), porque una hoja real puede tener rango declarado
  A1:Z100000 con muy pocas celdas realmente usadas.
--------------------------------------------------------------------------*/
#ifndef XLSXCORE_H
#define XLSXCORE_H

typedef enum
{
    XLCT_EMPTY = 0,
    XLCT_STRING,
    XLCT_NUMBER,
    XLCT_BOOL,
    XLCT_ERROR
} XLSX_CELLTYPE;

typedef struct _XLSX_CELL
{
    int             iRow;      /* base 1, como en Excel */
    int             iCol;      /* base 1 (A=1, B=2, ...) */
    XLSX_CELLTYPE   eType;
    char *          szText;    /* representacion textual siempre disponible */
    double          dNumber;   /* valido si eType == XLCT_NUMBER */
    char *          szFormula; /* NULL o "" si la celda no tiene formula;
                                   si la tiene, es el texto SIN el "=" inicial
                                   (tal como lo guarda OOXML dentro de <f>) */
    int             iStyleIdx; /* atributo s="N" de <c> -- indice en cellXfs,
                                   para consultar negrita/colores bajo demanda */
} XLSX_CELL;

typedef struct _XLSX_MERGE
{
    int iRow1, iCol1;   /* esquina superior izquierda (base 1) -- la "ancla" */
    int iRow2, iCol2;   /* esquina inferior derecha (base 1) */
} XLSX_MERGE;

typedef struct _XLSX_COLWIDTH
{
    int    iColMin, iColMax;  /* rango de columnas que cubre (base 1, inclusive) */
    double dWidth;            /* en "unidades de caracter" de Excel, tal como en el XML */
} XLSX_COLWIDTH;

typedef struct _XLSX_ROWHEIGHT
{
    int    iRow;        /* base 1 */
    double dHeightPts;  /* altura en PUNTOS, tal como esta en el atributo ht="" del XML */
} XLSX_ROWHEIGHT;

typedef struct _XLSX_SHEET
{
    char *        szName;
    char *        szZipPath;      /* ruta dentro del zip, ej "xl/worksheets/sheet1.xml" */
    int           bLoaded;        /* 0 = todavia no se parseo su XML */
    int           iMaxRow;
    int           iMaxCol;
    XLSX_CELL *   pCells;
    int           iCellCount;
    int           iCellCapacity;
    void *        pIndex;         /* tabla hash (CELL_INDEX_SLOT*), construida bajo demanda */
    int           iIndexSize;     /* tamanio de la tabla (potencia de 2), 0 si no construida */
    XLSX_MERGE *  pMerges;        /* rangos de celdas fusionadas (<mergeCells> del XML) */
    int           iMergeCount;
    int           iMergeCapacity;
    XLSX_COLWIDTH * pColWidths;   /* anchos de columna (<cols><col .../></cols> del XML) */
    int           iColWidthCount;
    int           iColWidthCapacity;
    XLSX_ROWHEIGHT * pRowHeights; /* altura de fila (<row ht=".."/> del XML) */
    int           iRowHeightCount;
    int           iRowHeightCapacity;
} XLSX_SHEET;

typedef struct _XLSX_WORKBOOK
{
    void *        pZipHandle;      /* ZIP_FILE* interno, se mantiene abierto para carga perezosa */
    XLSX_SHEET *  pSheets;
    int           iSheetCount;
    char **       pSharedStrings;
    int           iSharedStringCount;

    /* xl/styles.xml: para saber cuantos decimales mostrar segun el
       formato de numero aplicado a cada celda (numFmtId de cellXfs,
       resuelto contra numFmts personalizados o los formatos built-in
       de Excel). Ver xlsxcore.c, seccion "PASO 3.5". */
    int *         pCellXfNumFmtIds;    /* indexado por el atributo s="N" de <c> */
    int           iCellXfCount;
    int *         pCellXfFontIds;      /* fontId de cada cellXf (misma indexacion) */
    int *         pCellXfFillIds;      /* fillId de cada cellXf (misma indexacion) */
    int *         pCellXfAligns;       /* 0=sin especificar 1=izq 2=centro 3=der (misma indexacion) */
    int *         pCustomNumFmtIds;    /* numFmtId de cada formato personalizado */
    char **       pCustomNumFmtCodes;  /* codigo de formato correspondiente */
    int           iCustomNumFmtCount;

    /* <fonts> de styles.xml -- negrita, color, nombre y tamanio por fuente */
    int *         pFontBold;      /* 1 = negrita, 0 = normal */
    int *         pFontColor;     /* 0xRRGGBB, o -1 si no definido (color por defecto) */
    char **       pFontName;      /* nombre de la tipografia (<name val="Arial"/>), "" si no vino */
    double *      pFontSize;      /* tamanio en puntos (<sz val="11"/>), -1 si no vino */
    int           iFontCount;

    /* <fills> de styles.xml -- color de fondo por relleno */
    int *         pFillColor;     /* 0xRRGGBB, o -1 si no es relleno solido/no definido */
    int           iFillCount;
} XLSX_WORKBOOK;

/* Abre el .xlsx: lee workbook.xml + rels + sharedStrings.xml (liviano),
   pero NO parsea el contenido de las hojas todavia -- eso se hace la
   primera vez que se pide una celda/fila/columna de cada hoja
   (carga perezosa, ver ensure_sheet_loaded en xlsxcore.c). El zip queda
   abierto mientras el workbook este abierto. Devuelve NULL si falla. */
XLSX_WORKBOOK * xlsx_open( const char * szPath );

void xlsx_close( XLSX_WORKBOOK * pWb );

int          xlsx_sheet_count( XLSX_WORKBOOK * pWb );
const char * xlsx_sheet_name( XLSX_WORKBOOK * pWb, int iSheetIdx );

/* Devuelve el texto de la celda (fila/col base 1), o "" si esta vacia.
   Puntero valido mientras el workbook siga abierto. */
const char * xlsx_cell_text( XLSX_WORKBOOK * pWb, int iSheetIdx, int iRow, int iCol );
XLSX_CELLTYPE xlsx_cell_type( XLSX_WORKBOOK * pWb, int iSheetIdx, int iRow, int iCol );

/* Devuelve el texto de la formula (SIN el "=" inicial), o "" si la celda
   no tiene formula. Igual que xlsx_cell_text: puntero valido mientras el
   workbook siga abierto. */
const char * xlsx_cell_formula( XLSX_WORKBOOK * pWb, int iSheetIdx, int iRow, int iCol );

int xlsx_max_row( XLSX_WORKBOOK * pWb, int iSheetIdx );
int xlsx_max_col( XLSX_WORKBOOK * pWb, int iSheetIdx );

/* Si (iRow,iCol) es la celda ancla (superior-izquierda) de un rango
   fusionado (<mergeCells> del XML), devuelve cuantas columnas/filas
   abarca (>= 1). Si no es ancla de ninguna fusion, devuelve 1. Las
   celdas TAPADAS por una fusion (no la ancla) tambien devuelven 1 --
   quien llama debe consultar la celda ancla para saber el span real. */
int xlsx_cell_colspan( XLSX_WORKBOOK * pWb, int iSheetIdx, int iRow, int iCol );
int xlsx_cell_rowspan( XLSX_WORKBOOK * pWb, int iSheetIdx, int iRow, int iCol );

/* Ancho de columna en PIXELES, tal como esta definido en el archivo
   (<cols><col .../></cols> del XML, convertido desde "unidades de
   caracter" de Excel con la formula estandar para la fuente default).
   Devuelve -1 si la columna no tiene un ancho explicito en el archivo
   (en ese caso, quien llama deberia dejar que el grid calcule un ancho
   automatico, como se hacia antes). */
int xlsx_col_width_px( XLSX_WORKBOOK * pWb, int iSheetIdx, int iCol );

/* Altura de fila en PIXELES, tal como esta definida en el archivo
   (<row ht=".."/> del XML, convertido desde puntos con 96/72 dpi).
   Devuelve -1 si esa fila no tiene una altura explicita (dejar que quien
   llama use la altura por defecto). */
int xlsx_row_height_px( XLSX_WORKBOOK * pWb, int iSheetIdx, int iRow );

/* Negrita (1/0) y colores de la celda, segun su estilo (xl/styles.xml:
   fonts + fills, resueltos via cellXfs). Los colores devuelven -1 si no
   estan definidos explicitamente en el archivo (usar el color por
   defecto del grid en ese caso). Solo colores RGB directos -- los
   "colores de tema" (theme="N", sin rgb explicito) no se resuelven,
   quedan en -1. */
int xlsx_cell_bold( XLSX_WORKBOOK * pWb, int iSheetIdx, int iRow, int iCol );
int xlsx_cell_font_color( XLSX_WORKBOOK * pWb, int iSheetIdx, int iRow, int iCol );
int xlsx_cell_back_color( XLSX_WORKBOOK * pWb, int iSheetIdx, int iRow, int iCol );

/* Nombre de tipografia (ej "Arial", "Calibri") y tamanio en puntos de la
   celda, segun su fuente en xl/styles.xml. szFontName devuelve "" y
   xlsx_cell_font_size devuelve -1 si el archivo no los especifico
   explicitamente (usar la fuente/tamanio por defecto del grid en ese
   caso). Puntero de xlsx_cell_font_name valido mientras el workbook
   siga abierto. */
const char * xlsx_cell_font_name( XLSX_WORKBOOK * pWb, int iSheetIdx, int iRow, int iCol );
double xlsx_cell_font_size( XLSX_WORKBOOK * pWb, int iSheetIdx, int iRow, int iCol );

/* Alineacion horizontal explicita de la celda, segun el archivo:
   0 = sin especificar (el archivo usa "General" -- quien llama deberia
       aplicar su propia heuristica, como antes)
   1 = izquierda, 2 = centro, 3 = derecha
   (justify/fill/distributed del XML se devuelven como 1, izquierda) */
int xlsx_cell_align( XLSX_WORKBOOK * pWb, int iSheetIdx, int iRow, int iCol );

/* Convierte referencia estilo "AB12" a fila/col base 1. Devuelve 0 si el
   formato no es valido. Util tambien para la capa Harbour. */
int xlsx_ref_to_rowcol( const char * szRef, int * piRow, int * piCol );

#endif /* XLSXCORE_H */
