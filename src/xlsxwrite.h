/*--------------------------------------------------------------------------
  xlsxwrite.h
  API publica para generar un .xlsx desde cero a partir de datos en
  memoria. Pensado para el caso de uso del visor/editor: se cargan todas
  las hojas (nombre + celdas ya editadas) y se vuelca todo a un archivo
  nuevo.

  Simplificaciones deliberadas frente a un Excel real:
  - Sin estilos (fuente/color/formato numerico) -- todo con el formato
    default de Excel.
  - Sin formulas -- si una celda tenia una formula, se guarda el ULTIMO
    valor mostrado como texto/numero plano (se pierde la formula).
  - Deteccion automatica de numero vs texto: si el texto de la celda
    parsea limpio como numero, se escribe como <v> numerico; si no, como
    inlineStr.
--------------------------------------------------------------------------*/
#ifndef XLSXWRITE_H
#define XLSXWRITE_H

typedef struct _XLSXW_WORKBOOK XLSXW_WORKBOOK;

/* Crea un workbook nuevo, vacio, en memoria. */
XLSXW_WORKBOOK * xlsxw_create( void );

/* Agrega una hoja nueva (al final) y devuelve su indice (base 0). */
int xlsxw_add_sheet( XLSXW_WORKBOOK * wb, const char * szName );

/* Establece el contenido de una celda (fila/col base 1). Llamar en orden
   de fila creciente dentro de cada hoja (no hace falta orden de columna,
   pero fila si) -- el motor arma el XML de forma incremental por fila.
   Pasar szText == "" o NULL para saltear (celda vacia, no se emite). */
void xlsxw_set_cell( XLSXW_WORKBOOK * wb, int iSheetIdx, int iRow, int iCol,
                      const char * szText );

/* Vuelca todo a un archivo .xlsx nuevo. Devuelve 1 si OK, 0 si error. */
int xlsxw_save( XLSXW_WORKBOOK * wb, const char * szPath );

/* Libera toda la memoria. */
void xlsxw_free( XLSXW_WORKBOOK * wb );

#endif /* XLSXWRITE_H */
