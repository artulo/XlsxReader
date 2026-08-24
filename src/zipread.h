/*--------------------------------------------------------------------------
  zipread.h
  Lector minimo de contenedores ZIP (solo lo necesario para leer un .xlsx):
  - Localiza el End Of Central Directory (EOCD)
  - Recorre el Central Directory para listar entradas
  - Extrae una entrada a memoria (soporta STORE y DEFLATE)

  Escrito en C89 puro para poder portarse a Borland C++ 7.70 (BCC770).
  Depende de zlib SOLO para inflate() -- en BCC770 se puede sustituir
  por tinfl (miniz) sin cambiar la interfaz publica de este modulo.
--------------------------------------------------------------------------*/
#ifndef ZIPREAD_H
#define ZIPREAD_H

typedef struct _ZIP_ENTRY
{
    char            szName[260];   /* nombre interno, ej "xl/worksheets/sheet1.xml" */
    unsigned long   ulCompSize;
    unsigned long   ulUncompSize;
    unsigned long   ulLocalHeaderOffset;
    unsigned short  usMethod;      /* 0 = STORE, 8 = DEFLATE */
} ZIP_ENTRY;

typedef struct _ZIP_FILE
{
    FILE *          fp;
    ZIP_ENTRY *     pEntries;
    unsigned long   ulEntryCount;
} ZIP_FILE;

/* Abre un .zip/.xlsx y carga el Central Directory. Devuelve NULL si falla. */
ZIP_FILE * zip_open( const char * szPath );

/* Libera todos los recursos asociados */
void zip_close( ZIP_FILE * pZip );

/* Busca una entrada por nombre exacto (case-sensitive, como en el zip) */
ZIP_ENTRY * zip_find( ZIP_FILE * pZip, const char * szName );

/*
  Extrae el contenido de una entrada a un buffer recien reservado con malloc.
  *pulSize recibe el tamanio del buffer (uncompressed).
  El buffer devuelto SIEMPRE trae un byte extra en 0x00 al final (facilita
  tratarlo como cadena si es texto), aunque *pulSize no lo incluye.
  El llamador es responsable de hacer free().
  Devuelve NULL en caso de error.
*/
unsigned char * zip_extract( ZIP_FILE * pZip, ZIP_ENTRY * pEntry, unsigned long * pulSize );

#endif /* ZIPREAD_H */
