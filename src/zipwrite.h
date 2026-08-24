/*--------------------------------------------------------------------------
  zipwrite.h
  Escritor minimo de contenedores ZIP (para generar .xlsx). Usa metodo
  STORE (sin comprimir) a proposito: simplifica muchisimo la implementacion
  (no hay que generar un stream deflate valido) a cambio de archivos algo
  mas grandes. Para hojas de calculo tipicas el tamanio extra es marginal.
  CRC32 se calcula con zlib (crc32()), que ya tenemos disponible.

  C89 puro, pensado para portar a BCC770.
--------------------------------------------------------------------------*/
#ifndef ZIPWRITE_H
#define ZIPWRITE_H

typedef struct _ZIPW_FILE ZIPW_FILE;

/* Abre (crea) un archivo .zip/.xlsx nuevo para escritura. NULL si falla. */
ZIPW_FILE * zipw_open( const char * szPath );

/* Agrega una entrada (archivo interno) con el contenido dado.
   szName es la ruta interna, ej "xl/worksheets/sheet1.xml".
   Devuelve 1 si OK, 0 si error. */
int zipw_add_entry( ZIPW_FILE * zw, const char * szName,
                     const unsigned char * pData, unsigned long ulSize );

/* Escribe el Central Directory + EOCD y cierra el archivo.
   Devuelve 1 si OK, 0 si error. zw queda invalido despues de esto. */
int zipw_close( ZIPW_FILE * zw );

#endif /* ZIPWRITE_H */
