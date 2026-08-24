/*--------------------------------------------------------------------------
  xmlparse.h
  Parser XML tipo SAX, minimalista, escrito a proposito para leer el
  subconjunto de SpreadsheetML que usan los .xlsx (sheetN.xml,
  sharedStrings.xml, workbook.xml). NO es un parser XML general:
  no valida DTD, no resuelve namespaces mas alla de ignorarlos, y asume
  que el XML de entrada es bien formado (como el que genera Excel/OOXML).

  Callbacks estilo "expat" simplificado. C89 puro, sin dependencias.
--------------------------------------------------------------------------*/
#ifndef XMLPARSE_H
#define XMLPARSE_H

typedef struct _XML_ATTR
{
    const char * szName;
    const char * szValue;
} XML_ATTR;

/* szTag: nombre del elemento (sin prefijo de namespace, ej "row" no "x:row")
   pAttrs/iAttrCount: lista de atributos ya des-escapados
   bSelfClose: 1 si el tag viene como <tag/> (no habra evento de cierre aparte) */
typedef void (*XML_START_FN)( void * pUserData, const char * szTag,
                               XML_ATTR * pAttrs, int iAttrCount, int bSelfClose );
typedef void (*XML_END_FN)( void * pUserData, const char * szTag );
/* Texto entre <tag> y </tag>, ya des-escapado (&amp; &lt; &gt; &quot; &apos; &#NN;) */
typedef void (*XML_TEXT_FN)( void * pUserData, const char * szText );

typedef struct _XML_CALLBACKS
{
    XML_START_FN fnStart;
    XML_END_FN   fnEnd;
    XML_TEXT_FN  fnText;
    void *       pUserData;
} XML_CALLBACKS;

/* pBuffer debe ser un buffer NUL-terminado (zip_extract ya lo entrega asi).
   El parser modifica pBuffer en el sitio (in-place) para des-escapar texto,
   asi que debe ser un buffer propio, no una cadena constante. */
void xml_parse( char * pBuffer, XML_CALLBACKS * pCb );

#endif /* XMLPARSE_H */
