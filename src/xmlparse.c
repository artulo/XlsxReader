/*--------------------------------------------------------------------------
  xmlparse.c
  Ver xmlparse.h. Parser hecho a mano, sin dependencias, pensado para
  compilar tal cual en BCC770 (C89: sin declaraciones tardias, sin //).
--------------------------------------------------------------------------*/
#include <string.h>
#include <stdlib.h>
#include "xmlparse.h"

#define MAX_ATTRS 32

/* Quita el prefijo de namespace ("r:id" -> "id"). Devuelve puntero dentro
   de la misma cadena (no reserva memoria nueva). */
static const char * strip_ns( const char * szName )
{
    const char * p = strchr( szName, ':' );
    return p ? p + 1 : szName;
}

/* Decodifica entidades XML in-place en el rango [start, end).
   Devuelve puntero al nuevo final (end) del texto decodificado. */
static char * decode_entities( char * start, char * end )
{
    char * pRead  = start;
    char * pWrite = start;

    while( pRead < end )
    {
        if( *pRead == '&' )
        {
            if( strncmp( pRead, "&amp;", 5 ) == 0 )  { *pWrite++ = '&';  pRead += 5; }
            else if( strncmp( pRead, "&lt;", 4 ) == 0 )  { *pWrite++ = '<';  pRead += 4; }
            else if( strncmp( pRead, "&gt;", 4 ) == 0 )  { *pWrite++ = '>';  pRead += 4; }
            else if( strncmp( pRead, "&quot;", 6 ) == 0 ){ *pWrite++ = '"';  pRead += 6; }
            else if( strncmp( pRead, "&apos;", 6 ) == 0 ){ *pWrite++ = '\''; pRead += 6; }
            else if( strncmp( pRead, "&#x", 3 ) == 0 || strncmp( pRead, "&#X", 3 ) == 0 )
            {
                unsigned long ulCode = strtoul( pRead + 3, NULL, 16 );
                *pWrite++ = (char) ulCode;   /* simplificado: solo ASCII/Latin1 */
                while( pRead < end && *pRead != ';' ) pRead++;
                pRead++;
            }
            else if( strncmp( pRead, "&#", 2 ) == 0 )
            {
                unsigned long ulCode = strtoul( pRead + 2, NULL, 10 );
                *pWrite++ = (char) ulCode;
                while( pRead < end && *pRead != ';' ) pRead++;
                pRead++;
            }
            else
            {
                *pWrite++ = *pRead++;   /* '&' suelto, no deberia pasar en XML valido */
            }
        }
        else
        {
            *pWrite++ = *pRead++;
        }
    }
    return pWrite;
}

void xml_parse( char * pBuffer, XML_CALLBACKS * pCb )
{
    char * p = pBuffer;
    XML_ATTR attrs[ MAX_ATTRS ];

    /* saltar BOM UTF-8 si existe */
    if( (unsigned char) p[0] == 0xEF && (unsigned char) p[1] == 0xBB && (unsigned char) p[2] == 0xBF )
        p += 3;

    while( *p )
    {
        if( *p == '<' )
        {
            if( p[1] == '?' )   /* <?xml version="1.0"?> */
            {
                p = strstr( p, "?>" );
                if( ! p ) return;
                p += 2;
            }
            else if( strncmp( p, "<!--", 4 ) == 0 )   /* comentario */
            {
                p = strstr( p, "-->" );
                if( ! p ) return;
                p += 3;
            }
            else if( strncmp( p, "<![CDATA[", 9 ) == 0 )
            {
                char * pStart = p + 9;
                char * pEnd   = strstr( pStart, "]]>" );
                if( ! pEnd ) return;
                if( pCb->fnText )
                {
                    char c = *pEnd;
                    *pEnd = '\0';
                    pCb->fnText( pCb->pUserData, pStart );
                    *pEnd = c;
                }
                p = pEnd + 3;
            }
            else if( p[1] == '!' )   /* <!DOCTYPE ...> u otro */
            {
                p = strchr( p, '>' );
                if( ! p ) return;
                p += 1;
            }
            else if( p[1] == '/' )   /* tag de cierre </nombre> */
            {
                char * pNameStart = p + 2;
                char * pNameEnd   = pNameStart;
                char   cSave;

                while( *pNameEnd && *pNameEnd != '>' && *pNameEnd != ' ' && *pNameEnd != '\t'
                       && *pNameEnd != '\r' && *pNameEnd != '\n' )
                    pNameEnd++;

                cSave = *pNameEnd;
                *pNameEnd = '\0';
                if( pCb->fnEnd )
                    pCb->fnEnd( pCb->pUserData, strip_ns( pNameStart ) );
                *pNameEnd = cSave;

                p = strchr( pNameEnd, '>' );
                if( ! p ) return;
                p += 1;
            }
            else   /* tag de apertura <nombre attr="val" ...> o <nombre .../> */
            {
                char * pNameStart = p + 1;
                char * pNameEnd   = pNameStart;
                int    iAttrCount = 0;
                int    bSelfClose = 0;
                char   cSave;
                char   szTagBuf[ 128 ];

                while( *pNameEnd && *pNameEnd != '>' && *pNameEnd != '/' && *pNameEnd != ' '
                       && *pNameEnd != '\t' && *pNameEnd != '\r' && *pNameEnd != '\n' )
                    pNameEnd++;

                cSave = *pNameEnd;
                *pNameEnd = '\0';
                /* copiamos el nombre (ya sin prefijo) a un buffer propio porque el
                   caracter en pNameEnd debe restaurarse para poder seguir leyendo
                   los atributos que vienen a continuacion */
                strncpy( szTagBuf, strip_ns( pNameStart ), sizeof( szTagBuf ) - 1 );
                szTagBuf[ sizeof( szTagBuf ) - 1 ] = '\0';
                *pNameEnd = cSave;
                {
                    const char * szTag = szTagBuf;

                    p = pNameEnd;

                    /* atributos */
                    for( ;; )
                    {
                        while( *p == ' ' || *p == '\t' || *p == '\r' || *p == '\n' ) p++;

                        if( *p == '/' && p[1] == '>' ) { bSelfClose = 1; p += 2; break; }
                        if( *p == '>' ) { p += 1; break; }
                        if( ! *p ) return;

                        {
                            char * pAttrNameStart = p;
                            char * pAttrNameEnd;
                            char * pAttrValStart;
                            char * pAttrValEnd;
                            char   cQuote;

                            while( *p && *p != '=' && *p != ' ' && *p != '\t' && *p != '>' && *p != '/' )
                                p++;
                            pAttrNameEnd = p;

                            while( *p == ' ' || *p == '\t' ) p++;
                            if( *p != '=' )
                            {
                                /* atributo sin valor (raro en OOXML) -- lo saltamos */
                                continue;
                            }
                            p++; /* salta '=' */
                            while( *p == ' ' || *p == '\t' ) p++;

                            cQuote = *p;   /* ' o " */
                            p++;
                            pAttrValStart = p;
                            while( *p && *p != cQuote ) p++;
                            pAttrValEnd = p;
                            if( *p == cQuote ) p++;

                            if( iAttrCount < MAX_ATTRS )
                            {
                                char cSaveName = *pAttrNameEnd;
                                char * pNewValEnd;

                                *pAttrNameEnd = '\0';
                                pNewValEnd = decode_entities( pAttrValStart, pAttrValEnd );
                                *pNewValEnd = '\0';

                                attrs[ iAttrCount ].szName  = strip_ns( pAttrNameStart );
                                attrs[ iAttrCount ].szValue = pAttrValStart;
                                iAttrCount++;

                                /* nota: cSaveName normalmente es '=' o espacio; no hace
                                   falta restaurarlo porque ya no se vuelve a leer ese tramo */
                                (void) cSaveName;
                            }
                        }
                    }

                    if( pCb->fnStart )
                        pCb->fnStart( pCb->pUserData, szTag, attrs, iAttrCount, bSelfClose );
                }
            }
        }
        else   /* texto entre tags */
        {
            char * pTextStart = p;
            char * pTextEnd;

            while( *p && *p != '<' ) p++;
            pTextEnd = p;

            if( pCb->fnText && pTextEnd > pTextStart )
            {
                char cSave = *pTextEnd;
                char * pNewEnd = decode_entities( pTextStart, pTextEnd );
                *pNewEnd = '\0';
                pCb->fnText( pCb->pUserData, pTextStart );
                *pTextEnd = cSave;   /* irrelevante para el flujo, pero deja el buffer consistente */
            }
        }
    }
}
