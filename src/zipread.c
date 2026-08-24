/*--------------------------------------------------------------------------
  zipread.c
  Ver zipread.h para descripcion general.

  Notas de formato ZIP relevantes:
  - EOCD (End Of Central Directory) firma 0x06054b50, esta cerca del final
    del archivo (puede haber "comment" variable despues, por eso se busca
    hacia atras desde el final).
  - Cada entrada del Central Directory empieza con firma 0x02014b50.
  - method 0 = sin comprimir (STORE), method 8 = DEFLATE (raw, sin cabecera
    zlib/gzip -- por eso inflateInit2 con windowBits negativo).
--------------------------------------------------------------------------*/
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include "zipread.h"
#include "zlib.h"

#define EOCD_SIG   0x06054b50UL
#define CDIR_SIG   0x02014b50UL
#define LOCAL_SIG  0x04034b50UL

/* ---- helpers de lectura little-endian, portables a BCC770 (sin bit-fields) ---- */
static unsigned short rd_u16( const unsigned char * p )
{
    return (unsigned short)( p[0] | ( p[1] << 8 ) );
}
static unsigned long rd_u32( const unsigned char * p )
{
    return ( (unsigned long)p[0] )
         | ( (unsigned long)p[1] << 8 )
         | ( (unsigned long)p[2] << 16 )
         | ( (unsigned long)p[3] << 24 );
}

/* Busca la firma EOCD desde el final del archivo (comment maximo 65535 bytes) */
static long find_eocd( FILE * fp )
{
    long   lFileSize;
    long   lSearchStart;
    long   lPos;
    unsigned char buf[ 4096 ];

    fseek( fp, 0, SEEK_END );
    lFileSize = ftell( fp );

    lSearchStart = lFileSize - 22 - 65535L;
    if( lSearchStart < 0 )
        lSearchStart = 0;

    /* Escaneo simple hacia atras, bloque a bloque (archivo tipico < unos MB) */
    for( lPos = lFileSize - 22; lPos >= lSearchStart; lPos-- )
    {
        unsigned long ulSig;
        fseek( fp, lPos, SEEK_SET );
        if( fread( buf, 1, 4, fp ) != 4 )
            continue;
        ulSig = rd_u32( buf );
        if( ulSig == EOCD_SIG )
            return lPos;
    }
    return -1;
}

ZIP_FILE * zip_open( const char * szPath )
{
    ZIP_FILE *    pZip;
    long          lEocdPos;
    unsigned char eocd[ 22 ];
    unsigned long ulCDirOffset;
    unsigned short usEntryCount;
    unsigned long  i;
    unsigned char  hdr[ 46 ];

    FILE * fp = fopen( szPath, "rb" );
    if( ! fp )
        return NULL;

    lEocdPos = find_eocd( fp );
    if( lEocdPos < 0 )
    {
        fclose( fp );
        return NULL;
    }

    fseek( fp, lEocdPos, SEEK_SET );
    if( fread( eocd, 1, 22, fp ) != 22 )
    {
        fclose( fp );
        return NULL;
    }

    usEntryCount = rd_u16( eocd + 10 );   /* total entries en el Central Directory       */
    ulCDirOffset = rd_u32( eocd + 16 );   /* offset del Central Directory desde inicio    */

    pZip = (ZIP_FILE *) calloc( 1, sizeof( ZIP_FILE ) );
    pZip->fp          = fp;
    pZip->ulEntryCount = usEntryCount;
    pZip->pEntries    = (ZIP_ENTRY *) calloc( usEntryCount, sizeof( ZIP_ENTRY ) );

    fseek( fp, (long) ulCDirOffset, SEEK_SET );

    for( i = 0; i < (unsigned long) usEntryCount; i++ )
    {
        unsigned long ulSig;
        unsigned short usNameLen, usExtraLen, usCommentLen;
        ZIP_ENTRY * pE = &pZip->pEntries[ i ];

        if( fread( hdr, 1, 46, fp ) != 46 )
            break;

        ulSig = rd_u32( hdr + 0 );
        if( ulSig != CDIR_SIG )
            break;

        pE->usMethod             = rd_u16( hdr + 10 );
        pE->ulCompSize            = rd_u32( hdr + 20 );
        pE->ulUncompSize          = rd_u32( hdr + 24 );
        usNameLen                 = rd_u16( hdr + 28 );
        usExtraLen                = rd_u16( hdr + 30 );
        usCommentLen              = rd_u16( hdr + 32 );
        pE->ulLocalHeaderOffset   = rd_u32( hdr + 42 );

        if( usNameLen >= sizeof( pE->szName ) )
            usNameLen = sizeof( pE->szName ) - 1;

        fread( pE->szName, 1, usNameLen, fp );
        pE->szName[ usNameLen ] = '\0';

        /* saltar el resto de bytes de nombre (si se trunco) + extra + comment */
        fseek( fp, (long)( rd_u16( hdr + 28 ) - usNameLen ) + usExtraLen + usCommentLen, SEEK_CUR );
    }

    return pZip;
}

void zip_close( ZIP_FILE * pZip )
{
    if( ! pZip )
        return;
    if( pZip->fp )
        fclose( pZip->fp );
    if( pZip->pEntries )
        free( pZip->pEntries );
    free( pZip );
}

ZIP_ENTRY * zip_find( ZIP_FILE * pZip, const char * szName )
{
    unsigned long i;
    for( i = 0; i < pZip->ulEntryCount; i++ )
    {
        if( strcmp( pZip->pEntries[ i ].szName, szName ) == 0 )
            return &pZip->pEntries[ i ];
    }
    return NULL;
}

unsigned char * zip_extract( ZIP_FILE * pZip, ZIP_ENTRY * pEntry, unsigned long * pulSize )
{
    unsigned char  lhdr[ 30 ];
    unsigned short usNameLen, usExtraLen;
    long           lDataOffset;
    unsigned char *pRaw;
    unsigned char *pOut;

    if( ! pEntry )
        return NULL;

    fseek( pZip->fp, (long) pEntry->ulLocalHeaderOffset, SEEK_SET );
    if( fread( lhdr, 1, 30, pZip->fp ) != 30 )
        return NULL;
    if( rd_u32( lhdr + 0 ) != LOCAL_SIG )
        return NULL;

    usNameLen  = rd_u16( lhdr + 26 );
    usExtraLen = rd_u16( lhdr + 28 );
    lDataOffset = (long) pEntry->ulLocalHeaderOffset + 30 + usNameLen + usExtraLen;

    fseek( pZip->fp, lDataOffset, SEEK_SET );

    if( pEntry->usMethod == 0 )   /* STORE: sin compresion */
    {
        pOut = (unsigned char *) malloc( pEntry->ulUncompSize + 1 );
        if( fread( pOut, 1, pEntry->ulUncompSize, pZip->fp ) != pEntry->ulUncompSize )
        {
            free( pOut );
            return NULL;
        }
        pOut[ pEntry->ulUncompSize ] = '\0';
        *pulSize = pEntry->ulUncompSize;
        return pOut;
    }
    else if( pEntry->usMethod == 8 )   /* DEFLATE (raw) */
    {
        z_stream strm;
        int      ret;

        pRaw = (unsigned char *) malloc( pEntry->ulCompSize );
        if( fread( pRaw, 1, pEntry->ulCompSize, pZip->fp ) != pEntry->ulCompSize )
        {
            free( pRaw );
            return NULL;
        }

        pOut = (unsigned char *) malloc( pEntry->ulUncompSize + 1 );

        memset( &strm, 0, sizeof( strm ) );
        /* windowBits negativo = raw deflate, sin cabecera zlib (RFC1951 puro) */
        ret = inflateInit2( &strm, -15 );
        if( ret != Z_OK )
        {
            free( pRaw ); free( pOut );
            return NULL;
        }

        strm.next_in   = pRaw;
        strm.avail_in  = pEntry->ulCompSize;
        strm.next_out  = pOut;
        strm.avail_out = pEntry->ulUncompSize;

        ret = inflate( &strm, Z_FINISH );
        inflateEnd( &strm );
        free( pRaw );

        if( ret != Z_STREAM_END )
        {
            free( pOut );
            return NULL;
        }

        pOut[ pEntry->ulUncompSize ] = '\0';
        *pulSize = pEntry->ulUncompSize;
        return pOut;
    }

    return NULL;   /* metodo de compresion no soportado */
}
