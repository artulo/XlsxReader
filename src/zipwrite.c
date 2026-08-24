/*--------------------------------------------------------------------------
  zipwrite.c
  Ver zipwrite.h.
--------------------------------------------------------------------------*/
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include "zipwrite.h"
#include "zlib.h"

#define LOCAL_SIG 0x04034b50UL
#define CDIR_SIG  0x02014b50UL
#define EOCD_SIG  0x06054b50UL

typedef struct _ZIPW_ENTRY
{
    char           szName[260];
    unsigned long  ulCrc32;
    unsigned long  ulSize;
    unsigned long  ulLocalOffset;
} ZIPW_ENTRY;

struct _ZIPW_FILE
{
    FILE *        fp;
    ZIPW_ENTRY *  pEntries;
    int           iCount;
    int           iCapacity;
};

static void wr_u16( unsigned char * p, unsigned short v )
{
    p[0] = (unsigned char) ( v & 0xFF );
    p[1] = (unsigned char) ( ( v >> 8 ) & 0xFF );
}
static void wr_u32( unsigned char * p, unsigned long v )
{
    p[0] = (unsigned char) ( v & 0xFF );
    p[1] = (unsigned char) ( ( v >> 8 ) & 0xFF );
    p[2] = (unsigned char) ( ( v >> 16 ) & 0xFF );
    p[3] = (unsigned char) ( ( v >> 24 ) & 0xFF );
}

ZIPW_FILE * zipw_open( const char * szPath )
{
    ZIPW_FILE * zw;
    FILE * fp = fopen( szPath, "wb" );
    if( ! fp ) return NULL;

    zw = (ZIPW_FILE *) calloc( 1, sizeof( ZIPW_FILE ) );
    zw->fp = fp;
    zw->iCapacity = 16;
    zw->iCount = 0;
    zw->pEntries = (ZIPW_ENTRY *) malloc( sizeof( ZIPW_ENTRY ) * zw->iCapacity );
    return zw;
}

int zipw_add_entry( ZIPW_FILE * zw, const char * szName,
                     const unsigned char * pData, unsigned long ulSize )
{
    unsigned char  hdr[ 30 ];
    unsigned short usNameLen;
    ZIPW_ENTRY *   pE;
    unsigned long  ulCrc;

    if( zw->iCount >= zw->iCapacity )
    {
        zw->iCapacity *= 2;
        zw->pEntries = (ZIPW_ENTRY *) realloc( zw->pEntries, sizeof( ZIPW_ENTRY ) * zw->iCapacity );
    }

    pE = &zw->pEntries[ zw->iCount ];
    usNameLen = (unsigned short) strlen( szName );
    if( usNameLen >= sizeof( pE->szName ) ) return 0;

    ulCrc = crc32( 0L, Z_NULL, 0 );
    ulCrc = crc32( ulCrc, pData, (uInt) ulSize );

    strcpy( pE->szName, szName );
    pE->ulCrc32 = ulCrc;
    pE->ulSize  = ulSize;
    pE->ulLocalOffset = (unsigned long) ftell( zw->fp );

    memset( hdr, 0, sizeof( hdr ) );
    wr_u32( hdr + 0,  LOCAL_SIG );
    wr_u16( hdr + 4,  20 );            /* version needed to extract */
    wr_u16( hdr + 6,  0 );             /* flags */
    wr_u16( hdr + 8,  0 );             /* method = STORE */
    wr_u16( hdr + 10, 0 );             /* mod time (no la necesitamos) */
    wr_u16( hdr + 12, 0x21 );          /* mod date: fecha valida arbitraria */
    wr_u32( hdr + 14, ulCrc );
    wr_u32( hdr + 18, ulSize );        /* compressed size == uncompressed (STORE) */
    wr_u32( hdr + 22, ulSize );
    wr_u16( hdr + 26, usNameLen );
    wr_u16( hdr + 28, 0 );             /* extra field length */

    if( fwrite( hdr, 1, 30, zw->fp ) != 30 ) return 0;
    if( fwrite( szName, 1, usNameLen, zw->fp ) != (size_t) usNameLen ) return 0;
    if( ulSize > 0 && fwrite( pData, 1, ulSize, zw->fp ) != ulSize ) return 0;

    zw->iCount++;
    return 1;
}

int zipw_close( ZIPW_FILE * zw )
{
    unsigned long  ulCDirStart;
    unsigned long  ulCDirSize;
    int            i;
    unsigned char  hdr[ 46 ];
    unsigned char  eocd[ 22 ];

    ulCDirStart = (unsigned long) ftell( zw->fp );

    for( i = 0; i < zw->iCount; i++ )
    {
        ZIPW_ENTRY * pE = &zw->pEntries[ i ];
        unsigned short usNameLen = (unsigned short) strlen( pE->szName );

        memset( hdr, 0, sizeof( hdr ) );
        wr_u32( hdr + 0,  CDIR_SIG );
        wr_u16( hdr + 4,  20 );        /* version made by */
        wr_u16( hdr + 6,  20 );        /* version needed */
        wr_u16( hdr + 8,  0 );         /* flags */
        wr_u16( hdr + 10, 0 );         /* method STORE */
        wr_u16( hdr + 12, 0 );         /* mod time */
        wr_u16( hdr + 14, 0x21 );      /* mod date */
        wr_u32( hdr + 16, pE->ulCrc32 );
        wr_u32( hdr + 20, pE->ulSize );
        wr_u32( hdr + 24, pE->ulSize );
        wr_u16( hdr + 28, usNameLen );
        wr_u16( hdr + 30, 0 );         /* extra len */
        wr_u16( hdr + 32, 0 );         /* comment len */
        wr_u16( hdr + 34, 0 );         /* disk number start */
        wr_u16( hdr + 36, 0 );         /* internal attrs */
        wr_u32( hdr + 38, 0 );         /* external attrs */
        wr_u32( hdr + 42, pE->ulLocalOffset );

        if( fwrite( hdr, 1, 46, zw->fp ) != 46 ) return 0;
        if( fwrite( pE->szName, 1, usNameLen, zw->fp ) != (size_t) usNameLen ) return 0;
    }

    ulCDirSize = (unsigned long) ftell( zw->fp ) - ulCDirStart;

    memset( eocd, 0, sizeof( eocd ) );
    wr_u32( eocd + 0,  EOCD_SIG );
    wr_u16( eocd + 4,  0 );            /* disk number */
    wr_u16( eocd + 6,  0 );            /* disk with central dir */
    wr_u16( eocd + 8,  (unsigned short) zw->iCount );
    wr_u16( eocd + 10, (unsigned short) zw->iCount );
    wr_u32( eocd + 12, ulCDirSize );
    wr_u32( eocd + 16, ulCDirStart );
    wr_u16( eocd + 20, 0 );            /* comment len */

    if( fwrite( eocd, 1, 22, zw->fp ) != 22 ) return 0;

    fclose( zw->fp );
    free( zw->pEntries );
    free( zw );
    return 1;
}
