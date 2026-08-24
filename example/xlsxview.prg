/*--------------------------------------------------------------------------
  xlsxview.prg
  Visor + EDITOR basico de XLSX: pestañas (TTABS) + grid editable (XBROWSE)
  + boton Guardar + checkbox "Mostrar formulas" + boton Recalcular.

  EDICION: oCol:nEditType := EDIT_GET habilita edicion en linea. En modo
  ARRAY, xBrowse edita directo sobre aData.

  FORMULAS (mostrar): checkbox que alterna entre ver el valor o el texto
  "=FORMULA" de cada celda. Cache separado por modo.

  FORMULAS (recalcular) -- MOTOR CHICO:
  Parser recursivo-descendente escrito en Harbour (no en C): opera
  directo sobre aData, que es donde viven los valores YA EDITADOS en
  pantalla, evitando ida y vuelta con el motor C en cada tecla.
  Soporta: + - * / , parentesis, negativo unario, referencias de celda
  (A1, AB12) y SUM/AVERAGE/COUNT (o SUMA/PROMEDIO/CONTAR) sobre un rango
  A1:B10 de LA MISMA HOJA. No soporta: referencias a otras hojas, texto
  como operando (Val() lo trata como 0), la mayoria de las funciones de
  Excel, ni deteccion de referencias circulares (usa 3 pasadas de punto
  fijo -- suficiente para cadenas cortas de formulas, no para dependencias
  complejas).
  El boton "Recalcular" reevalua todas las formulas de la hoja activa
  contra los valores actuales de aData y refresca el grid.

  GUARDAR: escribe SIEMPRE a una copia nueva (sufijo "_editado.xlsx"),
  nunca sobreescribe el original. Guarda el ULTIMO VALOR (recalculado si
  se apreto Recalcular) como texto/numero plano -- no fórmulas reales ni
  estilos en el archivo de salida.
--------------------------------------------------------------------------*/
#include "FiveWin.ch"

STATIC hWbGlobal              // handle del workbook abierto (motor de LECTURA)
STATIC oBrwGlobal             // grid actualmente visible
STATIC oWndGlobal             // ventana principal
STATIC oTabsGlobal            // franja de pestañas
STATIC aSheetNames := {}      // nombres de hoja, uno por pestaña
STATIC aCache := {}           // cache: cada elemento es { nSheet, lFormulas, aData }
STATIC aFormulaCache := {}    // cache: cada elemento es { nSheet, aFormGrid }
STATIC aAlignCache := {}      // cache: cada elemento es { nSheet, aAlign }
STATIC aColSpanCache := {}    // cache: cada elemento es { nSheet, aColSpanGrid }
STATIC aCurColSpan            // grid de colspans de la hoja actualmente cargada (para bExtend)
STATIC aWidthCache := {}      // cache: cada elemento es { nSheet, aWidths }
STATIC aBoldCache := {}       // cache: cada elemento es { nSheet, aBoldGrid }
STATIC aFontColorCache := {}  // cache: cada elemento es { nSheet, aFontColorGrid }
STATIC aBackColorCache := {}  // cache: cada elemento es { nSheet, aBackColorGrid }
STATIC aCurBold               // grids de la hoja actualmente cargada (para oDataFont/bClrStd)
STATIC aCurFontColor
STATIC aCurBackColor
STATIC aAlignFileCache := {}  // cache: cada elemento es { nSheet, aAlignGrid }
STATIC aCurAlignFile          // alineacion EXPLICITA del archivo (0/1/2/3), hoja actual
STATIC aCurAlignHeuristic     // heuristica por columna (numeros a la derecha), como respaldo
STATIC aFontNameCache := {}   // cache: cada elemento es { nSheet, aFontNameGrid }
STATIC aFontSizeCache := {}   // cache: cada elemento es { nSheet, aFontSizeGrid }
STATIC aCurFontName           // grids de la hoja actualmente cargada (para oDataFont)
STATIC aCurFontSize
STATIC oFontBoldGlobal        // fallback: version negrita de la fuente de la ventana
STATIC aFontObjCache := {}    // cache de objetos TFont ya creados: { cKey, oFont }
STATIC cArchivoGlobal         // ruta del archivo abierto
STATIC lShowFormulas := .F.   // estado del checkbox

// --- estado interno del parser de formulas (ver seccion MOTOR CHICO) ---
STATIC sExpr := ""
STATIC nExprPos := 1
STATIC aEvalGrid
STATIC lEvalOk := .T.   // .F. si la formula tiene algo que el motor chico no entiende
                        // (referencia a otra hoja, funcion no soportada) -- en ese
                        // caso RecalcularHoja NO pisa el valor existente de la celda

//----------------------------------------------------------------------//
FUNCTION Main( cArchivo )

   LOCAL nHojas, i
   LOCAL oChk, oBtnSave, oBtnRecalc

   IF cArchivo == NIL
      cArchivo := "sample.xlsx"
   ENDIF
   cArchivoGlobal := cArchivo

   hWbGlobal := XlsxOpen( cArchivo )

   IF hWbGlobal == NIL
      MsgAlert( "No se pudo abrir " + cArchivo, "Error" )
      RETURN NIL
   ENDIF

   nHojas := XlsxSheetCount( hWbGlobal )
   aSheetNames := {}
   FOR i := 1 TO nHojas
      AAdd( aSheetNames, XlsxSheetName( hWbGlobal, i ) )
   NEXT
   aCache := {}
   aFormulaCache := {}
   aAlignCache := {}
   aColSpanCache := {}
   aWidthCache := {}
   aBoldCache := {}
   aFontColorCache := {}
   aBackColorCache := {}
   aAlignFileCache := {}
   aFontNameCache := {}
   aFontSizeCache := {}
   aFontObjCache := {}

   DEFINE WINDOW oWndGlobal TITLE "Visor XLSX - " + cArchivo SIZE 820, 480

      // Version negrita de la fuente default de la ventana, para las
      // celdas que el archivo marca como bold. Se crea una sola vez.
      DEFINE FONT oFontBoldGlobal NAME oWndGlobal:oFont:cFaceName ;
         SIZE 0, oWndGlobal:oFont:nHeight BOLD

      oTabsGlobal := TTabs():New( 10, 10, aSheetNames, ;
         {|nOption,nOldOption| CargarHoja( nOption )}, ;
         oWndGlobal, 1, , , .T., , 680, 25, , )

      @ 10, 700 BUTTON oBtnSave PROMPT "Guardar" ;
         SIZE 90, 25 ;
         OF oWndGlobal ;
         ACTION GuardarLibro() ;
         PIXEL

      @ 45, 700 BUTTON oBtnRecalc PROMPT "Recalcular" ;
         SIZE 90, 25 ;
         OF oWndGlobal ;
         ACTION RecalcularYRefrescar() ;
         PIXEL

      @ 45, 10 CHECKBOX oChk VAR lShowFormulas ;
         PROMPT "Mostrar formulas" ;
         OF oWndGlobal ;
         ON CLICK CargarHoja( oTabsGlobal:nOption ) ;
         PIXEL

   ACTIVATE WINDOW oWndGlobal ;
      ON INIT CargarHoja( 1 )

   // ACTIVATE WINDOW es bloqueante: recien vuelve aca cuando la ventana
   // se cierra (ACTIVATE WINDOW no tiene clausula ON RELEASE en esta FWH).
   XlsxClose( hWbGlobal )
   RELEASE FONT oFontBoldGlobal
   LiberarFuentesCacheadas()

RETURN NIL

//----------------------------------------------------------------------//
// Libera todos los objetos TFont creados dinamicamente en GetFontObjFor.
//----------------------------------------------------------------------//
STATIC FUNCTION LiberarFuentesCacheadas()

   LOCAL i

   FOR i := 1 TO Len( aFontObjCache )
      aFontObjCache[ i ][ 2 ]:End()
   NEXT
   aFontObjCache := {}

RETURN NIL

//----------------------------------------------------------------------//
// Busca la hoja en el cache (nSheet + modo); si no esta, la arma leyendo
// el motor C y la guarda para la proxima vez.
//----------------------------------------------------------------------//
STATIC FUNCTION GetSheetData( nSheet, lFormulas )

   LOCAL i, aData
   LOCAL nFilas, nCols, nRow, nCol, aFila
   LOCAL cFormula, cValor

   FOR i := 1 TO Len( aCache )
      IF aCache[ i ][ 1 ] == nSheet .AND. aCache[ i ][ 2 ] == lFormulas
         RETURN aCache[ i ][ 3 ]
      ENDIF
   NEXT

   nFilas := XlsxMaxRow( hWbGlobal, nSheet )
   nCols  := XlsxMaxCol( hWbGlobal, nSheet )
   aData  := {}

   FOR nRow := 1 TO nFilas
      aFila := Array( nCols )
      FOR nCol := 1 TO nCols
         cValor := XlsxCellText( hWbGlobal, nSheet, nRow, nCol )
         IF lFormulas
            cFormula := XlsxCellFormula( hWbGlobal, nSheet, nRow, nCol )
            IF ! Empty( cFormula )
               cValor := "=" + cFormula
            ENDIF
         ENDIF
         aFila[ nCol ] := cValor
      NEXT
      AAdd( aData, aFila )
   NEXT

   AAdd( aCache, { nSheet, lFormulas, aData } )

   RETURN aData

//----------------------------------------------------------------------//
// Igual que GetSheetData pero devuelve una grilla con el TEXTO de la
// formula de cada celda (o "" si no tiene). Se cachea una sola vez por
// hoja (las formulas del archivo original no cambian).
//----------------------------------------------------------------------//
STATIC FUNCTION GetSheetFormulas( nSheet )

   LOCAL i, aForm
   LOCAL nFilas, nCols, nRow, nCol, aFila

   FOR i := 1 TO Len( aFormulaCache )
      IF aFormulaCache[ i ][ 1 ] == nSheet
         RETURN aFormulaCache[ i ][ 2 ]
      ENDIF
   NEXT

   nFilas := XlsxMaxRow( hWbGlobal, nSheet )
   nCols  := XlsxMaxCol( hWbGlobal, nSheet )
   aForm  := {}

   FOR nRow := 1 TO nFilas
      aFila := Array( nCols )
      FOR nCol := 1 TO nCols
         aFila[ nCol ] := XlsxCellFormula( hWbGlobal, nSheet, nRow, nCol )
      NEXT
      AAdd( aForm, aFila )
   NEXT

   AAdd( aFormulaCache, { nSheet, aForm } )

   RETURN aForm

//----------------------------------------------------------------------//
// Carga (o recarga) el grid con el contenido de la hoja seleccionada, y
// habilita edicion en linea en todas las columnas.
//----------------------------------------------------------------------//
STATIC FUNCTION CargarHoja( nSheet )

   LOCAL aData := GetSheetData( nSheet, lShowFormulas )
   LOCAL aAlign := GetColumnAlignment( nSheet )
   LOCAL aWidths := GetColumnWidths( nSheet )
   LOCAL i

   aCurColSpan       := GetSheetColSpans( nSheet )
   aCurBold          := GetSheetBold( nSheet )
   aCurFontColor     := GetSheetFontColor( nSheet )
   aCurBackColor     := GetSheetBackColor( nSheet )
   aCurAlignFile     := GetSheetAlignFile( nSheet )
   aCurAlignHeuristic := aAlign
   aCurFontName      := GetSheetFontName( nSheet )
   aCurFontSize      := GetSheetFontSize( nSheet )

   IF oBrwGlobal != NIL
      oBrwGlobal:End()
      oBrwGlobal := NIL
   ENDIF

   @ 75, 10 XBROWSE oBrwGlobal ;
      ARRAY aData ;
      SIZE -10, -10 ;
      OF oWndGlobal ;
      CELL LINES NOBORDER ;
      PIXEL

   oBrwGlobal:CreateFromCode()

   FOR i := 1 TO Len( oBrwGlobal:aCols )
      oBrwGlobal:aCols[ i ]:nEditType := EDIT_GET
      IF i <= Len( aAlign )
         oBrwGlobal:aCols[ i ]:nDataStrAlign := IIF( aAlign[ i ], AL_RIGHT, AL_LEFT )
      ENDIF
      // Si el archivo define un ancho explicito para esta columna, lo
      // usamos tal cual (en pixeles, ya convertido por el motor C). Si
      // no (-1), dejamos que el grid calcule el ancho automatico como
      // hacia hasta ahora.
      IF i <= Len( aWidths ) .AND. aWidths[ i ] > 0
         oBrwGlobal:aCols[ i ]:nWidth := aWidths[ i ]
      ENDIF
      // bExtend recibe la propia columna como parametro (asi evitamos el
      // problema clasico de closures dentro de un FOR: no dependemos de
      // que "i" siga valiendo lo mismo cuando el bloque se evalue mas
      // tarde, leemos la columna real desde el parametro).
      oBrwGlobal:aCols[ i ]:bExtend := {| oColSelf | GetColSpanExtend( oColSelf:nCreationOrder ) }

      // oDataFont: XBrowse hace XEval( ::oDataFont, Self ), asi que puede
      // ser un codeblock evaluado por celda (recibe la columna como
      // parametro, igual que bExtend). SIEMPRE devuelve una fuente valida
      // (nunca NIL) -- usa la tipografia/tamanio/negrita reales de la
      // celda segun el archivo (GetCellFontObjFor crea y cachea objetos
      // TFont bajo demanda, uno por cada combinacion distinta).
      oBrwGlobal:aCols[ i ]:oDataFont := ;
         {| oColSelf | GetCellFontObjFor( oColSelf:nCreationOrder ) }

      // bClrStd: se evalua por celda con Eval( ::bClrStd, ::oBrw, Self ) --
      // primer parametro la ventana/browse, segundo la columna.
      oBrwGlobal:aCols[ i ]:bClrStd := ;
         {| oBrwSelf, oColSelf | GetCellColorsFor( oColSelf:nCreationOrder ) }

      // bDataStrAlign: tambien evaluado por celda (Eval( ::bDataStrAlign,
      // Self )), y tiene PRIORIDAD sobre nDataStrAlign al pintar -- asi
      // que la alineacion explicita del archivo (si la tiene) gana sobre
      // la heuristica de arriba, celda por celda.
      oBrwGlobal:aCols[ i ]:bDataStrAlign := ;
         {| oColSelf | GetCellAlignFor( oColSelf:nCreationOrder ) }
   NEXT

   // nDataStrAlign se traduce a nDataStyle (el que realmente se usa al
   // pintar) recien dentro de Adjust() -- hay que forzarlo de nuevo aca,
   // si no el cambio de alineacion no se ve reflejado en pantalla.
   oBrwGlobal:Adjust()
   oBrwGlobal:Refresh()

RETURN NIL

//----------------------------------------------------------------------//
// Codeblock usado por oCol:bExtend (ver CargarHoja). Devuelve cuantas
// columnas ADICIONALES debe "tragarse" la columna nCol en la fila que se
// esta pintando en este momento (oBrwGlobal:nArrayAt), segun las celdas
// fusionadas (<mergeCells>) de la hoja actual.
//----------------------------------------------------------------------//
STATIC FUNCTION GetColSpanExtend( nCol )

   LOCAL nRow := oBrwGlobal:nArrayAt

   IF ValType( aCurColSpan ) == "A" .AND. nRow >= 1 .AND. nRow <= Len( aCurColSpan )
      IF nCol >= 1 .AND. nCol <= Len( aCurColSpan[ nRow ] )
         RETURN Max( 0, aCurColSpan[ nRow ][ nCol ] - 1 )
      ENDIF
   ENDIF

RETURN 0

//----------------------------------------------------------------------//
// Para cada celda de la hoja, cuantas columnas abarca (1 = normal, >1 =
// es ancla de una celda fusionada). Cacheado por hoja.
//----------------------------------------------------------------------//
STATIC FUNCTION GetSheetColSpans( nSheet )

   LOCAL i, aGrid
   LOCAL nCols, nFilas, nRow, nCol, aFila

   FOR i := 1 TO Len( aColSpanCache )
      IF aColSpanCache[ i ][ 1 ] == nSheet
         RETURN aColSpanCache[ i ][ 2 ]
      ENDIF
   NEXT

   nCols  := XlsxMaxCol( hWbGlobal, nSheet )
   nFilas := XlsxMaxRow( hWbGlobal, nSheet )
   aGrid  := {}

   FOR nRow := 1 TO nFilas
      aFila := Array( nCols )
      FOR nCol := 1 TO nCols
         aFila[ nCol ] := XlsxCellColSpan( hWbGlobal, nSheet, nRow, nCol )
      NEXT
      AAdd( aGrid, aFila )
   NEXT

   AAdd( aColSpanCache, { nSheet, aGrid } )

RETURN aGrid

//----------------------------------------------------------------------//
// Ancho de cada columna en pixeles, tal como esta definido en el archivo
// (<cols> del XML). -1 si esa columna no tiene ancho explicito. Cacheado
// por hoja.
//----------------------------------------------------------------------//
STATIC FUNCTION GetColumnWidths( nSheet )

   LOCAL i, aWidths
   LOCAL nCols, nCol

   FOR i := 1 TO Len( aWidthCache )
      IF aWidthCache[ i ][ 1 ] == nSheet
         RETURN aWidthCache[ i ][ 2 ]
      ENDIF
   NEXT

   nCols := XlsxMaxCol( hWbGlobal, nSheet )
   aWidths := Array( nCols )

   FOR nCol := 1 TO nCols
      aWidths[ nCol ] := XlsxColWidthPx( hWbGlobal, nSheet, nCol )
   NEXT

   AAdd( aWidthCache, { nSheet, aWidths } )

RETURN aWidths

//----------------------------------------------------------------------//
// Codeblocks usados por oCol:oDataFont y oCol:bClrStd (ver CargarHoja).
// Consultan la fila que se esta pintando en este momento
// (oBrwGlobal:nArrayAt) contra los grids cacheados de la hoja actual.
//----------------------------------------------------------------------//
STATIC FUNCTION GetCellBoldFor( nCol )

   LOCAL nRow := oBrwGlobal:nArrayAt

   IF ValType( aCurBold ) == "A" .AND. nRow >= 1 .AND. nRow <= Len( aCurBold )
      IF nCol >= 1 .AND. nCol <= Len( aCurBold[ nRow ] )
         RETURN aCurBold[ nRow ][ nCol ]
      ENDIF
   ENDIF

RETURN .F.

//----------------------------------------------------------------------//
// Codeblock usado por oCol:oDataFont (ver CargarHoja). Arma la tipografia
// real de la celda (nombre + tamanio + negrita) y devuelve (o crea y
// cachea) el objeto TFont correspondiente.
//----------------------------------------------------------------------//
STATIC FUNCTION GetCellFontObjFor( nCol )

   LOCAL nRow := oBrwGlobal:nArrayAt
   LOCAL cName := ""
   LOCAL nSize := -1
   LOCAL lBold := GetCellBoldFor( nCol )

   IF ValType( aCurFontName ) == "A" .AND. nRow >= 1 .AND. nRow <= Len( aCurFontName )
      IF nCol >= 1 .AND. nCol <= Len( aCurFontName[ nRow ] )
         cName := aCurFontName[ nRow ][ nCol ]
      ENDIF
   ENDIF
   IF ValType( aCurFontSize ) == "A" .AND. nRow >= 1 .AND. nRow <= Len( aCurFontSize )
      IF nCol >= 1 .AND. nCol <= Len( aCurFontSize[ nRow ] )
         nSize := aCurFontSize[ nRow ][ nCol ]
      ENDIF
   ENDIF

   IF Empty( cName ) .OR. nSize <= 0
      // El archivo no especifico nombre/tamanio para esta celda (caso
      // raro -- normalmente hasta las celdas "sin estilo" resuelven al
      // font default del libro, ver notas en el README) -- usamos la
      // fuente de la ventana como respaldo.
      RETURN IIF( lBold, oFontBoldGlobal, oWndGlobal:oFont )
   ENDIF

RETURN GetFontObjFor( cName, nSize, lBold )

//----------------------------------------------------------------------//
// Devuelve (creando y cacheando si hace falta) el objeto TFont para una
// combinacion nombre+tamanio+negrita. Sin esto, cada celda recrearia su
// propia fuente en cada repintado -- carisimo y ademas fuga recursos de
// Windows si no se libera cada una.
//----------------------------------------------------------------------//
STATIC FUNCTION GetFontObjFor( cName, nSize, lBold )

   LOCAL cKey := cName + "|" + hb_ntos( nSize ) + "|" + IIF( lBold, "B", "N" )
   LOCAL i
   LOCAL oFont

   FOR i := 1 TO Len( aFontObjCache )
      IF aFontObjCache[ i ][ 1 ] == cKey
         RETURN aFontObjCache[ i ][ 2 ]
      ENDIF
   NEXT

   IF lBold
      DEFINE FONT oFont NAME cName SIZE 0, -nSize BOLD
   ELSE
      DEFINE FONT oFont NAME cName SIZE 0, -nSize
   ENDIF

   AAdd( aFontObjCache, { cKey, oFont } )

RETURN oFont

STATIC FUNCTION GetCellColorsFor( nCol )

   LOCAL nRow := oBrwGlobal:nArrayAt
   LOCAL nFore := CLR_BLACK
   LOCAL nBack := CLR_WHITE
   LOCAL nRGBFore, nRGBBack

   IF ValType( aCurFontColor ) == "A" .AND. nRow >= 1 .AND. nRow <= Len( aCurFontColor )
      IF nCol >= 1 .AND. nCol <= Len( aCurFontColor[ nRow ] )
         nRGBFore := aCurFontColor[ nRow ][ nCol ]
         IF nRGBFore >= 0
            nFore := RgbIntToColorRef( nRGBFore )
         ENDIF
      ENDIF
   ENDIF

   IF ValType( aCurBackColor ) == "A" .AND. nRow >= 1 .AND. nRow <= Len( aCurBackColor )
      IF nCol >= 1 .AND. nCol <= Len( aCurBackColor[ nRow ] )
         nRGBBack := aCurBackColor[ nRow ][ nCol ]
         IF nRGBBack >= 0
            nBack := RgbIntToColorRef( nRGBBack )
         ENDIF
      ENDIF
   ENDIF

RETURN { nFore, nBack }

//----------------------------------------------------------------------//
// El motor C devuelve los colores empaquetados como 0xRRGGBB (un entero
// comun, no un COLORREF de Windows). FiveWin espera un COLORREF armado
// con nRGB(r,g,b), asi que hay que separar los bytes y reconstruirlo.
//----------------------------------------------------------------------//
STATIC FUNCTION RgbIntToColorRef( nRGB24 )

   LOCAL nR := Int( nRGB24 / 65536 ) % 256
   LOCAL nG := Int( nRGB24 / 256 ) % 256
   LOCAL nB := nRGB24 % 256

RETURN nRGB( nR, nG, nB )

//----------------------------------------------------------------------//
// Codeblock usado por oCol:bDataStrAlign. Si el archivo tiene alineacion
// EXPLICITA para esta celda, esa gana. Si la celda esta en "General"
// (sin especificar), cae a la heuristica de columna (numeros a la
// derecha) -- que es, de hecho, tambien lo que hace Excel con "General".
//----------------------------------------------------------------------//
STATIC FUNCTION GetCellAlignFor( nCol )

   LOCAL nRow := oBrwGlobal:nArrayAt
   LOCAL nExplicit := 0

   IF ValType( aCurAlignFile ) == "A" .AND. nRow >= 1 .AND. nRow <= Len( aCurAlignFile )
      IF nCol >= 1 .AND. nCol <= Len( aCurAlignFile[ nRow ] )
         nExplicit := aCurAlignFile[ nRow ][ nCol ]
      ENDIF
   ENDIF

   DO CASE
      CASE nExplicit == 1
         RETURN AL_LEFT
      CASE nExplicit == 2
         RETURN AL_CENTER
      CASE nExplicit == 3
         RETURN AL_RIGHT
      OTHERWISE
         // "General": misma heuristica que se usaba antes, por columna
         IF ValType( aCurAlignHeuristic ) == "A" .AND. nCol <= Len( aCurAlignHeuristic ) ;
            .AND. aCurAlignHeuristic[ nCol ]
            RETURN AL_RIGHT
         ENDIF
         RETURN AL_LEFT
   ENDCASE

RETURN AL_LEFT

//----------------------------------------------------------------------//
// Alineacion EXPLICITA de cada celda, tal como la define el archivo
// (0=General 1=izq 2=centro 3=der). Cacheado por hoja.
//----------------------------------------------------------------------//
STATIC FUNCTION GetSheetAlignFile( nSheet )

   LOCAL i, aGrid
   LOCAL nCols, nFilas, nRow, nCol, aFila

   FOR i := 1 TO Len( aAlignFileCache )
      IF aAlignFileCache[ i ][ 1 ] == nSheet
         RETURN aAlignFileCache[ i ][ 2 ]
      ENDIF
   NEXT

   nCols  := XlsxMaxCol( hWbGlobal, nSheet )
   nFilas := XlsxMaxRow( hWbGlobal, nSheet )
   aGrid  := {}

   FOR nRow := 1 TO nFilas
      aFila := Array( nCols )
      FOR nCol := 1 TO nCols
         aFila[ nCol ] := XlsxCellAlign( hWbGlobal, nSheet, nRow, nCol )
      NEXT
      AAdd( aGrid, aFila )
   NEXT

   AAdd( aAlignFileCache, { nSheet, aGrid } )

RETURN aGrid

//----------------------------------------------------------------------//
// Grids de negrita / color de letra / color de fondo, por hoja. Igual
// patron que GetSheetColSpans / GetColumnWidths -- cacheados.
//----------------------------------------------------------------------//
STATIC FUNCTION GetSheetBold( nSheet )

   LOCAL i, aGrid
   LOCAL nCols, nFilas, nRow, nCol, aFila

   FOR i := 1 TO Len( aBoldCache )
      IF aBoldCache[ i ][ 1 ] == nSheet
         RETURN aBoldCache[ i ][ 2 ]
      ENDIF
   NEXT

   nCols  := XlsxMaxCol( hWbGlobal, nSheet )
   nFilas := XlsxMaxRow( hWbGlobal, nSheet )
   aGrid  := {}

   FOR nRow := 1 TO nFilas
      aFila := Array( nCols )
      FOR nCol := 1 TO nCols
         aFila[ nCol ] := XlsxCellBold( hWbGlobal, nSheet, nRow, nCol )
      NEXT
      AAdd( aGrid, aFila )
   NEXT

   AAdd( aBoldCache, { nSheet, aGrid } )

RETURN aGrid

STATIC FUNCTION GetSheetFontColor( nSheet )

   LOCAL i, aGrid
   LOCAL nCols, nFilas, nRow, nCol, aFila

   FOR i := 1 TO Len( aFontColorCache )
      IF aFontColorCache[ i ][ 1 ] == nSheet
         RETURN aFontColorCache[ i ][ 2 ]
      ENDIF
   NEXT

   nCols  := XlsxMaxCol( hWbGlobal, nSheet )
   nFilas := XlsxMaxRow( hWbGlobal, nSheet )
   aGrid  := {}

   FOR nRow := 1 TO nFilas
      aFila := Array( nCols )
      FOR nCol := 1 TO nCols
         aFila[ nCol ] := XlsxCellFontColor( hWbGlobal, nSheet, nRow, nCol )
      NEXT
      AAdd( aGrid, aFila )
   NEXT

   AAdd( aFontColorCache, { nSheet, aGrid } )

RETURN aGrid

STATIC FUNCTION GetSheetFontName( nSheet )

   LOCAL i, aGrid
   LOCAL nCols, nFilas, nRow, nCol, aFila

   FOR i := 1 TO Len( aFontNameCache )
      IF aFontNameCache[ i ][ 1 ] == nSheet
         RETURN aFontNameCache[ i ][ 2 ]
      ENDIF
   NEXT

   nCols  := XlsxMaxCol( hWbGlobal, nSheet )
   nFilas := XlsxMaxRow( hWbGlobal, nSheet )
   aGrid  := {}

   FOR nRow := 1 TO nFilas
      aFila := Array( nCols )
      FOR nCol := 1 TO nCols
         aFila[ nCol ] := XlsxCellFontName( hWbGlobal, nSheet, nRow, nCol )
      NEXT
      AAdd( aGrid, aFila )
   NEXT

   AAdd( aFontNameCache, { nSheet, aGrid } )

RETURN aGrid

STATIC FUNCTION GetSheetFontSize( nSheet )

   LOCAL i, aGrid
   LOCAL nCols, nFilas, nRow, nCol, aFila

   FOR i := 1 TO Len( aFontSizeCache )
      IF aFontSizeCache[ i ][ 1 ] == nSheet
         RETURN aFontSizeCache[ i ][ 2 ]
      ENDIF
   NEXT

   nCols  := XlsxMaxCol( hWbGlobal, nSheet )
   nFilas := XlsxMaxRow( hWbGlobal, nSheet )
   aGrid  := {}

   FOR nRow := 1 TO nFilas
      aFila := Array( nCols )
      FOR nCol := 1 TO nCols
         aFila[ nCol ] := XlsxCellFontSize( hWbGlobal, nSheet, nRow, nCol )
      NEXT
      AAdd( aGrid, aFila )
   NEXT

   AAdd( aFontSizeCache, { nSheet, aGrid } )

RETURN aGrid

STATIC FUNCTION GetSheetBackColor( nSheet )

   LOCAL i, aGrid
   LOCAL nCols, nFilas, nRow, nCol, aFila

   FOR i := 1 TO Len( aBackColorCache )
      IF aBackColorCache[ i ][ 1 ] == nSheet
         RETURN aBackColorCache[ i ][ 2 ]
      ENDIF
   NEXT

   nCols  := XlsxMaxCol( hWbGlobal, nSheet )
   nFilas := XlsxMaxRow( hWbGlobal, nSheet )
   aGrid  := {}

   FOR nRow := 1 TO nFilas
      aFila := Array( nCols )
      FOR nCol := 1 TO nCols
         aFila[ nCol ] := XlsxCellBackColor( hWbGlobal, nSheet, nRow, nCol )
      NEXT
      AAdd( aGrid, aFila )
   NEXT

   AAdd( aBackColorCache, { nSheet, aGrid } )

RETURN aGrid

//----------------------------------------------------------------------//
// Para cada columna de la hoja, indica si conviene alinearla a la
// derecha (mayoria de las celdas no vacias son numericas segun el motor
// C). Cacheado por hoja -- no cambia mientras no se recargue el archivo.
//----------------------------------------------------------------------//
STATIC FUNCTION GetColumnAlignment( nSheet )

   LOCAL i, aAlign
   LOCAL nCols, nFilas, nRow, nCol, nTipo, nNumCount, nTotalCount

   FOR i := 1 TO Len( aAlignCache )
      IF aAlignCache[ i ][ 1 ] == nSheet
         RETURN aAlignCache[ i ][ 2 ]
      ENDIF
   NEXT

   nCols  := XlsxMaxCol( hWbGlobal, nSheet )
   nFilas := XlsxMaxRow( hWbGlobal, nSheet )
   aAlign := Array( nCols )

   FOR nCol := 1 TO nCols
      nNumCount := 0
      nTotalCount := 0
      FOR nRow := 1 TO nFilas
         nTipo := XlsxCellType( hWbGlobal, nSheet, nRow, nCol )
         IF nTipo != 0        /* 0 = XLCT_EMPTY */
            nTotalCount++
            IF nTipo == 2     /* 2 = XLCT_NUMBER */
               nNumCount++
            ENDIF
         ENDIF
      NEXT
      aAlign[ nCol ] := ( nTotalCount > 0 .AND. ( nNumCount / nTotalCount ) >= 0.5 )
   NEXT

   AAdd( aAlignCache, { nSheet, aAlign } )

RETURN aAlign

//----------------------------------------------------------------------//
// Wrapper para el boton Recalcular: recalcula y refresca el grid.
// (Separado de RecalcularHoja para evitar pasar dos llamadas separadas
// por coma en la clausula ACTION del boton, que no matchea bien el
// patron del comando @...BUTTON.)
//----------------------------------------------------------------------//
STATIC FUNCTION RecalcularYRefrescar()

   RecalcularHoja( oTabsGlobal:nOption )
   CargarHoja( oTabsGlobal:nOption )

RETURN NIL

//----------------------------------------------------------------------//
// MOTOR CHICO: recalcula todas las formulas de una hoja contra los
// valores ACTUALES de aData (que ya reflejan cualquier edicion hecha en
// pantalla), y deja el resultado en la propia aData (modo valor).
// 3 pasadas de punto fijo para que formulas encadenadas se acomoden.
//----------------------------------------------------------------------//
STATIC FUNCTION RecalcularHoja( nSheet )

   LOCAL aData := GetSheetData( nSheet, .F. )
   LOCAL aForm := GetSheetFormulas( nSheet )
   LOCAL nPass, nRow, nCol
   LOCAL nRes

   FOR nPass := 1 TO 3
      FOR nRow := 1 TO Len( aForm )
         FOR nCol := 1 TO Len( aForm[ nRow ] )
            IF ! Empty( aForm[ nRow ][ nCol ] )
               nRes := EvalFormula( aForm[ nRow ][ nCol ], aData )
               IF lEvalOk
                  aData[ nRow ][ nCol ] := NumToStr( nRes )
               ENDIF
               // si lEvalOk es .F. (referencia a otra hoja, funcion no
               // soportada), dejamos aData tal como estaba -- el valor
               // cacheado original del archivo, o el de una pasada
               // anterior -- en vez de pisarlo con un 0 incorrecto.
            ENDIF
         NEXT
      NEXT
   NEXT

RETURN NIL

//----------------------------------------------------------------------//
// Guarda TODAS las hojas a una copia nueva, nunca sobre el original.
// Siempre usa el modo VALOR (lFormulas = .F.).
//----------------------------------------------------------------------//
STATIC FUNCTION GuardarLibro()

   LOCAL hW := XlsxwCreate()
   LOCAL nSheet, nNewIdx, nRow, nCol
   LOCAL aData
   LOCAL nPos := RAt( ".", cArchivoGlobal )
   LOCAL cOut := IIF( nPos > 0, Left( cArchivoGlobal, nPos - 1 ), cArchivoGlobal ) + "_editado.xlsx"

   FOR nSheet := 1 TO Len( aSheetNames )
      aData := GetSheetData( nSheet, .F. )
      nNewIdx := XlsxwAddSheet( hW, aSheetNames[ nSheet ] )
      FOR nRow := 1 TO Len( aData )
         FOR nCol := 1 TO Len( aData[ nRow ] )
            IF ! Empty( aData[ nRow ][ nCol ] )
               XlsxwSetCell( hW, nNewIdx, nRow, nCol, aData[ nRow ][ nCol ] )
            ENDIF
         NEXT
      NEXT
   NEXT

   IF XlsxwSave( hW, cOut )
      MsgAlert( "Guardado como:" + Chr(13) + cOut, "OK" )
   ELSE
      MsgAlert( "Error al guardar", "Error" )
   ENDIF

   XlsxwFree( hW )

RETURN NIL

/* ======================================================================
   MOTOR CHICO DE FORMULAS -- parser recursivo-descendente en Harbour.
   Gramatica:
     expr    := term { ('+'|'-') term }
     term    := factor { ('*'|'/') factor }
     factor  := '-' factor | '(' expr ')' | numero | celda | funcion(rango)
   ====================================================================== */

//----------------------------------------------------------------------//
// Punto de entrada: evalua cFormula (sin el "=" inicial) contra aGrid
// (grilla de valores, misma forma que aData) y devuelve un numero.
//----------------------------------------------------------------------//
STATIC FUNCTION EvalFormula( cFormula, aGrid )

   LOCAL nResult

   sExpr := Upper( cFormula )
   nExprPos := 1
   aEvalGrid := aGrid
   lEvalOk := .T.

   // "Hoja2!A1" -- referencia a otra hoja: el motor chico no la soporta.
   // Lo detectamos ANTES de parsear (en vez de dejar que CellRefToRowCol
   // interprete "HOJA2" como si fuera una referencia de celda valida,
   // lo que daria un resultado incorrecto en silencio).
   IF At( "!", sExpr ) > 0
      lEvalOk := .F.
      RETURN 0
   ENDIF

   nResult := ParseExpr()

RETURN nResult

STATIC FUNCTION CurChar()
   IF nExprPos > Len( sExpr )
      RETURN ""
   ENDIF
RETURN SubStr( sExpr, nExprPos, 1 )

STATIC FUNCTION SkipSpaces()
   DO WHILE CurChar() == " "
      nExprPos++
   ENDDO
RETURN NIL

STATIC FUNCTION ParseExpr()

   LOCAL nVal := ParseTerm()
   LOCAL cOp

   DO WHILE .T.
      SkipSpaces()
      cOp := CurChar()
      IF cOp == "+"
         nExprPos++
         nVal += ParseTerm()
      ELSEIF cOp == "-"
         nExprPos++
         nVal -= ParseTerm()
      ELSE
         EXIT
      ENDIF
   ENDDO

RETURN nVal

STATIC FUNCTION ParseTerm()

   LOCAL nVal := ParseFactor()
   LOCAL cOp
   LOCAL nDiv

   DO WHILE .T.
      SkipSpaces()
      cOp := CurChar()
      IF cOp == "*"
         nExprPos++
         nVal *= ParseFactor()
      ELSEIF cOp == "/"
         nExprPos++
         nDiv := ParseFactor()
         IF nDiv == 0
            nVal := 0
         ELSE
            nVal := nVal / nDiv
         ENDIF
      ELSE
         EXIT
      ENDIF
   ENDDO

RETURN nVal

STATIC FUNCTION ParseFactor()

   LOCAL cCh
   LOCAL nVal
   LOCAL cToken

   SkipSpaces()
   cCh := CurChar()

   IF cCh == "-"
      nExprPos++
      RETURN -ParseFactor()
   ELSEIF cCh == "("
      nExprPos++
      nVal := ParseExpr()
      SkipSpaces()
      IF CurChar() == ")"
         nExprPos++
      ENDIF
      RETURN nVal
   ELSEIF ( cCh >= "0" .AND. cCh <= "9" ) .OR. cCh == "."
      RETURN ParseNumber()
   ELSEIF cCh >= "A" .AND. cCh <= "Z"
      cToken := ParseIdent()
      SkipSpaces()
      IF CurChar() == "("
         RETURN ParseFuncCall( cToken )
      ELSE
         RETURN CellRefValue( cToken )
      ENDIF
   ENDIF

RETURN 0

STATIC FUNCTION ParseNumber()

   LOCAL nStart := nExprPos
   LOCAL cCh

   DO WHILE .T.
      cCh := CurChar()
      IF ( cCh >= "0" .AND. cCh <= "9" ) .OR. cCh == "."
         nExprPos++
      ELSE
         EXIT
      ENDIF
   ENDDO

RETURN Val( SubStr( sExpr, nStart, nExprPos - nStart ) )

STATIC FUNCTION ParseIdent()

   LOCAL nStart := nExprPos
   LOCAL cCh

   DO WHILE .T.
      cCh := CurChar()
      IF ( cCh >= "A" .AND. cCh <= "Z" ) .OR. ( cCh >= "0" .AND. cCh <= "9" )
         nExprPos++
      ELSE
         EXIT
      ENDIF
   ENDDO

RETURN SubStr( sExpr, nStart, nExprPos - nStart )

//----------------------------------------------------------------------//
// "AB12" -> { nRow, nCol } (base 1). {0,0} si no es una referencia valida.
//----------------------------------------------------------------------//
STATIC FUNCTION CellRefToRowCol( cRef )

   LOCAL i := 1
   LOCAL nCol := 0
   LOCAL nRow := 0
   LOCAL cCh

   DO WHILE i <= Len( cRef ) .AND. SubStr( cRef, i, 1 ) >= "A" .AND. SubStr( cRef, i, 1 ) <= "Z"
      nCol := nCol * 26 + ( Asc( SubStr( cRef, i, 1 ) ) - Asc( "A" ) + 1 )
      i++
   ENDDO
   DO WHILE i <= Len( cRef ) .AND. SubStr( cRef, i, 1 ) >= "0" .AND. SubStr( cRef, i, 1 ) <= "9"
      nRow := nRow * 10 + Val( SubStr( cRef, i, 1 ) )
      i++
   ENDDO

RETURN { nRow, nCol }

STATIC FUNCTION CellRefValue( cRef )

   LOCAL aRC := CellRefToRowCol( cRef )
   LOCAL nRow := aRC[ 1 ]
   LOCAL nCol := aRC[ 2 ]

   IF nRow < 1 .OR. nCol < 1 .OR. nRow > Len( aEvalGrid ) .OR. nCol > Len( aEvalGrid[ nRow ] )
      RETURN 0
   ENDIF
   IF Empty( aEvalGrid[ nRow ][ nCol ] )
      RETURN 0
   ENDIF

RETURN Val( aEvalGrid[ nRow ][ nCol ] )

//----------------------------------------------------------------------//
// Llama a una funcion tipo SUM(A1:B10). Asume que ya se consumio el
// nombre de la funcion; nExprPos apunta al '(' de apertura.
//----------------------------------------------------------------------//
STATIC FUNCTION ParseFuncCall( cFuncName )

   LOCAL cRange, nArgStart, nColonPos
   LOCAL aRC1, aRC2, nR1, nR2, nC1, nC2, nR, nC
   LOCAL nSum := 0, nCount := 0
   LOCAL nResult := 0

   nExprPos++   /* consume '(' */
   SkipSpaces()
   nArgStart := nExprPos
   DO WHILE CurChar() != ")" .AND. CurChar() != ""
      nExprPos++
   ENDDO
   cRange := SubStr( sExpr, nArgStart, nExprPos - nArgStart )
   IF CurChar() == ")"
      nExprPos++
   ENDIF

   nColonPos := At( ":", cRange )
   IF nColonPos > 0
      aRC1 := CellRefToRowCol( Left( cRange, nColonPos - 1 ) )
      aRC2 := CellRefToRowCol( SubStr( cRange, nColonPos + 1 ) )
   ELSE
      aRC1 := CellRefToRowCol( cRange )
      aRC2 := aRC1
   ENDIF

   nR1 := Min( aRC1[ 1 ], aRC2[ 1 ] )
   nR2 := Max( aRC1[ 1 ], aRC2[ 1 ] )
   nC1 := Min( aRC1[ 2 ], aRC2[ 2 ] )
   nC2 := Max( aRC1[ 2 ], aRC2[ 2 ] )

   FOR nR := nR1 TO nR2
      FOR nC := nC1 TO nC2
         IF nR >= 1 .AND. nC >= 1 .AND. nR <= Len( aEvalGrid ) .AND. nC <= Len( aEvalGrid[ nR ] )
            IF ! Empty( aEvalGrid[ nR ][ nC ] )
               nSum += Val( aEvalGrid[ nR ][ nC ] )
               nCount++
            ENDIF
         ENDIF
      NEXT
   NEXT

   DO CASE
      CASE cFuncName == "SUM" .OR. cFuncName == "SUMA"
         nResult := nSum
      CASE cFuncName == "AVERAGE" .OR. cFuncName == "PROMEDIO"
         nResult := IIF( nCount > 0, nSum / nCount, 0 )
      CASE cFuncName == "COUNT" .OR. cFuncName == "CONTAR"
         nResult := nCount
      OTHERWISE
         nResult := 0
         lEvalOk := .F.   // funcion no soportada por el motor chico -- no pisar el valor existente
   ENDCASE

RETURN nResult

//----------------------------------------------------------------------//
// numero -> texto limpio (sin ceros de mas), para guardar en aData.
//----------------------------------------------------------------------//
STATIC FUNCTION NumToStr( n )

   LOCAL c

   IF n == Int( n )
      c := AllTrim( Str( n, 18, 0 ) )
   ELSE
      c := AllTrim( Str( n, 18, 6 ) )
      DO WHILE Right( c, 1 ) == "0"
         c := Left( c, Len( c ) - 1 )
      ENDDO
      IF Right( c, 1 ) == "."
         c := Left( c, Len( c ) - 1 )
      ENDIF
   ENDIF

RETURN c
