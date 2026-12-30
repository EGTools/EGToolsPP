# Manual de funciones EGTools++ (Español)

**EGTools++** es un complemento `.xll` de archivo único que lleva las funciones modernas de Microsoft 365 a versiones antiguas de Excel (2010 en adelante; solo Windows, sin instalador ni permisos de administrador). Ofrece XLOOKUP, FILTER, TEXTSPLIT, GROUPBY, funciones REGEX y más, de forma idéntica en todas las versiones: se registran con su nombre original (drop-in) cuando el host no tiene la función nativa, o con el prefijo `EG.` cuando sí existe. Incluye además una cinta de utilidades prácticas (copiar celdas visibles, combinar correspondencia, generador de calendarios).

Descarga: [GitHub Releases](https://github.com/EGTools/EGToolsPP/releases) · Código y soporte: [repositorio de GitHub](https://github.com/EGTools/EGToolsPP)

Referencia detallada de cada función. Al hacer clic en el nombre de una función en la información de IntelliSense se abre la página correspondiente.

## Funciones de compatibilidad con MS Excel (73)

### Excel 2013 (28)

- [ARABIC](functions/excel-2013/ARABIC.md)
- [BASE](functions/excel-2013/BASE.md)
- [BITAND](functions/excel-2013/BITAND.md)
- [BITLSHIFT](functions/excel-2013/BITLSHIFT.md)
- [BITOR](functions/excel-2013/BITOR.md)
- [BITRSHIFT](functions/excel-2013/BITRSHIFT.md)
- [BITXOR](functions/excel-2013/BITXOR.md)
- [CEILING.MATH](functions/excel-2013/CEILING.MATH.md)
- [COMBINA](functions/excel-2013/COMBINA.md)
- [DAYS](functions/excel-2013/DAYS.md)
- [DECIMAL](functions/excel-2013/DECIMAL.md)
- [ENCODEURL](functions/excel-2013/ENCODEURL.md)
- [FILTERXML](functions/excel-2013/FILTERXML.md)
- [FLOOR.MATH](functions/excel-2013/FLOOR.MATH.md)
- [FORMULATEXT](functions/excel-2013/FORMULATEXT.md)
- [IFNA](functions/excel-2013/IFNA.md)
- [ISFORMULA](functions/excel-2013/ISFORMULA.md)
- [ISOWEEKNUM](functions/excel-2013/ISOWEEKNUM.md)
- [NUMBERVALUE](functions/excel-2013/NUMBERVALUE.md)
- [PDURATION](functions/excel-2013/PDURATION.md)
- [PERMUTATIONA](functions/excel-2013/PERMUTATIONA.md)
- [RRI](functions/excel-2013/RRI.md)
- [SHEET](functions/excel-2013/SHEET.md)
- [SHEETS](functions/excel-2013/SHEETS.md)
- [UNICHAR](functions/excel-2013/UNICHAR.md)
- [UNICODE](functions/excel-2013/UNICODE.md)
- [WEBSERVICE](functions/excel-2013/WEBSERVICE.md)
- [XOR](functions/excel-2013/XOR.md)

### Excel 2016/2019 (6)

- [CONCAT](functions/excel-2016-2019/CONCAT.md)
- [IFS](functions/excel-2016-2019/IFS.md)
- [MAXIFS](functions/excel-2016-2019/MAXIFS.md)
- [MINIFS](functions/excel-2016-2019/MINIFS.md)
- [SWITCH](functions/excel-2016-2019/SWITCH.md)
- [TEXTJOIN](functions/excel-2016-2019/TEXTJOIN.md)

### Excel 2021 (9)

- [FILTER](functions/excel-2021/FILTER.md)
- [LET](functions/excel-2021/LET.md)
- [RANDARRAY](functions/excel-2021/RANDARRAY.md)
- [SEQUENCE](functions/excel-2021/SEQUENCE.md)
- [SORT](functions/excel-2021/SORT.md)
- [SORTBY](functions/excel-2021/SORTBY.md)
- [UNIQUE](functions/excel-2021/UNIQUE.md)
- [XLOOKUP](functions/excel-2021/XLOOKUP.md)
- [XMATCH](functions/excel-2021/XMATCH.md)

### Excel 2024 (17)

- [ARRAYTOTEXT](functions/excel-2024/ARRAYTOTEXT.md)
- [CHOOSECOLS](functions/excel-2024/CHOOSECOLS.md)
- [CHOOSEROWS](functions/excel-2024/CHOOSEROWS.md)
- [DROP](functions/excel-2024/DROP.md)
- [EXPAND](functions/excel-2024/EXPAND.md)
- [HSTACK](functions/excel-2024/HSTACK.md)
- [IMAGE](functions/excel-2024/IMAGE.md)
- [TAKE](functions/excel-2024/TAKE.md)
- [TEXTAFTER](functions/excel-2024/TEXTAFTER.md)
- [TEXTBEFORE](functions/excel-2024/TEXTBEFORE.md)
- [TEXTSPLIT](functions/excel-2024/TEXTSPLIT.md)
- [TOCOL](functions/excel-2024/TOCOL.md)
- [TOROW](functions/excel-2024/TOROW.md)
- [VALUETOTEXT](functions/excel-2024/VALUETOTEXT.md)
- [VSTACK](functions/excel-2024/VSTACK.md)
- [WRAPCOLS](functions/excel-2024/WRAPCOLS.md)
- [WRAPROWS](functions/excel-2024/WRAPROWS.md)

### Microsoft 365 (13)

- [FLATTEN](functions/microsoft-365/FLATTEN.md) — Microsoft 365 (novedad de 2026)
- [GROUPBY](functions/microsoft-365/GROUPBY.md)
- [HAS](functions/microsoft-365/HAS.md) — Microsoft 365 (novedad de 2026)
- [HASALL](functions/microsoft-365/HASALL.md) — Microsoft 365 (novedad de 2026)
- [HASANY](functions/microsoft-365/HASANY.md) — Microsoft 365 (novedad de 2026)
- [IMPORTCSV](functions/microsoft-365/IMPORTCSV.md) — Microsoft 365 (novedad de 2026)
- [IMPORTTEXT](functions/microsoft-365/IMPORTTEXT.md) — Microsoft 365 (novedad de 2026)
- [PERCENTOF](functions/microsoft-365/PERCENTOF.md)
- [PIVOTBY](functions/microsoft-365/PIVOTBY.md)
- [REGEXEXTRACT](functions/microsoft-365/REGEXEXTRACT.md)
- [REGEXREPLACE](functions/microsoft-365/REGEXREPLACE.md)
- [REGEXTEST](functions/microsoft-365/REGEXTEST.md)
- [TRIMRANGE](functions/microsoft-365/TRIMRANGE.md)

## Funciones de compatibilidad con Google Sheets (7)

- [GOOGLETRANSLATE](functions/google/GOOGLETRANSLATE.md)
- [GTRS](functions/google/GTRS.md)
- [IMPORTDATA](functions/google/IMPORTDATA.md)
- [IMPORTFEED](functions/google/IMPORTFEED.md)
- [IMPORTHTML](functions/google/IMPORTHTML.md)
- [IMPORTRANGE](functions/google/IMPORTRANGE.md)
- [QUERY](functions/google/QUERY.md)

## Funciones exclusivas de EGTools (53)

### Búsqueda y referencia (3)

- [COMPARELIST](functions/eg-lookup/COMPARELIST.md)
- [ILOOKUP](functions/eg-lookup/ILOOKUP.md)
- [MVLOOKUP](functions/eg-lookup/MVLOOKUP.md)

### Datos y matrices (5)

- [ADVANCEDFILTER](functions/eg-data/ADVANCEDFILTER.md)
- [BIGNUMBER](functions/eg-data/BIGNUMBER.md)
- [EXPLODE](functions/eg-data/EXPLODE.md)
- [TEXTNUMSORT](functions/eg-data/TEXTNUMSORT.md)
- [UNPIVOT](functions/eg-data/UNPIVOT.md)

### Texto (4)

- [STREXT](functions/eg-text/STREXT.md)
- [TEXTBETWEEN](functions/eg-text/TEXTBETWEEN.md)
- [TEXTREPLACE](functions/eg-text/TEXTREPLACE.md)
- [TRIMENDS](functions/eg-text/TRIMENDS.md)

### Fecha y hora (4)

- [MONTHBYWEEK](functions/eg-datetime/MONTHBYWEEK.md)
- [NETWORKHOUR](functions/eg-datetime/NETWORKHOUR.md)
- [TODATETIME](functions/eg-datetime/TODATETIME.md)
- [WEEKNUMOFMONTH](functions/eg-datetime/WEEKNUMOFMONTH.md)

### Información y fórmulas (4)

- [DIRFOLDER](functions/eg-info/DIRFOLDER.md)
- [EVAL](functions/eg-info/EVAL.md)
- [SHEETLIST](functions/eg-info/SHEETLIST.md)
- [TOTALPAGES](functions/eg-info/TOTALPAGES.md)

### Color y celdas visibles (5)

- [COUNTIFCOLOR](functions/eg-visible/COUNTIFCOLOR.md)
- [DISPLAYCOLOR](functions/eg-visible/DISPLAYCOLOR.md)
- [ISVISIBLE](functions/eg-visible/ISVISIBLE.md)
- [SUMIFCOLOR](functions/eg-visible/SUMIFCOLOR.md)
- [VISIBLEAGGR](functions/eg-visible/VISIBLEAGGR.md)

### Imágenes y códigos de barras (6)

- [BARCODE](functions/eg-image/BARCODE.md)
- [CODE128](functions/eg-image/CODE128.md)
- [DATAMATRIX](functions/eg-image/DATAMATRIX.md)
- [QRCODE](functions/eg-image/QRCODE.md)
- [READBARCODE](functions/eg-image/READBARCODE.md)
- [READGS1](functions/eg-image/READGS1.md)

### Web y API (3)

- [DECODEURL](functions/eg-web/DECODEURL.md)
- [JSONFILTER](functions/eg-web/JSONFILTER.md)
- [RESTAPI](functions/eg-web/RESTAPI.md)

### Datos de Corea (11)

- [ADDRESSMAP](functions/eg-korea/ADDRESSMAP.md)
- [BRNSTATUS](functions/eg-korea/BRNSTATUS.md)
- [EXRATE](functions/eg-korea/EXRATE.md)
- [GEOADDRESS](functions/eg-korea/GEOADDRESS.md)
- [GEOCODER](functions/eg-korea/GEOCODER.md)
- [GEOSEARCH](functions/eg-korea/GEOSEARCH.md)
- [HANTONUMBER](functions/eg-korea/HANTONUMBER.md)
- [KOREANHOLIDAYS](functions/eg-korea/KOREANHOLIDAYS.md)
- [SEARCHADDRESS](functions/eg-korea/SEARCHADDRESS.md)
- [TOLUNAR](functions/eg-korea/TOLUNAR.md)
- [TOSOLAR](functions/eg-korea/TOSOLAR.md)

### Calidad y producción (8)

- [BOMTREE](functions/eg-quality/BOMTREE.md)
- [CP](functions/eg-quality/CP.md)
- [CPK](functions/eg-quality/CPK.md)
- [SAMPLINGAC](functions/eg-quality/SAMPLINGAC.md)
- [SAMPLINGLABEL](functions/eg-quality/SAMPLINGLABEL.md)
- [SAMPLINGRE](functions/eg-quality/SAMPLINGRE.md)
- [SAMPLINGSIZE](functions/eg-quality/SAMPLINGSIZE.md)
- [SUMBYBOM](functions/eg-quality/SUMBYBOM.md)

## Menú de la cinta

Funciones disponibles en la pestaña `EGTools` de la cinta. Consulte la [descripción general de la cinta](ribbon/README.md) para ver la disposición completa.

### Celdas visibles

- [Celdas visibles — Copiar celdas visibles · Copiar todo · Pegar valores/fórmulas/todo](ribbon/visible-cells.md)

### Combinar/Separar celdas

- [Combinar/Separar celdas — Combinar valores iguales · Combinar conservando valores · Combinar sin/con formato · Combinar filas/columnas · Separar y rellenar · Separar a filas/columnas](ribbon/merge-split.md)

### Imagen

- [Imagen — Insertar imagen · Insertar por nombre · Insertar en formulario · Ajustar selección · Ajustar todo · Exportar todo](ribbon/pictures.md)

### Calendario

- [Calendario — Mensual · Anual A/B · Semanal · Diaria A/B](ribbon/calendar.md)

### Formularios

- [Formularios — Crear etiquetas](ribbon/forms.md) · [Combinar correspondencia](ribbon/mailmerge.md)

### Herramientas

- [Herramientas — Eliminar estilos · Eliminar nombres · Limpiar errores · Limpiar texto vacío · Ordenar notas · Cambiar color de bordes · Trazar forma · Fijar valores UDF · Aplicar CheckBox · Recalcular todo](ribbon/utilities.md)

### EGTools

- [Aplicar compatibilidad](ribbon/apply-compat.md)
- [Restaurar funciones nativas](ribbon/restore-native.md)
- [Celdas de lista/matriz → texto](ribbon/list-to-text.md)
- [Configuración SMTP](ribbon/smtp-settings.md)
- [Administrar claves API](ribbon/api-keys.md)

### Menú contextual

- [Menú contextual de celda — Selector de fecha · Abrir URL](ribbon/context-menu.md)

### Alineación en Inicio

- [Grupo Alineación de la pestaña Inicio — Centrar en la selección](ribbon/home-alignment.md)

