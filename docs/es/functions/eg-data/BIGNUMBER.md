# BIGNUMBER

**Categoría**: función exclusiva de EGTools

Calcula con números que superan el límite de 15 dígitos de Excel. Los resultados de más de 15 dígitos se devuelven como texto con separadores de miles.

## Sintaxis

```
=BIGNUMBER(operación, [decimales], valor1, ...)
```

## Argumentos

| Argumento | Obligatorio | Descripción |
|---|---|---|
| operación | Obligatorio | operador o función como texto: + - * / SUM AVERAGE MAX MIN STDEV.S STDEV.P VAR.S VAR.P PRODUCT COUNT MEDIAN MOD POWER |
| decimales | Opcional | decimales para redondear; si se omite, resultado exacto (0 para /, AVERAGE, STDEV, VAR y POWER negativo) |
| valor1 | Obligatorio | número, texto numérico (admite 1,234,567) o rango; escriba 16 o más dígitos como texto |
| … | Opcional | Los argumentos anteriores se pueden repetir |

## Devuelve

Devuelve un número si el resultado tiene 15 dígitos o menos en total (parte entera más decimales); si no, texto con separadores de miles. Devuelve #VALUE! si la operación no existe o un valor no se puede leer como número, #DIV/0! al dividir por cero o si faltan valores, y #NUM! si el texto del resultado supera el límite de la celda (32,767 caracteres, o 24,576 dígitos en un entero positivo).

## Ejemplos

| Fórmula | Resultado | Descripción |
|---|---|---|
| `=BIGNUMBER("+",,"1,234,567,890,123,456,789",1)` | 1,234,567,890,123,456,790 | Suma de más de 15 dígitos |
| `=BIGNUMBER("*",,"123,456,789,012","987,654,321")` | 121,932,631,124,487,120,852 | Producto de más de 15 dígitos |
| `=BIGNUMBER("+",,0.1,0.2)` | 0.3 | Hasta 15 dígitos: se devuelve como número |
| `=BIGNUMBER("/",20,1,3)` | 0.33333333333333333333 | División con 20 decimales |
| `=BIGNUMBER("STDEV.S",3,{1,2,3,4})` | 1.291 | Desviación estándar de la muestra, 3 decimales |
| `=BIGNUMBER("POWER",,2,100)` | 1,267,650,600,228,229,401,496,703,205,376 | 2 elevado a 100 |
| `=BIGNUMBER("MOD",,"123,456,789,012,345,678,901",97)` | 31 | Resto de un número grande |
| `=BIGNUMBER("MEDIAN",,{4,1,3,2})` | 2.5 | Mediana |

## Notas

- Escriba como texto los números de 16 o más dígitos (celda con formato de texto o entre comillas). Si se escriben como número, Excel cambia a 0 los dígitos a partir del 16.º, por lo que las celdas numéricas de 10^15 o más devuelven #VALUE!. El texto dentro de una fórmula admite 255 caracteres; para números más largos use una referencia de celda.
- En el texto, la coma separa los miles y el punto es el separador decimal. Los valores cuyos grupos no son de tres dígitos, como "1,5", devuelven #VALUE!.
- Si se omiten los decimales, + - * SUM MAX MIN PRODUCT COUNT MEDIAN MOD POWER devuelven el valor exacto, y / AVERAGE STDEV VAR y POWER con exponente negativo redondean a un entero. El redondeo es igual al de ROUND y admite decimales negativos.
- Con varios valores, - y / se calculan de izquierda a derecha. Las celdas vacías cuentan como 0 en los operadores (+ - * /), MOD y POWER y se omiten en las funciones (SUM, etc.).
- MOD (número, divisor) y POWER (base, exponente) requieren exactamente dos valores. El resultado de MOD tiene el signo del divisor y el exponente de POWER debe ser entero (si no, #NUM!). COUNT cuenta solo los valores legibles como número e ignora el texto y las celdas con error.
- SUM y otras funciones de Excel ignoran los resultados devueltos como texto; use también BIGNUMBER en los cálculos posteriores. Se aceptan además formas como STDEV_S, VAR_P y AVR.
- Compatibilidad: Excel 2010+. Se registra siempre como `BIGNUMBER` en todas las versiones de Excel.
