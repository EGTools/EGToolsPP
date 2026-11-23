# EXRATE

**Categoría**: función exclusiva de EGTools

Consulta el tipo de cambio estándar en KRW para una fecha (hasta 10 días atrás).

## Sintaxis

```
=EXRATE([moneda], [fecha])
```

## Argumentos

| Argumento | Obligatorio | Descripción |
|---|---|---|
| moneda | Opcional | código de 3 letras, p. ej. USD (por defecto) |
| fecha | Opcional | fecha o texto de fecha, p. ej. "2026-11-20" (por defecto hoy); valores no válidos dan #VALUE! |

## Devuelve

Devuelve el tipo de cambio de referencia en wones coreanos (KRW) como un valor escalar numérico. Devuelve #VALUE! si la fecha es una celda vacía, una cadena vacía, un texto no convertible, un valor lógico, un valor de error, un número fuera del rango de fechas válido (0, negativo, posterior a 9999-12-31) o una fecha futura. Las fechas anteriores al 1990-03-02 (inicio del sistema de tipo de cambio medio de mercado) devuelven #N/A sin consultar la red; si el código de moneda no es compatible o no hay tipo de cambio publicado en el rango retroactivo de 10 días, también devuelve #N/A.

## Ejemplos

| Fórmula | Resultado | Descripción |
|---|---|---|
| `=EXRATE("USD")` |  | El resultado depende de la fecha de consulta y de la red |
| `=EXRATE("USD","2026-11-20")` |  | Fecha como texto — el resultado depende de la red |
| `=EXRATE("USD",DATE(2026,11,20))` |  | Fecha como número de serie — el resultado depende de la red |
| `=EXRATE("USD",2026-11-20)` | #N/A | Sin comillas es una resta (1995 = 1905-06-17), por lo que da #N/A |

## Notas

- Consulta por HTTP el tipo de cambio de referencia de smbs.biz (Seoul Money Brokerage Services) — se requiere conexión de red.
- Si no hay tipo publicado para la fecha indicada, la consulta retrocede hasta 10 días (para cubrir los festivos).
- La fecha admite un número de serie de fecha (se ignora la parte horaria) o un texto que DATEVALUE pueda convertir ("2026-11-20", "2026/11/20", "2026-11-20 15:30"). También se acepta el formato coreano con puntos ("2026.11.20", "2026.11.20."); se recortan los espacios iniciales y finales.
- CNY se convierte automáticamente en CNH. Está registrada como no macro y segura para subprocesos, por lo que se recalcula en paralelo.
- Una matriz en la moneda y la fecha devuelve #VALUE!; para varios elementos, copie la fórmula fila por fila.
- Escribir `=EXRATE("USD", 2026-11-20)` sin comillas es una operación aritmética (2026-11-20 = 1995 → 1905-06-17) y devuelve #N/A; póngala entre comillas como `"2026-11-20"` o use `DATE(2026,11,20)`.
- Compatibilidad: Excel 2010+. Se registra siempre como `EXRATE` en todas las versiones de Excel.
