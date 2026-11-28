# Documento 04: Funciones Esenciales de Excel para "Mi Tienda de Ropa"

> **Bloque 1 del diplomado**: Uso de funciones nativas antes de Power Pivot.
> Este documento resume las funciones críticas que los participantes deben dominar
> para limpiar, calcular y dar forma a los datos antes de llevar el modelo a Power Pivot.

---

## Tabla rápida: ¿Qué función usar para qué?

| Objetivo | Función principal | Secundaria | Ejemplo en el proyecto |
|----------|-------------------|------------|------------------------|
| Buscar un valor en un catálogo | `BUSCARV` | `BUSCARX`, `INDICE+COINCIDIR` | `=BUSCARV(P0001,Productos!$A:$K,10,FALSO)` → traer `PrecioVenta` |
| Buscar con condiciones múltiples | `CONTAR.SI.CONJUNTO` | `CONTAR.SI` | `=CONTAR.SI.CONJUNTO(Mes,11,Categoria,"Playeras")` |
| Aplicar descuentos por tipo | `SI` | `SI.ERROR` | `=SI(TipoCliente="Mayoreo",10%,0%)` |
| Estandarizar texto (mayús/minús) | `MAYUSC` | `MINUSC`, `NOMPROPIO` | `=MAYUSC(A2)` → "m" → "M" |
| Quitar espacios extra | `ESPACIOS` | `LIMPIAR` | `=ESPACIOS(Celda)` |
| Calcular importe con descuento | `SUMAPRODUCTO` | `*` común | `=SUMAPRODUCTO(Precio,Cantidad,1-Descuento/100)` |
| Extraer día/mes/año de fecha | `DÍA` / `MES` / `AÑO` | | `=MES(FechaVenta)` → 11 (noviembre) |
| Contar ventas por condición | `CONTAR.SI` | `CONTAR.SI.CONJUNTO` | `=CONTAR.SI(TipoCliente,"Frecuente")` |
| Día de la semana (para dashboard) | `DIASEM` | | `=DIASEM(Fecha,2)` → 6 (sábado) |

---

## 1. Funciones de Búsqueda y Referencia (Las más usadas)

### `BUSCARV` (Vertical Lookup)
- **Sintaxis**: `=BUSCARV(valor_buscar,matriz_tabla,índice_coincidencia,[rango_orden])`
- **En el proyecto**: Traer precio, costo o datos del catálogo a la tabla de ventas
- **Ejemplo real**:
  ```excel
  =BUSCARV(IDProducto,Productos!$A:$K,10,FALSO)
  ```
  - Busca `IDProducto` en la columna A de `Productos`
  - Devuelve el valor de la fila coincidente en la columna 10 (`PrecioVenta`); la columna 9 es `PrecioCosto`
  - Para traer el costo: `=BUSCARV(IDProducto,Productos!$A:$K,9,FALSO)`
  - `FALSO` es obligatorio para búsqueda exacta en datos maestros

- **Lección del diagnóstico**: El archivo original usaba `BUSCARV` "vivo", lo que provocaba que **las ventas del ayer cambiaran** si el catálogo de precios se actualizaba. El proyecto enseña a **"congelar el dato"**: al momento de la venta, se hace el `BUSCARV` y ese valor se guarda fijo en la venta.

### `BUSCARX` (Horizontal Lookup - Excel 2021+/365)
- **Ventaja**: Busca tanto a la derecha como a la izquierda, no necesita que el valor esté a la izquierda
- **Ejemplo**: `=BUSCARX(IDVenta,Ventas!$A:$G)`
- **Cuándo usarlo**: Cuando tienes Excel 2021 o Microsoft 365, sustituye a `BUSCARV` en la mayoría de los casos

### `INDICE + COINCIDIR` (La alternativa flexible)
- **Sintaxis**: `=INDICE(rango,COINCIDIR(valor,rango,0))`
- **Cuándo usarlo**:
  - Cuando `BUSCARV` falla (valores a la derecha de la búsqueda)
  - Cuando quieres más control sobre qué columna devolver
  - Cuando la tabla de búsqueda no está ordenada
- **Ejemplo**: `=INDICE(Productos[PrecioVenta],COINCIDIR(IDProducto,Productos[IDProducto],0))`

### `BUSCARH` (Horizontal Lookup)
- **Usa**: Cuando los datos están organizados por filas (meses en columnas, no en filas)
- **Ejemplo**: `=BUSCARH("Enero",Productos$1:$1,3,FALSO)`

---

## 2. Funciones Lógicas (Para toma de decisiones)

### `SI` (Anidado o anidado con Y/O)
- **Sintaxis**: `=SI(condición,valor_si_verdadero,valor_si_falso)`
- **En el proyecto**: Aplicar descuentos según tipo de cliente

**Ejemplo completo (descuento por cliente)**:
```excel
=SI(TipoCliente="",0,
   BUSCARX(TipoCliente,DescuentosTipoCliente[TipoCliente],DescuentosTipoCliente[Descuento],0)
)
```

Frecuente recibe 5 % y Mayoreo 10 %, sin importar la cantidad; la promoción ocasional se aplica aparte.

### `SI.ERROR` (Manejo de errores)
- **Usa**: Cuando `BUSCARV` podría no encontrar el dato
- **Ejemplo**: `=SI.ERROR(BUSCARV(...),0)`
- **En el proyecto**: Evita que el precio aparezca como `#N/A` si un producto nuevo no está en el catálogo aún

### `Y` y `O` (Condiciones múltiples)
- **`Y(cond1,cond2)`**: Devuelve VERDADERO solo si ambas son verdaderas
- **`O(cond1,cond2)`**: Devuelve VERDADERO si al menos una es verdadera

**Ejemplo**: Descuento especial fin de semana + cliente frecuente:
```excel
=SI(Y(DIASEM(Fecha,2)=6, /* Sábado */ TipoCliente="Frecuente"), 
    7%,                              /* 7% extra fin de semana */
    0%)
```

---

## 3. Funciones de Texto (Limpieza de datos críticos)

> **Recuerda**: El diagnóstico encontró 14 problemas, y muchos eran de datos sucios.
> Estas funciones son el primer paso antes que nada.

### `ESPACIOS` / `LIMPIAR`
- **`ESPACIOS`**: Quita espacios al inicio/final y deja un solo espacio entre palabras
- **`LIMPIAR`**: Quita caracteres no imprimibles (saltos de línea, tabulaciones), **no** quita espacios
- **Ejemplo**: `=ESPACIOS(A2)` donde A2 tiene "  maría   pérez " → devuelve "maría pérez"
- **Proyecto**: `=ESPACIOS(LIMPIAR(A2))` → limpieza completa de texto importado

### `MAYUSC` / `MINUSC` / `NOMPROPIO`
- **Estandarizar**: Convertir todo a mayúsculas (`MAYUSC`), minúsculas (`MINUSC`) o solo la primera letra de cada palabra (`NOMPROPIO`)
- **Proyecto (tallas/categorías)**: `=MAYUSC(B2)` donde B2 tiene "chica" → devuelve "CHICA" / "Chica" / "CHICA" → todas "CHICA"
- **Proyecto (nombres)**: `=NOMPROPIO(B2)` donde B2 tiene "juan pérez" → devuelve "Juan Pérez"

### `SUSTITUIR`
- **Reemplaza**: Texto específico por otro
- **Ejemplo**: `=SUSTITUIR(C2," ","-")` → une palabras separadas por guión

### `EXTRAE`
- **Saca**: Cantidad de caracteres desde una posición
- **Ejemplo**: `=EXTRAE(A2,1,3)` → primeros 3 caracteres

### `UNIRCADENAS` (Nueva en Excel 2019+/365)
- **Une**: Varias celdas en una sola cadena
- **Ejemplo**: `=UNIRCADENAS(" ",A2,B2,C2)` → "Juan Pérez García"

---

## 4. Funciones de Fechas y Horas (Análisis temporal)

### `HOY`
- **Devuelve**: La fecha actual del sistema
- **Proyecto**: Al capturar una venta, `=HOY()` registra la fecha exacta
- **Importante**: Cada vez que se abre el archivo se actualiza, para "congelar", usar `CTRL+F9` o valor estático

### `FECHA`
- **Sintaxis**: `=FECHA(año,mes,día)`
- **Usa**: Construir una fecha desde componentes
- **Ejemplo**: `=FECHA(2025,MES(FechaVenta),1)` → primer día del mes de la venta

### `DÍA` / `MES` / `AÑO`
- **Extraen**: El día, mes o año de una fecha completa
- **Proyecto**:
  - `=MES(FechaVenta)` → número de mes (1=Ene, 12=Dic)
  - `=AÑO(FechaVenta)` → 2025
  - `=DÍA(FechaVenta)` → día del mes (1 a 31)

### `DIASEM`
- **Devuelve**: Número de día de la semana
- **Sintaxis**: `=DIASEM(número_serie,[tipo_día])`
- **Tipos**: 
  - `1` = Domingo=1, Lunes=2, ..., Sábado=7
  - `2` = Lunes=1, Martes=2, ..., Domingo=7
  - `3` = Lunes=0, Martes=1, ..., Domingo=6
- **Proyecto**: `=DIASEM(Fecha,2)` → 1=Lunes, 7=Domingo
  - O: `=DIASEM(Fecha,1)` → 7=Sábado

### `NUM.DE.SEMANA`
- **Número de semana del año**: `=NUM.DE.SEMANA(Fecha,1)` = número de semana
- **Proyecto**: Agrupar ventas por semana del año

### `DIAS`
- **Días entre dos fechas**: `=DIAS(FechaFinal,FechaInicial)`
- **Proyecto**: Calcular días desde la primera venta, o tiempo entre transacciones

---

## 5. Funciones de Resumen y Estadística

### `SUMA`
- **Suma**: Un rango de números
- **Proyecto**: `=SUMA(Importe)` → total de una columna de ventas

### `SUMAPRODUCTO`
- **Multiplica y Suma**: `=SUMAPRODUCTO(array1,array2,...)`
- **En el proyecto**: Cálculos de margen y costo

**Ejemplo: Utilidad total**
```excel
=SUMAPRODUCTO(Rango_Importe,1-Rango_Margen%)
```

O precio promedio ponderado:
```excel
=SUMAPRODUCTO(Precios,Cantidades)/SUMA(Cantidades)
```

### `CONTAR` / `CONTARA`
- **Contar**: Celdas con números (`CONTAR`) o cualquier dato (`CONTARA`)
- **Proyecto**: `=CONTARA(Filas_Ventas)` → cuántas filas tiene la tabla

### `CONTAR.SI`
- **Cuenta**: Celdas que cumplen UNA condición
- **Sintaxis**: `=CONTAR.SI(rango,criterio)`
- **Proyecto**:
  - `=CONTAR.SI(TipoCliente,"Mayoreo")` → cuántos mayoreo
  - `=CONTAR.SI(Mes,11)` → ventas de noviembre
  - `=CONTAR.SI(Cantidad,">=3")` → ventas con 3+ unidades

### `CONTAR.SI.CONJUNTO` (CONTAR.SI con MÚLTIPLES condiciones)
- **Sintaxis**: `=CONTAR.SI.CONJUNTO(rango1,criterio1,rango2,criterio2,...)`
- **Proyecto**: Ventas que cumplen dos condiciones

**Ejemplo**: Ventas de noviembre (mes 11) de tipo cliente Frecuente:
```excel
=CONTAR.SI.CONJUNTO(Mes,11,TipoCliente,"Frecuente")
```

### `PROMEDIO`
- **Promedio**: De un rango numérico
- **Proyecto**: `=PROMEDIO(Importe)` → ticket promedio simple

### `MAX` / `MIN`
- **Extremos**: El valor más alto y más bajo
- **Proyecto**:
  - `=MAX(Importe)` → venta más grande
  - `=MIN(Cantidad)` → menor cantidad vendida en una línea

---

## 7. Funciones del diagnóstico (errores comunes)

| Problema detectado | Función involucrada | Lección aprendida |
|--------------------|---------------------|-------------------|
| **Producto/variante mezclados** | `BUSCARV` sin `FALSO` | Siempre usar `FALSO` (coincidencia exacta) en catálogos. Las llaves separadas (P0001, V0001) evitan confusiones. |
| **Categoría usada como género** | `BUSCARV` incorrecto | Separar `Categoria` (Playeras, Pantalones) de `Genero` (Dama, Caballero). No mezclar tipos de atributos. |
| **Precio no es "foto"** | `BUSCARV` viviente | **Concepto clave**: Al momento de la venta, hacer `BUSCARV` y pegar valor estático. No usar fórmula viva en la tabla de ventas. |
| **Llaves inconsistentes** | Tipos de datos mezclados | Estandarizar **todo** a texto con prefijo: `C000`, `P0001`, `V01`, `MP01`. Nunca números sueltos ni texto sin formato. |
| **Total manual fuera de tabla** | `SUMA` simple | Usar fórmulas de tabla estructurada o `SUMAPRODUCTO`. El total del ticket debe ser suma de líneas, no `SUMAR.SI` a nivel de encabezado. |

---

## Flujo de aprendizaje recomendado

### Semana 1: **Limpieza y preparación**
1. `ESPACIOS` / `LIMPIAR` → quitar espacios y caracteres no imprimibles de nombres y textos
2. `MAYUSC` / `MINUSC` / `NOMPROPIO` → unificar tallas, géneros, categorías y nombres
3. `SUSTITUIR` → normalizar separadores (coma/ punto)
4. `BUSCARV` con `FALSO` → traer datos maestros sin errores

### Semana 2: **Cálculos de venta**
1. `SI` → aplicar descuentos (0 % público general, 5 % frecuente, 10 % mayoreo; promoción ocasional hasta 15 %)
2. `SI.ERROR` → manejar BUSCARV que no encuentra
3. `SUMAPRODUCTO` → calcular importes con descuento y margen
4. Operaciones básicas: `+`, `-`, `*` `/`

### Semana 3: **Análisis preliminar**
1. `FECHA` / `MES` / `AÑO` → extraer período de venta
2. `DIASEM` → día de semana (Sábado 19% vs entre semana)
3. `CONTAR.SI` / `CONTAR.SI.CONJUNTO` → frecuencia y filtros
4. `PROMEDIO` / `MAX` / `MIN` → estadísticas descriptivas

### Semana 4: **Transición a Power Pivot**
1. Validar que todas las fórmulas funcionan correctamente
2. Migrar las lógicas a medidas DAX
3. Las mismas operaciones que aprendiste en fórmulas nativas ahora están en Power Pivot:
   - `BUSCARV` → `CALCULATE` + `FILTER`
   - `SI` → `CALCULATE`
   - `SUMAPRODUCTO` → `SUMX`
   - `CONTAR.SI` → `CALCULATE` + `COUNTROWS`

---

## Ejercicio práctico sugerido

**Escenario**: Acabas de importar `ventas.csv` y `productos.csv`. Necesitas crear una columna que calcule el importe final con descuento aplicado.

**Datos de ejemplo en filas**:
| IDProducto | Cantidad | TipoCliente |
|-------------|----------|--------------|
| P0001 | 3 | Frecuente |
| P0006 | 2 | Público general |
| P0015 | 1 | Mayoreo |

**Fórmula en una nueva columna (ImporteFinal)**:

```excel
=BUSCARV(IDProducto,Productos!$A:$K,10,FALSO)
 * Cantidad
  * (1-BUSCARX(TipoCliente,DescuentosTipoCliente[TipoCliente],DescuentosTipoCliente[Descuento],0))
```

**Resultado esperado**:
- Fila 1: 199 × 3 × (1-5%) = 597 × 0.95 = **567.15**
- Fila 2: 249 × 2 × (1-0%) = **498** (público general sin descuento)
- Fila 3: 279 × 1 × (1-10%) = **251.10** (mayoreo 10%)

---

## Consejos finales para el curso

1. **Domina `BUSCARV` con `FALSO`** antes que nada. Es la función más usada y el origen de muchos errores (como en el diagnóstico).
2. **Siempre envolver BUSCARV con `SI.ERROR`** para evitar `#N/A` cuando un producto nuevo no está aún en el catálogo.
3. **Estandarizar todo a `MAYUSC`** (o `MINUSC`) antes de buscar. "playera" ≠ "Playera" ≠ "PLAYERA".
4. **Las llaves con prefijo (C000, P0001) son tu mejor amiga**. Evitan el 80% de los problemas de relación.
5. **No uses `SUMAR.SI` a nivel de fila** para totales de ticket. Hacelo suma de las líneas (más robusto y fácil de auditar).
6. **El concepto de "foto del dato"** es revolucionario: guardar precio/costo al momento de la venta, no fórmula viva que cambia con el catálogo.

---

¿Necesitas que profundice en alguna función específica o creo un ejercicio más guiado con los CSV que generamos?