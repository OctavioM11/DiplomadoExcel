# Informe de trabajo — Proyecto "Mi Tienda de Ropa"

> **Elaborado por:** Big Pickle  
> **Fecha:** 27 de noviembre de 2026  
> **Proyecto:** Rediseño del proyecto integrador de Excel Avanzado

---

## Estado final del paquete

- El contrato canónico está en `docs\01_modelo_relacional.md:10` y en los propios CSV entregables.
- Archivos limpios: `datos\categorias.csv` (6), `datos\generos.csv` (5), `datos\clientes.csv` (61), `datos\vendedores.csv` (6), `datos\metodospago.csv` (3), `datos\calendario.csv` (365), `datos\productos.csv` (80 SKU), `datos\ventas.csv` (3,000 líneas / 1,200 tickets). UTF-8 con BOM, argumentos separados con coma y funciones en español México.
- `datos\productos.csv` usa `IDCategoria` e `IDGenero` como llaves foráneas hacia las tablas maestras.
- No existe `datos\variantes.csv`; Talla y Color viven en `productos.csv` junto con `PrecioCosto` y `PrecioVenta`.
- `datos_sucios` se deja sucio a propósito como ejercicio de limpieza.
- El entregable es `Tienda de ropa (en desarrollo).xlsx`, generado por `tools\build_tienda.py`. No se entrega `.xlsm`, VBA ni botones.
- Cualquier cifra, fórmula o nombre anterior que aparezca más abajo describe el estado "antes" o el análisis histórico, no el paquete entregable.

---

## 1. Resumen ejecutivo

Se analizó `DIPLOMADI.xlsx` y se concluyó que sirve como ejemplo de "antes", pero no como base del curso: el modelo está incompleto, no está normalizado, mezcla producto con variante, usa la categoría como género y no tiene datos suficientes para un dashboard.

Con ese diagnóstico se rediseñó el proyecto completo para una **tienda de ropa**, con un modelo lógico normalizado, un modelo analítico en estrella, volúmenes realistas, una estructura de libro por capas, un temario por bloques y una caja que funciona con fórmulas y listas dependientes.

El resultado son ocho CSV limpios, un libro `.xlsx` con 16 hojas, 3,000 líneas de venta, tablas y gráficas dinámicas, una hoja `12_Modelo` que documenta relaciones y medidas, un dashboard y una caja en `10_Caja` con captura `R4:W8` y líneas calculadas en `A9:P13`.

---

## 2. Punto de partida: qué se encontró en `DIPLOMADI.xlsx`

| Hallazgo | Detalle |
|---|---|
| Modelo incompleto | Faltan calendario, métodos de pago, tipo de cliente, descuentos, estado de venta, caja y análisis |
| Producto y variante mezclados | Cada fila de `Productos` incluye talla y color; en realidad es un SKU vendible |
| Categoría mal usada | `Categoria` contiene "Dama" y "niño", que son género o segmento, no tipo de producto |
| Catálogos como texto libre | `Categoria`, `Talla`, `Color`, `Turno` y `TipoCliente` se repiten sin validación |
| Precio y costo no son foto | El precio del detalle se obtiene con `BUSCARV`; si cambia el catálogo, cambia el histórico |
| Total manual incorrecto | La celda `F8` suma `750 + 700 + 560 = 2010`, pero el detalle completo suma `2810` |
| Llaves y nombres inconsistentes | `ID_Cliente` numérico contra `ID_Vendedor` texto; `ID_Ventas` contra `ID_Venta`; typo `Fechalngreso` |
| Datos sucios e insuficientes | 3 clientes, 4 productos, 3 vendedores, 5 líneas; ventas 4 a 6 sin detalle; todo en una sola fecha |
| Sin análisis ni automatización | No hay tablas dinámicas, gráficas, modelo, medidas ni dashboard |

El detalle completo está en `docs/00_diagnostico.md`.

---

## 3. Decisiones de diseño

### 3.1 Modelo lógico 3NF y modelo analítico en estrella

- **Modelo lógico normalizado (3NF):** explica cómo debería operar el punto de venta. Separa `Productos` de `VariantesProducto`, `Categoria` de `Genero`, guarda precio y costo como foto en la venta y usa llaves de texto con prefijo.
- **Modelo analítico en estrella:** es el que se aplica en la forma de los datos del libro. Una tabla de hechos (`Ventas`) y dimensiones (`Productos`, `Clientes`, `Vendedores`, `MetodosPago`, `Calendario`). La dimensión `Productos` queda a nivel SKU.

La regla para la clase es: **primero se explica el modelo normalizado, después se implementa el estrella**. No se mezclan en la misma explicación.

### 3.2 Un solo libro `.xlsx` por capas

El curso trabaja con un solo libro que va creciendo: datos, cálculos, operación, análisis, presentación y apoyo. El libro entregable es `.xlsx`; `12_Modelo` documenta relaciones y medidas como texto y las tablas dinámicas son tablas dinámicas normales, no un modelo de Power Pivot cargado.

### 3.3 Caja sin macros

`10_Caja` usa cinco líneas fijas. La captura ocurre en `R4:W8` en cascada: categoría → género → producto → talla → color → cantidad. `X4:X8` devuelve el `IDProducto` con `INDICE` + `COINCIDIR` sobre `03_Productos!$N$2:$N$81`; las líneas `A9:P13` se calculan solas con `BUSCARV`.

Las listas dependientes usan `INDIRECTO` y nombres definidos de `02_Parametros`. No se usan `BUSCARX`, `FILTRAR`, `UNICOS`, `OFFSET`, VBA ni botones.

### 3.4 Categorías y géneros como maestras

`Categorias` y `Generos` tienen sus propios CSV y tablas en `02_Parametros`. `Productos` guarda solo `IDCategoria` e `IDGenero`; `Categoria` y `Genero` se calculan con `BUSCARV` dentro del libro. Así se evita derivar catálogos maestros desde el propio catálogo de productos con `UNICOS`.

---

## 4. Documentos generados

| Archivo | Propósito | Contenido principal |
|---|---|---|
| `proyecto_integrador_excel_punto_de_venta.md` | Índice y decisiones generales | Alcance, flujo de datos, requisitos técnicos, entregables y pendientes |
| `docs/00_diagnostico.md` | Análisis del archivo actual | Qué contiene, qué sirve, problemas, severidad y veredicto |
| `docs/01_modelo_relacional.md` | Diseño del modelo | Modelo lógico 3NF, modelo estrella, diccionario, relaciones, medidas DAX y guion de explicación |
| `docs/02_datos_y_archivos.md` | Datos y organización | Volúmenes, reglas de generación, estructura de libro y hojas, convenciones, QA y problemas frecuentes |
| `docs/03_temario_y_clase.md` | Temario y ejecución | Mapa de herramientas, bloques 0 a 5, caja sin macros, plan de sesiones, rúbrica y guion de cierre |
| `docs/08_caja_formulario_productos.md` | Guía de la caja | Catálogos maestros, captura `R4:W8`, `A9:P13`, compatibilidad y límites |
| `INFORME_ESTADO_Y_MODELO.md` | Estado final del paquete | Inventario, validaciones, decisiones y riesgos del entregable |

---

## 5. Modelo y datos resultantes

### 5.1 Archivos limpios

| CSV | Filas | Papel |
|---|---:|---|
| `categorias.csv` | 6 | Maestra `IDCategoria,Categoria` |
| `generos.csv` | 5 | Maestra `IDGenero,Genero` |
| `clientes.csv` | 61 | Dimensión `Clientes`, incluye `C000` |
| `vendedores.csv` | 6 | Dimensión `Vendedores` |
| `metodospago.csv` | 3 | Dimensión `MetodosPago` |
| `calendario.csv` | 365 | Dimensión `Calendario`, `2025-01-01` a `2025-12-31` |
| `productos.csv` | 80 SKU | Dimensión `Productos` con FKs a categoría y género |
| `ventas.csv` | 3,000 líneas / 1,200 tickets | Hecho a nivel línea |

Totales canónicos: `Importe` `1,787,099.15`; utilidad `987,084.15`; margen `55.23 %`.

### 5.2 Flujo de datos

```text
Categorias + Generos → Productos → 10_Caja (R4:W8)
                                      → X4:X8 (IDProducto)
                                      → A9:P13 (líneas calculadas)
                                      → copiar valores a 08_Ventas
Catálogos → Ventas → 09_Calculos → 11_Analisis / 13_Dashboard
```

---

## 6. Correcciones finales de consistencia

- Se separaron `Categorias` y `Generos` en CSV propios y se eliminó la dependencia de `UNICOS` desde `Productos`.
- `productos.csv` pasó a usar `IDCategoria` e `IDGenero`; el libro calcula `Categoria`, `Genero` y `Clave`.
- Se retiraron `tools\build_caja_xlsm.py` y `Tienda de ropa (con formulario).xlsm`; la caja equivalente vive en `Tienda de ropa (en desarrollo).xlsx`.
- Se movió `ListaNombresProductos` a la columna `F` de `02_Parametros` y se crearon nombres `Gen_*`, `Prod_*`, `Talla_*` y `Color_*` en columnas posteriores.
- `10_Caja` dejó de depender de `N9:N13` como lista de nombres: ahora la selección ocurre en `R4:W8`.
- Se eliminaron `FILTRAR` y `UNICOS` de la lógica de la caja y de los documentos de clase; quedan solo como tema opcional de Microsoft 365.
- Se validó `ñ` en `ListaCategorias` y en los nombres `Gen_*` mediante sustitución a `n`.
- Se actualizaron los informes, el temario, las actividades y las guías de datos para que describan el mismo estado final.

---

## 7. Estado actual y pendientes

### Hecho

- Diagnóstico del archivo original.
- Modelo lógico 3NF y modelo estrella documentados.
- Ocho CSV limpios y validados.
- Libro `.xlsx` regenerado con 16 hojas.
- Caja con listas dependientes, `X4:X8` y `A9:P13` probadas en Excel.
- Tablas dinámicas, gráficas y dashboard probados con los datos regenerados.
- Documentación actualizada para `.xlsx`, sin macros y sin botones.

### Validación realizada

Al elegir `Vestidos / Niña / Vestido infantil / 4 / Rosa / 2` en la caja:

- `X4` devuelve `P0077`.
- `Y4` devuelve `698`.
- `E9` devuelve `P0077`.
- `I9` devuelve `698`.
- `N9` devuelve `Vestido infantil`.

### Pendiente

- Probar el archivo en el mismo tipo de equipo del laboratorio.
- Ajustar el dashboard a la resolución real del salón.
- Confirmar la disponibilidad de Power Pivot si se decide enseñar la ruta real de modelo.

### Riesgos

- `12_Modelo` documenta el modelo; no es un modelo de Power Pivot ejecutándose.
- Las listas dependientes requieren nombres definidos estables en `02_Parametros`.
- La caja no limpia sola las celdas dependientes cuando cambia una selección anterior; es una limitación deliberada sin VBA.

---

## 8. Siguiente paso recomendado

Validar el entregable en el equipo del laboratorio:

1. Abrir `Tienda de ropa (en desarrollo).xlsx`.
2. Probar las cinco listas dependientes de `R4:W8` y revisar `X4:X8`.
3. Copiar dos líneas de `A9:P13` como valores en `08_Ventas` y ejecutar Datos → Actualizar todo.
4. Revisar el dashboard y la segmentación.

---

**Leyenda:** Big Pickle
