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
- El entregable es `Tienda de ropa (en desarrollo).xlsx`, generado por `tools\build_tienda.py`. No se entrega `.xlsm` ni VBA; el `.xlsx` conserva los botones legacy, pero no contiene módulos ejecutables.
- Cualquier cifra, fórmula o nombre anterior que aparezca más abajo describe el estado "antes" o el análisis histórico, no el paquete entregable.

---

## 1. Resumen ejecutivo

Se analizó `DIPLOMADI.xlsx` y se concluyó que sirve como ejemplo de "antes", pero no como base del curso: el modelo está incompleto, no está normalizado, mezcla producto con variante, usa la categoría como género y no tiene datos suficientes para un dashboard.

Con ese diagnóstico se rediseñó el proyecto completo para una **tienda de ropa**, con un modelo lógico normalizado, un modelo analítico en estrella, volúmenes realistas, una estructura de libro por capas, un temario por bloques y una caja que funciona con fórmulas y listas dependientes.

El resultado son ocho CSV limpios, un libro `.xlsx` con 16 hojas, 3,000 líneas de venta, tablas y gráficas dinámicas, una hoja `12_Modelo` que documenta relaciones y medidas, un dashboard y una caja legacy en `10_Caja` con productos en `E9:E13`, cantidades en `F9:F13` y líneas calculadas en `A9:P13`.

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

### 3.3 Caja legacy

`10_Caja` usa cinco líneas fijas. El encabezado captura vendedor, cliente y método de pago en `B4:B6` y calcula sus IDs en `C4:C6`. El producto se elige por `IDProducto` en `E9:E13` desde `ListaProductosIDs`; la cantidad se captura en `F9:F13` y las líneas `A9:P13` se calculan con `BUSCARV` sobre `03_Productos!$A$2:$K$81`.

Solo hay cuatro nombres definidos: `ListaClientesNombres`, `ListaMetodosNombres`, `ListaProductosIDs` y `ListaVendedoresNombres`. No se usan `BUSCARX`, `FILTRAR`, `UNICOS`, `OFFSET` ni VBA en el entregable.

### 3.4 Categorías y géneros como texto del catálogo

`categorias.csv` y `generos.csv` siguen existiendo como maestras, pero el libro legacy guarda `Categoria` y `Genero` como texto en `03_Productos!C:D`, sin columnas `IDCategoria`/`IDGenero` ni tablas `Categorias`/`Generos` dentro del libro. `OrdenTalla` es un número de apoyo para ordenar tallas.

---

## 4. Documentos generados

| Archivo | Propósito | Contenido principal |
|---|---|---|
| `proyecto_integrador_excel_punto_de_venta.md` | Índice y decisiones generales | Alcance, flujo de datos, requisitos técnicos, entregables y pendientes |
| `docs/00_diagnostico.md` | Análisis del archivo actual | Qué contiene, qué sirve, problemas, severidad y veredicto |
| `docs/01_modelo_relacional.md` | Diseño del modelo | Modelo lógico 3NF, modelo estrella, diccionario, relaciones, medidas DAX y guion de explicación |
| `docs/02_datos_y_archivos.md` | Datos y organización | Volúmenes, reglas de generación, estructura de libro y hojas, convenciones, QA y problemas frecuentes |
| `docs/03_temario_y_clase.md` | Temario y ejecución | Mapa de herramientas, bloques 0 a 5, caja legacy, plan de sesiones, rúbrica y guion de cierre |
| `docs/08_caja_formulario_productos.md` | Guía de la caja | Caja legacy, prototipo con formulario dinámico, compatibilidad y límites |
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
Categorias + Generos → Productos → 10_Caja (E9:F13)
                                       → A9:P13 (líneas calculadas)
                                       → copiar valores a 08_Ventas
Catálogos → Ventas → 09_Calculos → 11_Analisis / 13_Dashboard
```

---

## 6. Correcciones finales de consistencia

- El libro y el generador se alinearon al diseño legacy: `03_Productos` con columnas `A:K`, cuatro nombres definidos y caja con selección por `IDProducto`.
- Se retiraron los catálogos maestros internos, las llaves `IDCategoria`/`IDGenero`, la columna `Clave` y los nombres `Gen_*`, `Prod_*`, `Talla_*` y `Color_*`.
- El prototipo con formulario dinámico se dejó en `Nueva carpeta\Tienda de ropa (en desarrollo) legacy.xlsm` como revisión pendiente; no se incorporó al entregable.
- Se actualizaron los informes, el temario, las actividades y las guías de datos para que describan el estado legacy y distingan el prototipo.

---

## 7. Estado actual y pendientes

### Hecho

- Diagnóstico del archivo original.
- Modelo lógico 3NF y modelo estrella documentados.
- Ocho CSV limpios y validados.
- Libro `.xlsx` regenerado con 16 hojas.
- Caja legacy con `ListaProductosIDs`, líneas `A9:P13` y totales `I15`, `L15` y `N15` verificadas en el libro.
- Tablas dinámicas, gráficas y dashboard probados con los datos regenerados.
- Documentación actualizada para `.xlsx` con caja legacy; el prototipo se documenta como extensión opcional.

### Validación realizada

- El libro versionado coincide celda por celda con el legacy original: 16 hojas, cuatro nombres definidos, tablas, validaciones y dimensiones.
- En el prototipo se confirmó que `agregarProducto` existe en `Module1` y que el botón **Agregar Producto** apunta a esa macro; los demás macros referenciados por botones aún no están en el `.xlsm`.

### Pendiente

- Probar el archivo en el mismo tipo de equipo del laboratorio.
- Ajustar el dashboard a la resolución real del salón.
- Confirmar la disponibilidad de Power Pivot si se decide enseñar la ruta real de modelo.

### Riesgos

- `12_Modelo` documenta el modelo; no es un modelo de Power Pivot ejecutándose.
- La caja depende de los cuatro nombres definidos y de que `ListaProductosIDs` siga apuntando a `03_Productos!$A$2:$A$81`.
- El prototipo requiere Microsoft 365/Excel 2021 y aún debe alinear tabla, totales y macros antes de considerarse entregable.

---

## 8. Siguiente paso recomendado

Validar el entregable en el equipo del laboratorio:

1. Abrir `Tienda de ropa (en desarrollo).xlsx`.
2. Elegir productos en `E9:E13` y cantidades en `F9:F13`; revisar `A9:P13`.
3. Copiar dos líneas de `A9:P13` como valores en `08_Ventas` y ejecutar Datos → Actualizar todo.
4. Revisar el dashboard y la segmentación.

---

**Leyenda:** Big Pickle
