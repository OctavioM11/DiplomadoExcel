# Informe de estado, brechas y justificación del modelo

> **Generado:** 27 de noviembre de 2026
> **Alcance original:** revisión de solo lectura de los libros y documentos del proyecto. El paquete final sí fue regenerado; consulta "Estado final del paquete" más abajo.

---

## Estado final del paquete

- El contrato canónico está en `docs\01_modelo_relacional.md` y en los propios CSV entregables.
- `tools\build_tienda.py` regenera los ocho CSV y `Tienda de ropa (en desarrollo).xlsx`. `tools\build_caja_xlsm.py` y `Tienda de ropa (con formulario).xlsm` quedaron retirados; no se entregan. El `Tienda_Ropa_Propuesta.xlsm` original ya no está en la carpeta.
- Archivos limpios: `datos\categorias.csv` (6), `datos\generos.csv` (5), `datos\clientes.csv` (61), `datos\vendedores.csv` (6), `datos\metodospago.csv` (3), `datos\calendario.csv` (365), `datos\productos.csv` (80 SKU) y `datos\ventas.csv` (3,000 líneas / 1,200 tickets). UTF-8 con BOM, separador de argumentos coma, funciones en español México.
- No existe `datos\variantes.csv`; Talla y Color viven en `productos.csv` junto con `PrecioCosto` y `PrecioVenta`. Categoría y Género viven en sus propios CSV y se referencian con `IDCategoria` e `IDGenero`.
- `datos_sucios` se deja sucio a propósito como ejercicio de limpieza.
- Cualquier cifra, fórmula o nombre anterior que aparezca más abajo describe el estado "antes" o el análisis histórico, no el paquete entregable.

---

## 1. Para qué es el proyecto

Es un **paquete didáctico para el diplomado de Excel Avanzado**, no un sistema de punto de venta real. Un solo caso —una tienda de ropa— se usa para enseñar, en orden: capturar → calcular → resumir → relacionar → automatizar → presentar. Ver `proyecto_integrador_excel_punto_de_venta.md:16-29`.

Los archivos tienen roles distintos:

| Archivo | Rol |
|---|---|
| `DIPLOMADI.xlsx` | El “antes”: borrador con 3 clientes, 4 productos, 5 líneas y errores. Material didáctico, no base. |
| `Tienda_Ropa_Propuesta.xlsx` / `.xlsm` | El “después”: libro maestro del instructor, ya armado con datos, análisis y tablero. |
| `Tienda de ropa (en desarrollo).xlsx` | Libro regenerado desde los ocho CSV limpios: 16 hojas, tablas maestras `Categorias`/`Generos` en `02_Parametros`, caja sin VBA en `10_Caja`; reemplaza el avance parcial. |
| `Tienda de ropa (con formulario).xlsm` | Retirado: no se genera ni se entrega. Su caja equivalente vive en el `.xlsx` sin macros ni botones. |
| `docs/00` a `docs/09` | Diagnóstico, modelo, datos, temario, limpieza, actividades y guías de caja, reemplazo y consistencia. |

---

## 2. Lo que ya está hecho

**Documentación:** diagnóstico completo (`docs/00_diagnostico.md`), modelo lógico + estrella con diccionario, relaciones y DAX (`docs/01_modelo_relacional.md`), volúmenes y reglas de datos (`docs/02_datos_y_archivos.md`), temario con caja sin macros (`docs/03_temario_y_clase.md`), práctica de limpieza y actividades para alumnos.

**Datos fuente:** `datos\*.csv` (categorias, generos, clientes, productos, vendedores, metodospago, calendario, ventas) y `datos_sucios\*.csv` para la práctica de limpieza. Ya no existe `datos\variantes.csv` en datos limpios; Talla y Color están en `productos.csv`, pero Categoría y Género ya **no** son texto en ese archivo.

**Libro propuesto original (`Tienda_Ropa_Propuesta.xlsm`, ya no presente en la carpeta):** 17 hojas, 19 tablas, 80 SKU, 61 clientes, 365 días de calendario, **3,000 líneas de venta / 1,200 tickets**, ~21,000 fórmulas en `09_Calculos`, 5 resúmenes con gráficas en `11_Analisis`, 4 gráficas en `13_Dashboard`, 4 tablas dinámicas + segmentación en `12_Modelo`, 5 validaciones en caja, `vbaProject.bin` con `NuevoTicket`, `CobrarTicket`, `ActualizarTablero` y `ExportarTablero`, y hoja oculta de datos sucios. Es contexto histórico, no entregable.

**Libro `Tienda de ropa (en desarrollo).xlsx`:** 16 hojas, generado por `tools\build_tienda.py` desde los ocho CSV limpios; tabla `Ventas` con 3,000 líneas / 1,200 tickets, `Calculos`, catálogos canónicos, tablas `Categorias`/`Generos` en `02_Parametros`, `Productos` con `IDCategoria`, `IDGenero`, `Categoria`, `Genero` y `Clave`, y caja en `10_Caja` con captura `R4:W8`, listas dependientes por `INDIRECTO` y nombres definidos, y líneas `A9:P13` calculadas. Sin macros ni botones.

**Libro `Tienda de ropa (con formulario).xlsm`:** retirado. No se genera ni se entrega; el generador `tools\build_caja_xlsm.py` también se eliminó.

---

## 3. Lo que falta

### 3.1 En el libro “en desarrollo” (resuelto)

| Gap anterior | Estado actual |
|---|---|
| Tabla de hechos vacía, catálogos incompletos, encabezado corrido, referencias externas, caja a medias y sin capas de análisis | Ya no aplica: el libro se regenera desde los CSV limpios con 16 hojas, 3,000 líneas en `Ventas`, catálogos canónicos, nombres definidos locales y validaciones en `10_Caja`. |

### 3.2 En el libro propuesto (pendientes reales)

1. **No hay un modelo de Power Pivot real.** El libro entregable es `.xlsx`: `12_Modelo` documenta tablas, relaciones y medidas como texto, y las 4 tablas dinámicas son dinámicas normales; `11_Analisis` usa `SUMIFS` sobre `Calculos`, no DAX. Es una simulación didáctica, no un modelo cargado. El análisis del `.xlsm` retirado queda solo como contexto histórico.
2. **Las columnas `NombreProducto`, `Categoria` y `NombreVendedor` en `08_Ventas` son un workaround** para que `SUMIFS` funcione; en un modelo DAX real vendrían de las dimensiones con `RELATED`.
3. **El dashboard aún debe ajustarse a la pantalla** del laboratorio.
4. **Compatibilidad de la caja:** requiere nombres definidos e `INDIRECTO`; no depende de `FILTRAR`, `UNICOS` ni VBA.
5. **Riesgo de performance:** 21,000 fórmulas en `09_Calculos`.

---

## 4. Justificación del modelo desnormalizado

La incomodidad con el modelo es razonable, pero viene de comparar **dos modelos distintos que conviven a propósito**. Está explicado en `docs/01_modelo_relacional.md:3-8` y `:325-452`.

### 4.1 Modelo lógico (3NF)

Es el modelo “correcto” para operar. `Productos` es el estilo, `VariantesProducto` es el SKU vendible (talla + color + precio + costo), `Ventas` es el encabezado del ticket y `DetalleVentas` son las líneas; categoría, talla, color, marca, tipo de cliente y turno son catálogos separados. Sirve para explicar por qué se separan catálogos de transacciones y para evitar anomalías de actualización, borrado e inserción (`docs/01_modelo_relacional.md:249-277`). **Este modelo NO está implementado en ningún libro; solo está documentado.**

### 4.2 Modelo analítico en estrella

Es el que se ve en `08_Ventas`. Una sola tabla de hechos con grano de línea, y dimensiones planas. La desnormalización es deliberada por cuatro razones técnicas (`docs/01_modelo_relacional.md:445-452`):

1. **Compresión:** Power Pivot guarda columnas por valor; repetir “Playeras” o “Laura Gómez” sale barato.
2. **Simplicidad:** una estrella de 5 dimensiones se entiende mejor que un copo de nieve de 11 tablas y relaciones encadenadas.
3. **Consultas:** arrastrar campos al panel de tablas dinámicas es directo.
4. **Medidas:** `DISTINCTCOUNT(Ventas[IDVenta])` da los tickets sin necesidad de una tabla de encabezado separada.

Además, dos redundancias son **controladas, no errores**: `PrecioUnitario` y `CostoUnitario` se guardan como “foto” en cada línea para que la venta de ayer no cambie si mañana sube el catálogo (`docs/01_modelo_relacional.md:279-285`, `proyecto_integrador_excel_punto_de_venta.md:91-94`).

### 4.3 Conclusión

**Sí tiene fundamento lógico/técnico para el análisis; no lo tiene si se juzga como modelo operativo 3NF.** El libro propuesto eligió la estrella porque el curso es de Excel, no de bases de datos. Lo que sí es criticable es que el libro no construya el modelo de Power Pivot y en su lugar use columnas de apoyo y `SUMIFS`: ahí la justificación se vuelve “simplificación didáctica”, no “diseño óptimo”.

---

## 5. Sugerencias

1. **Define el objetivo antes de seguir:** ¿curso solo con Excel “plano” (estado actual, válido como fallback) o curso con Power Pivot real? Si es lo segundo, hay que convertir `12_Modelo` en un modelo de datos de verdad y quitar las columnas de apoyo.
2. **Usa el libro “en desarrollo” ya regenerado** como copia de trabajo y entregable; el `.xlsm` quedó retirado y no se entrega.
3. **Esas correcciones ya están aplicadas** en el libro regenerado; no hace falta rehacerlas a mano.
4. **Renombra `12_Modelo` a “Modelo (documentado)”** si no se va a construir el modelo real. Evita prometer DAX que no existe en el archivo.
5. **Agrega una tabla de “redundancias permitidas vs. workarounds”** al material del instructor: foto de precio/costo = permitida; `NombreProducto`/`Categoria`/`NombreVendedor` en hechos = workaround del `SUMIFS`.
6. **Limpieza menor:** ya no aplica al libro regenerado; `FechaIngreso` y `Activo` salen canónicos desde los CSV.
7. **Validación final en laboratorio:** listas dependientes por `INDIRECTO`, nombres definidos, resolución, separador de funciones y presencia de Power Pivot, tal como ya está en el índice (`proyecto_integrador_excel_punto_de_venta.md:145-157`).

---

## 6. Alcance y riesgo de este informe

El paquete entregable sí se abrió en Excel para probar la caja: al elegir `Vestidos / Niña / Vestido infantil / 4 / Rosa / 2`, `X4` devolvió `P0077`, `E9` devolvió `P0077` y `I9` devolvió `698`. El análisis sobre el libro propuesto original se infirió del XML interno y de openpyxl. Riesgo: si el `.xlsm` histórico se generó con Power Pivot en otro equipo, confirma en la cinta si aparece **Modelo** antes de dar por cierta la ausencia; no se encontró `xl/model/` dentro del archivo.
