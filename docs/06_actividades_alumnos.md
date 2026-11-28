# Actividades del diplomado: "Mi Tienda de Ropa"

## Guía del alumno

> Todas las prácticas se resuelven dentro del mismo libro que va creciendo.
> No abras un libro nuevo para cada tema: agrega una hoja o una versión.
> El hilo del curso es: **capturar → calcular → resumir → relacionar → automatizar → presentar**.

---

## Cómo se trabaja

- **Un solo libro.** Cada bloque agrega hojas al mismo archivo.
- **Guarda al terminar cada bloque** con el nombre `Apellido_Nombre_BloqueXX.xlsx`.
- **Separa argumentos con coma** en las fórmulas (Excel en español de México). Ejemplo: `=SI(A2>10,1,0)`.
- **Los nombres de función van sin traducir.** En este curso se usan: `ESPACIOS`, `MAYUSC`, `MINUSC`, `NOMPROPIO`, `SUSTITUIR`, `BUSCARV`/`BUSCARX`, `SI`, `SI.ERROR`, `CONTAR.SI`, `SUMAR.SI.CONJUNTO`, `DIASEM`, `TEXTO`, `UNIRCADENAS`.
- **Antes de avanzar**, revisa el criterio "Listo cuando...". Si no se cumple, no pases al siguiente bloque.
- **La caja usa `INDIRECTO` y nombres definidos**, sin `FILTRAR` ni `UNICOS`. Si tu Excel no tiene `BUSCARX`, usa `BUSCARV` o `INDICE` + `COINCIDIR`. La lógica es la misma.

---

## Mapa de actividades

| # | Actividad | Bloque | Sesión | Tiempo | Entregable |
|---|---|---|---:|---:|---|
| 0.1 | La tabla que crece | 0 | 1 | 20 min | Tabla nombrada y validada |
| 0.2 | Catálogo relámpago | 0 | 1 | 20 min | Listas desplegables |
| 1.1 | Punto de venta en papel | 1 | 2 | 30 min | 6 tickets resueltos |
| 1.2 | El precio que cambió | 1 | 2 | 25 min | Comparación vivo vs foto |
| 1.3 | Cazadores de #N/A | 1 | 2 | 25 min | Libro reparado |
| 1.4 | Fábrica de fichas | 1 | 3 | 30 min | 10 etiquetas |
| 1.5 | Aduana de datos | 1 | 3 | 60 min | CSV limpio + bitácora |
| 2.1 | Cuatro preguntas, cuatro tablas | 2 | 4 | 45 min | 4 tablas dinámicas |
| 2.2 | Escena del crimen | 2 | 4 | 20 min | Diagnóstico escrito |
| 2.3 | Un gráfico, un mensaje | 2 | 5 | 30 min | 3 gráficas justificadas |
| 3.1 | Rompe el BUSCARV | 3 | 6 | 20 min | Reporte con relaciones |
| 3.2 | LEGO dimensional | 3 | 6 | 25 min | Diagrama hecho/dimensiones |
| 3.3 | Detective de relaciones | 3 | 6 | 20 min | Ficha de 3 errores |
| 3.4 | Las siete medidas | 3 | 7 | 40 min | Modelo con medidas |
| 4.1 | Una pantalla, un mensaje | 4 | 8 | 50 min | Wireframe + dashboard |
| 4.2 | Cliente misterioso | 4 | 8 | 20 min | Tablero que responde en vivo |
| 4.3 | Semáforo de negocio | 4 | 8 | 15 min | Tarjeta con alertas |
| 5.1 | Cobra en 30 segundos | 5 | 8 | 30 min | Caja con listas dependientes y líneas calculadas |
| 5.2 | Lista-proof | 5 | 8 | 20 min | Ficha de límites de las listas |
| 5.3 | Un día en la caja | 5 | 8 | 30 min | Corte de caja cuadrado |
| T.1 | Auditoría cruzada | Cierre | 8 | 20 min | Rúbrica aplicada |
| T.2 | Informe ejecutivo de 1 página | Cierre | 8 | 20 min | Memo con hallazgos |

---

## Bloque 0. Nivelación

### Actividad 0.1 — La tabla que crece
**Objetivo:** convertir datos sueltos en una tabla de Excel y comprobar que las fórmulas la siguen.

**Material:** libro base con una hoja de ventas en formato de rango.

**Manos a la obra:**
1. Selecciona los datos y presiona `Ctrl + T`. Marca "La tabla tiene encabezados".
2. En la pestaña Diseño de tabla, cámbiale el nombre a `VentasBase`.
3. Escribe una fórmula que use el nombre de la tabla, por ejemplo `=SUMA(VentasBase[Importe])`.
4. Agrega cinco filas nuevas al final.
5. Observa si la fórmula, el formato y la validación se copiaron solos.

**Entregable:** captura o archivo con la tabla nombrada y la fórmula funcionando.

**Listo cuando:** la tabla crece al escribir debajo y la fórmula lee el rango por nombre, sin ajustar celdas a mano.

**Reto extra:** aplica formato condicional para resaltar los importes mayores a $1,000.

---

### Actividad 0.2 — Catálogo relámpago
**Objetivo:** evitar capturas libres con listas desplegables.

**Manos a la obra:**
1. En `10_Caja`, confirma que `B4`, `B5` y `B6` usan las listas de Vendedor, Cliente y Método de pago.
2. En `R4:R8`, elige una categoría de `ListaCategorias`.
3. En `S4:S8`, `T4:T8`, `U4:U8` y `V4:V8`, comprueba que género, producto, talla y color dependen de la selección anterior mediante `INDIRECTO`.
4. Escribe una categoría inventada en una celda libre y verifica que la lista no ofrece géneros; después restaura el valor.

**Entregable:** caja con las tres listas del encabezado y la cascada de cinco pasos en `R4:W8`.

**Listo cuando:** no se puede capturar un vendedor que no esté en el catálogo y la cascada ofrece solo productos válidos.

---

## Bloque 1. Funciones

### Actividad 1.1 — Punto de venta en papel
**Objetivo:** entender el cálculo del descuento antes de programarlo.

**Manos a la obra:**
1. Resuelve a mano seis tickets con estos casos:
   - Público general, 1 pieza.
   - Público general, 5 piezas.
   - Frecuente, 2 piezas.
   - Frecuente, 3 piezas.
   - Mayoreo, 1 pieza.
   - Frecuente, 3 piezas, sábado.
2. Calcula precio unitario, importe, descuento y total.
3. Repite el cálculo en Excel con una fórmula:
   ```excel
   =BUSCARX(D5,DescuentosTipoCliente[TipoCliente],DescuentosTipoCliente[Descuento],0)
   ```
4. Compara mano y Excel. Anota las diferencias.

**Entregable:** tabla con los seis tickets resueltos en papel y en Excel.

**Listo cuando:** los seis resultados coinciden y puedes explicar que el descuento cambia por tipo de cliente, no por cantidad.

**Pista:** el descuento depende del tipo de cliente y, para Frecuente, de la cantidad.

---

### Actividad 1.2 — El precio que cambió
**Objetivo:** entender el concepto de "foto del dato".

**Manos a la obra:**
1. En una hoja, captura una venta con una fórmula viva:
   ```excel
   =BUSCARV(E9,Productos!$A:$K,10,FALSO)
   ```
2. Cambia el precio del producto en el catálogo.
3. Observa que la venta de ayer cambió de precio.
4. Corrige: copia el precio y pégalo como **valores** en la columna de la venta.
5. Vuelve a cambiar el catálogo y comprueba que la venta ya no se mueve.

**Entregable:** dos capturas: antes (precio vivo) y después (precio congelado).

**Listo cuando:** puedes explicar por qué la venta histórica no debe depender del catálogo actual.

---

### Actividad 1.3 — Cazadores de #N/A
**Objetivo:** reparar datos sucios antes de buscar.

**Material:** libro con errores deliberados: espacios, mayúsculas mezcladas, tildes y un código inexistente.

**Manos a la obra:**
1. Localiza todos los `#N/A`.
2. Clasifica la causa de cada uno: espacio, mayúscula, tilde o código faltante.
3. Corrige la búsqueda:
   ```excel
   =SI.ERROR(BUSCARV(MAYUSC(ESPACIOS(E9)),Productos!$A:$K,10,FALSO),"No existe")
   ```
4. Documenta la causa y la solución de cada error en una tabla.

**Entregable:** libro corregido y tabla de diagnóstico.

**Listo cuando:** ya no aparecen `#N/A` y cada error tiene una causa escrita.

---

### Actividad 1.4 — Fábrica de fichas
**Objetivo:** construir textos legibles con funciones de texto.

**Manos a la obra:**
1. Une nombre, talla y color con `UNIRCADENAS`:
   ```excel
   =UNIRCADENAS(" / ",C2,D2,E2)
   ```
2. Genera una ficha con formato de nombre propio:
   ```excel
   =NOMPROPIO(ESPACIOS(B2))
   ```
3. Crea una frase de informe con `TEXTO`:
   ```excel
   ="La categoría "&C2&" vendió $"&TEXTO(F2,"#,##0.00")
   ```
4. Prepara 10 etiquetas listas para imprimir.

**Entregable:** columna con 10 fichas o etiquetas.

**Listo cuando:** las etiquetas no tienen espacios dobles ni mayúsculas inconsistentes.

---

### Actividad 1.5 — Aduana de datos
**Objetivo:** limpiar un CSV sucio, documentar las reglas y demostrar que sirve para importar.

**Material:** `datos_sucios/clientes_sucios.csv`, `productos_sucios.csv`, `variantes_sucios.csv`.

**Manos a la obra:**
1. Abre el CSV y cuenta los problemas: espacios, mayúsculas, tildes, valores repetidos con distinto formato.
2. Aplica limpieza por capas:
   ```excel
   =ESPACIOS(LIMPIAR(B2))
   =MAYUSC(ESPACIOS(LIMPIAR(B2)))
   =NOMPROPIO(ESPACIOS(LIMPIAR(B2)))
   =SUSTITUIR(MAYUSC(ESPACIOS(A2)),"NIÑA","")
   ```
3. Escribe una bitácora con cada regla: qué problema había, qué función usaste y por qué.
4. Exporta el resultado como CSV limpio e impórtalo como tabla.
5. Valida: mismo número de filas, sin duplicados y sin valores vacíos.

**Entregable:** CSV limpio + bitácora de reglas + captura de la importación.

**Listo cuando:** otro compañero puede repetir tu limpieza usando solo tu bitácora.

**Reto extra:** entrega un "certificado de calidad" con tres verificaciones que hiciste.

---

## Bloque 2. Tablas y gráficas dinámicas

### Actividad 2.1 — Cuatro preguntas, cuatro tablas
**Objetivo:** responder preguntas del negocio sin escribir fórmulas.

**Manos a la obra:**
1. Crea en `11_Analisis` cuatro tablas dinámicas:
   - Ventas por categoría (barras).
   - Ventas por mes (línea o columnas).
   - Top 10 productos por cantidad (barras horizontales).
   - Ventas por vendedor y método de pago (columnas apiladas).
2. Agrega segmentaciones de categoría, vendedor y método de pago.
3. Agrega una escala de tiempo sobre la fecha.
4. Responde por escrito: ¿qué categoría ingresa más?, ¿cuál vende más piezas?, ¿qué vendedor tiene el ticket promedio más alto?

**Entregable:** cuatro tablas con gráficas, segmentaciones y respuestas.

**Listo cuando:** al filtrar por mes, todas las gráficas cambian.

---

### Actividad 2.2 — Escena del crimen
**Objetivo:** diagnosticar una tabla dinámica que "no cuadra".

**Material:** una tabla dinámica con resultados incorrectos.

**Manos a la obra:**
1. Revisa el origen de datos: ¿incluye todas las filas?
2. Revisa si hay que actualizar después de agregar ventas.
3. Revisa agrupación de fechas, valores en blanco y campos repetidos.
4. Escribe el diagnóstico: qué estaba mal y cómo lo corregiste.

**Entregable:** ficha de diagnóstico con la corrección aplicada.

**Listo cuando:** la tabla coincide con el total calculado por fórmula.

---

### Actividad 2.3 — Un gráfico, un mensaje
**Objetivo:** elegir la gráfica correcta y justificarla.

**Manos a la obra:**
1. Elige tres preguntas del negocio.
2. Crea una gráfica distinta para cada una.
3. Escribe en una línea qué mensaje transmite cada gráfica.
4. Intercambia con otro equipo: ¿se entiende el mensaje sin explicación?

**Entregable:** tres gráficas con su mensaje en una línea.

**Listo cuando:** cada gráfica responde una pregunta y no necesita párrafo de explicación.

---

## Bloque 3. Power Pivot

### Actividad 3.1 — Rompe el BUSCARV
**Objetivo:** entender por qué las relaciones reemplazan a las búsquedas.

**Manos a la obra:**
1. Intenta armar un reporte que cruce Ventas, Productos, Clientes y Vendedores con `BUSCARV`.
2. Anota dónde se complica: columnas repetidas, fórmulas largas, errores.
3. Carga las tablas al modelo de datos.
4. Crea las relaciones y arma la misma tabla dinámica.
5. Compara ambos caminos.

**Entregable:** reporte con el modelo relacionado y una lista de ventajas frente a `BUSCARV`.

**Listo cuando:** el reporte se actualiza sin fórmulas de búsqueda en la tabla de hechos.

---

### Actividad 3.2 — LEGO dimensional
**Objetivo:** separar hechos de dimensiones.

**Manos a la obra:**
1. Toma un archivo plano con ventas.
2. Clasifica cada tabla como hecho o dimensión.
3. Identifica la llave primaria y las llaves foráneas.
4. Dibuja el modelo en estrella (puede ser en papel o en la vista de diagrama).
5. Verifica que cada relación sea uno a muchos.

**Entregable:** diagrama del modelo con hechos, dimensiones y llaves marcadas.

**Listo cuando:** puedes señalar qué tabla crece con cada venta y cuáles son catálogos.

---

### Actividad 3.3 — Detective de relaciones
**Objetivo:** reconocer los errores más comunes al relacionar tablas.

**Manos a la obra:**
1. Provoca a propósito tres errores: llave duplicada, tipo de dato distinto y relación muchos a muchos.
2. Observa el mensaje o el resultado incorrecto de cada uno.
3. Corrige cada caso.
4. Escribe una ficha con: síntoma, causa y solución.

**Entregable:** ficha de tres errores con su corrección.

**Listo cuando:** puedes explicar cada error sin mirar la ficha.

---

### Actividad 3.4 — Las siete medidas
**Objetivo:** crear las medidas que una tabla dinámica normal no puede calcular.

**Manos a la obra:**
1. Crea la tabla de calendario y márcala como tabla de fechas.
2. Crea estas medidas:
   ```dax
   Total Ventas   = SUM(Ventas[Importe])
   Unidades       = SUM(Ventas[Cantidad])
   Tickets        = DISTINCTCOUNT(Ventas[IDVenta])
   Ticket Prom.   = DIVIDE([Total Ventas],[Tickets])
   Costo Total    = SUMX(Ventas,Ventas[Cantidad]*Ventas[CostoUnitario])
   Utilidad       = [Total Ventas]-[Costo Total]
   Margen %       = DIVIDE([Utilidad],[Total Ventas])
   ```
3. Arma una tabla dinámica desde el modelo y compárala con la tabla dinámica normal.
4. Verifica que `Tickets` sea menor que el número de líneas.

**Entregable:** modelo con calendario, relaciones y siete medidas.

**Listo cuando:** `Ticket Prom.` cambia al filtrar por vendedor y `Utilidad` usa el costo del momento de la venta.

---

## Bloque 4. Dashboard

### Actividad 4.1 — Una pantalla, un mensaje
**Objetivo:** diseñar un tablero que se lea en cinco segundos.

**Manos a la obra:**
1. En papel, dibuja el tablero: cinco indicadores arriba, filtros a la izquierda, cuatro visuales en el resto.
2. Define el título, el periodo y la fuente de datos.
3. Construye el tablero en `13_Dashboard` con `IMPORTARDATOSDINAMICOS`.
4. Aplica las reglas: una sola pantalla, máximo seis visuales, un solo tipo de letra y tres colores.
5. Conecta una segmentación a todas las tablas dinámicas.

**Entregable:** wireframe en papel + dashboard funcionando.

**Listo cuando:** al cambiar una segmentación cambian todos los visuales y no hay scroll.

---

### Actividad 4.2 — Cliente misterioso
**Objetivo:** probar el tablero con preguntas reales.

**Manos a la obra:**
1. Otro equipo hace el papel de dueño de la tienda.
2. Te hará diez preguntas: "¿cuánto vendimos en mayo?", "¿qué categoría baja?", "¿quién vende más?".
3. Responde solo usando el tablero, sin escribir fórmulas.
4. Anota las preguntas que no pudiste responder y qué visual falta.

**Entregable:** lista de diez respuestas y dos mejoras al tablero.

**Listo cuando:** respondes en menos de diez segundos cada pregunta.

---

### Actividad 4.3 — Semáforo de negocio
**Objetivo:** usar formato condicional para alertar, no para decorar.

**Manos a la obra:**
1. Define un umbral para el margen (por ejemplo, 25 %).
2. Aplica formato condicional para mostrar verde, ámbar y rojo.
3. Añade una nota que explique qué significa cada color.
4. Verifica que el color siga teniendo sentido para una persona con daltonismo (usa también texto o icono).

**Entregable:** tarjeta de margen con semáforo y leyenda.

**Listo cuando:** la alerta explica el problema sin depender solo del color.

---

## Bloque 5. Caja sin macros

### Actividad 5.1 — Cobra en 30 segundos
**Objetivo:** capturar un ticket con listas dependientes y líneas calculadas.

**Manos a la obra:**
1. Abre `Tienda de ropa (en desarrollo).xlsx`; no hay que habilitar macros.
2. Captura un ticket de dos líneas en `R4:W8`: categoría → género → producto → talla → color → cantidad.
3. Confirma que `X4:X5` muestran los ID y que `A9:P13` se llenan solos.
4. Copia las dos líneas calculadas y pégalas como valores en `08_Ventas`; ejecuta Datos → Actualizar todo.

**Entregable:** libro `.xlsx` con la caja funcionando y el tablero actualizado.

**Listo cuando:** el flujo completo tarda menos de 30 segundos y el tablero cambia.

---

### Actividad 5.2 — Lista-proof
**Objetivo:** conocer los límites de las listas sin VBA.

**Manos a la obra:**
1. Cambia la categoría en `R4` dejando producto, talla y color anteriores; observa que no se limpian solos.
2. Renombra un nombre definido `Gen_Playeras` en el Administrador de nombres y prueba la lista; restaura el nombre.
3. Anota qué falló y por qué.
4. Escribe tres límites de una caja sin macros y cómo se compensan en este proyecto.

**Entregable:** ficha de límites y propuestas.

**Listo cuando:** puedes explicar por qué la caja usa cinco líneas fijas y por qué necesita nombres definidos estables.

---

### Actividad 5.3 — Un día en la caja
**Objetivo:** simular una jornada y cuadrar el corte.

**Manos a la obra:**
1. Captura cinco tickets con clientes y métodos de pago distintos.
2. Cobra cada ticket y actualiza el tablero.
3. Suma los importes a mano y compáralos con el total del sistema.
4. Reporta cualquier diferencia y explica su causa.

**Entregable:** corte de caja cuadrado contra ventas.

**Listo cuando:** el total manual y el total del sistema coinciden al centavo.

---

## Cierre

### Actividad T.1 — Auditoría cruzada
**Objetivo:** evaluar el trabajo de otro equipo con criterios claros.

**Manos a la obra:**
1. Intercambia tu libro con otro equipo.
2. Aplica esta lista: datos limpios, fórmulas funcionando, cuatro tablas dinámicas, modelo con relaciones y medidas, dashboard de una pantalla, caja con listas dependientes y líneas calculadas.
3. Escribe dos fortalezas y dos mejoras concretas.
4. Devuelve la retroalimentación por escrito.

**Entregable:** rúbrica llenada + dos fortalezas y dos mejoras.

**Listo cuando:** cada observación tiene un ejemplo concreto del libro revisado.

---

### Actividad T.2 — Informe ejecutivo de 1 página
**Objetivo:** traducir el tablero a un mensaje para el dueño de la tienda.

**Manos a la obra:**
1. Elige los tres hallazgos más importantes del tablero.
2. Redacta un informe de una página: qué pasó, por qué importa y qué se recomienda.
3. Usa `TEXTO` y `UNIRCADENAS` para armar al menos una frase con datos.
4. Incluye una gráfica y una tabla pequeña.

**Entregable:** informe de una página en PDF.

**Listo cuando:** una persona que no vio el Excel entiende el mensaje y la recomendación.

---

## Evaluación

La evaluación sigue la rúbrica del curso:

| Criterio | Peso |
|---|---:|
| Calidad de datos | 15 % |
| Funciones | 20 % |
| Tablas dinámicas | 15 % |
| Power Pivot | 20 % |
| Dashboard | 15 % |
| Caja sin macros | 10 % |
| Presentación | 5 % |

**Entrega final:** libro `Apellido_Nombre_Final.xlsx` con todas las hojas, más el informe ejecutivo en PDF.

**Antes de entregar, verifica:**
- El libro no tiene `#N/A` ni celdas vacías en las llaves.
- Las tablas dinámicas se actualizan sin errores.
- El dashboard cabe en una pantalla.
- Las listas de `10_Caja` funcionan sin macros y `X4:X8` devuelve IDs válidos.
- El informe explica los resultados con tus propias palabras.
