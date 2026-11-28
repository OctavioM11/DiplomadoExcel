# Documento 05: Limpieza de Datos "Sucios" - Ejercicio Práctico para Alumnos

> **Objetivo**: Demostrar cómo usar funciones de texto de Excel para unificar datos
> inconsistentes como "niña", "Niña", "NIÑA" en un solo formato estándar.
> Este ejercicio usa archivos de datos "sucios" en la carpeta `datos_sucios/`.
> Esos archivos se dejan sucios a propósito: son el material del ejercicio de limpieza, no un error en el paquete entregable.

---

## Estructura del ejercicio

```
datos_sucios/
├── clientes_sucios.csv       ← 10 clientes con nombres inconsistentes
├── productos_sucios.csv      ← 14 productos con categorías y nombres variados
└── variantes_sucios.csv      ← 15 variantes con tallas y colores mezclados
```

---

## ¿Qué queremos decir con "datos sucios"?

En el mundo real, los datos vienen de muchas fuentes: formularios, planillas,
archivos de sistemas antiguos, tiendas físicas, etc. Los problemas más comunes:

| Problema | Ejemplo | Consecuencia |
|----------|---------|--------------|
| **Mayúsculas/minúsculas aleatorias** | "niña", "Niña", "NIÑA" | `BUSCARV` no encuentra coincidencias |
| **Espacios extra al inicio/fin** | " CARLOS " | Las fórmulas fallan o traen errores |
| **Tildes y acentos inconsistentes** | "ÁNGEL", "ANGELES", "angel" | Tratamiento diferente en análisis |
| **Nombres de categorías mezclados** | "Playera", "playera", "PLAYERA" | No se pueden agrupar ni sumar |
| **Guiones, puntos o espacios en valores** | "chica", "Chica", "chica " | Cada uno es un "valor único" para Excel |

---

## Funciones de Texto que Vamos a Usar

Las funciones clave que veremos hoy:

| Función | Qué hace | Ejemplo |
|---------|----------|---------|
| `ESPACIOS` | Quita espacios al inicio y al final; deja un solo espacio entre palabras | `=ESPACIOS(" HOLA   MUNDO ")` → "HOLA MUNDO" |
| `LIMPIAR` | Quita caracteres no imprimibles (saltos de línea, tabulaciones); **no** quita espacios | `=LIMPIAR(A2)` |
| `MAYUSC` | Convierte todo a mayúsculas | `=MAYUSC("niña")` → "NIÑA" |
| `MINUSC` | Convierte todo a minúsculas | `=MINUSC("PLAYERA")` → "playera" |
| `NOMPROPIO` | Pone en mayúscula la primera letra de cada palabra | `=NOMPROPIO("luis perez")` → "Luis Perez" |
| `SUSTITUIR` | Reemplaza un texto por otro | `=SUSTITUIR(A2,"NIÑA","NIÑA ESTANDAR")` |
| `Y` / `O` | Para combinar múltiples condiciones | `=SI(Y(... , ...),"VERDADERO","FALSO")` |

---

## Ejercicio 1: Limpiar Nombres de Clientes

### Archivo: `datos_sucios/clientes_sucios.csv`

Observa estas inconsistencias en los nombres:

| ID | NOMBRE COMPLETO (SUJO) | PROBLEMA |
|----|------------------------|----------|
| C001 | MARIA GONZALEZ | Bien (mayúsculas) |
| C002 | luis perez | Minúsculas |
| C003 | SOFIA RODRIGUEZ | Bien |
| C004 |  juan   castro | Espacios de más |
| C005 | Patricia LÓPEZ | Tilde en ó |
| C006 | miguel ángel | Espacio antes del acento |
| C007 | Laura GutIerrez | I mayúscola en lugar de tilde |
| C008 | CARLOS | Sobra espacio final |
| C009 | Ana Martínez | Bien |
| C010 | RODRIGO SÁNCHEZ | Tilde en mayúscula |

### Fórmula de limpieza paso a paso:

**Paso 1**: Quitar espacios de más (`ESPACIOS`)
```excel
=ESPACIOS(B2)
```
- C004: `"  juan   castro"` → `"juan castro"`
- C008: `" CARLOS "` → `"CARLOS"`

**Paso 2**: Estandonar a mayúsculas (`MAYUSC`)
```excel
=MAYUSC(ESPACIOS(B2))
```
- C002: `"luis perez"` → `"LUIS PEREZ"`
- C006: `"miguel ángel"` → `"MIGUEL ÁNGEL"` (las tildes se conservan)

**Paso 3**: (Alternativa para nombres) Formato tipo nombre propio (`NOMPROPIO`)
```excel
=NOMPROPIO(ESPACIOS(B2))
```
- C002: `"luis perez"` → `"Luis Perez"`
- C004: `"  juan   castro"` → `"Juan Castro"`
- **Cuándo usarlo**: Nombres de personas o productos que deben verse "presentables"; para llaves y categorías usa `MAYUSC`.

**Paso 4**: (Opcional) Estandarizar a minúsculas si es el formato deseado
```excel
=MINUSC(ESPACIOS(B2))
```
- C002: `"luis perez"` → `"luis perez"` (ya estaba en minúsculas, pero ahora seguro)

### Resultado final (mayúsculas):
| ID | LIMPIADO |
|----|----------|
| C001 | MARIA GONZALEZ |
| C002 | LUIS PEREZ |
| C003 | SOFIA RODRIGUEZ |
| C004 | JUAN CASTRO |
| C005 | PATRICIA LÓPEZ |
| C006 | MIGUEL ÁNGEL |
| C007 | LAURA GUTIÉRREZ |
| C008 | CARLOS |
| C009 | ANA MARTÍNEZ |
| C010 | RODRIGO SÁNCHEZ |

---

## Ejercicio 2: Unificar Categorías de Productos

### Archivo: `datos_sucios/productos_sucios.csv`

Problemas en las categorías y nombres:

| ID | NOMBRE (SUJO) | CATEGORÍA (SUJO) | PROBLEMA |
|----|---------------|------------------|----------|
| P0001 | PLAYERA NIÑA | Playera | Mayúsculas mezcladas |
| P0002 | playera NIÑA | playera | Todo minúsculas |
| P0003 | Playera niña | Playera | "niña" minúscula con tilde |
| P0004 | PANTALÓN CABALLERO | Pantalones | Símbolo de tilde |
| P0005 | pantalón caballero | pantalones | Todo minúsculas |
| P0006 | BLUSA MUJER | Blusas | Todo en mayúsculas |
| P0007 | blusa mujer | blusas | Minúsculas |
| P0008 | Vestido FORMAL | Vestidos | Espacio en medio |
| P0009 | vestido formal | vestidos | Minúsculas |
| P0010 | ABRIGO CASUAL | Abrigos | Bien |
| P0011 | abrigo casual | abrigos | Minúsculas |
| P0012 | Accesorio DEPORTIVO | Accesorios | Todo en mayúsculas |
| P0013 | accesorio deportivo | accesorios | Minúsculas |
| P0014 | PLAYERA DEPORTIVA | Playera | Dos palabras |
| P0015 | playera deportiva | playera | Minúsculas |

### Fórmula para unificar categoría a "MAYUSC SIN TILDES":

**Paso 1**: Limpiar y estandarizar a mayúsculas
```excel
=MAYUSC(ESPACIOS(A2))
```

**Paso 2**: Sustituir variaciones por el término canónico

Para convertir TODAS las variantes a "PLAYERA":
```excel
=ESPACIOS(SUSTITUIR(SUSTITUIR(MAYUSC(ESPACIOS(A2)),"NIÑA",""),"DEPORTIVA",""))
```

**Fórmula más directa y legible** (usando una tabla auxiliar de categorías):

Supongamos que la categoría sucia está en `C2` y que en una tabla auxiliar
`Categorias` que crees para el ejercicio la columna `A` tiene la lista canónica
(`PLAYERA`, `BLUSA`, `VESTIDO`, etc.). La fórmula sería:

```excel
=SI.ERROR(BUSCARV(MAYUSC(ESPACIOS(C2)),Categorias!$A:$A,1,FALSO),"OTROS")
```

**O el enfoque "bruto" - reemplazar todas las variaciones conocidas**:

```excel
=ESPACIOS(SUSTITUIR(SUSTITUIR(SUSTITUIR(SUSTITUIR(MAYUSC(ESPACIOS(C2)),"NIÑA",""),"MUJER",""),"OFICIAL",""),"DEPORTIVA",""))
```

**Resultado deseado** (todas las categorías unificadas):

| ID | CATEGORÍA SUCia | CATEGORÍA LIMPIADA |
|----|-----------------|--------------------|
| P0001 | Playera | PLAYERA |
| P0002 | playera | PLAYERA |
| P0003 | Playera niña | PLAYERA |
| P0004 | PANTALÓN CABALLERO | PANTALÓN |
| P0005 | pantalón caballero | PANTALÓN |
| P0006 | BLUSA MUJER | BLUSA |
| P0007 | blusa mujer | BLUSA |
| P0008 | Vestido FORMAL | VESTIDO |
| P0009 | vestido formal | VESTIDO |
| P0010 | ABRIGO CASUAL | ABRIGO |
| P0011 | abrigo casual | ABRIGO |
| P0012 | Accesorio DEPORTIVO | ACCESORIO |
| P0013 | accesorio deportivo | ACCESORIO |
| P0014 | PLAYERA DEPORTIVA | PLAYERA |
| P0015 | playera deportiva | PLAYERA |

---

## Ejercicio 3: Limpiar Tallas y Colores en Variantes

### Archivo: `datos_sucios/variantes_sucios.csv`

Problemas en talla y color:

| ID | TALLA (SUJO) | COLOR (SUJO) | PROBLEMA |
|----|--------------|--------------|----------|
| V0001 | chica | ROJO | Minúsculas / mayúsculas |
| V0002 | CHICA | rojo | Inverso de mayúsculas |
| V0003 | Chica | ROJO | Primera letra mayúscula |
| V0004 | gorda | NEGRO | Minúsculas |
| V0005 | Gorda | negro | Inverso |
| V0006 | Pequeña | BLANCO | Con tilde en e |
| V0007 | pequeña | blanco | Minúsculas |
| V0008 | PEQUEÑO | BLANCO | Tilde en mayúscula |
| V0009 | Pequeño | blanco | Mixto |
| V0010 | G | VERDE | Una letra |
| V0011 | g | verde | Minúscula |
| V0012 | ÚNICO | Negro | Con tilde |
| V0013 | ÚNICO | negro | Mixto |
| V0014 | M | AZUL | Una letra |
| V0015 | m | azul | Minúscula |

### Fórmula de limpieza:

**Para estandarizar TALLAS a MAYUSC SIN TILDES**:

```excel
=ESPACIOS(SUSTITUIR(SUSTITUIR(MAYUSC(ESPACIOS(D2)),"Ó","O"),"Í","I"))
```

**O el enfoque simplificado** (si no te importan las tildes en un solo carácter):

```excel
=MAYUSC(ESPACIOS(D2))
```

**Resultado** (mayúsculas limpias):

| ID | TALLA SUCia | TALLAS LIMPIAS |
|----|-------------|----------------|
| V0001 | chica | CHICA |
| V0002 | CHICA | CHICA |
| V0003 | Chica | CHICA |
| V0004 | gorda | GORDA |
| V0005 | Gorda | GORDA |
| V0006 | Pequeña | PEQUEÑA |
| V0007 | pequeña | PEQUEÑA |
| V0008 | PEQUEÑO | PEQUEÑO |
| V0009 | Pequeño | PEQUEÑO |
| V0010 | G | G |
| V0011 | g | G |
| V0012 | ÚNICO | ÚNICO |
| V0013 | ÚNICO | ÚNICO |
| V0014 | M | M |
| V0015 | m | M |

### Fórmula para estandarizar COLores a MAYUSC:

```excel
=MAYUSC(ESPACIOS(E2))
```

**Resultado**:

| ID | COLOR SUCio | COLOR LIMPIo |
|----|-------------|--------------|
| V0001 | ROJO | ROJO |
| V0002 | rojo | ROJO |
| V003 | ROJO | ROJO |
| V0004 | NEGRO | NEGRO |
| V0005 | negro | NEGRO |
| V0006 | BLANCO | BLANCO |
| V0007 | blanco | BLANCO |
| V0008 | BLANCO | BLANCO |
| V0009 | BLANCO | BLANCO |
| V0010 | VERDE | VERDE |
| V0011 | verde | VERDE |
| V0012 | NEGRO | NEGRO |
| V0013 | NEGRO | NEGRO |
| V0014 | AZUL | AZUL |
| V0015 | azul | AZUL |

---

## Buscar y Reemplazar (Manual) vs Fórmulas (Automático)

### Opción A: Buscar y Reemplazar Manual (Excel nativo)

1. Selecciona el rango con datos sucios
2. Presiona `CTRL + H` (o `Inicio → Buscar y seleccionar → Buscar y reemplazar`)
3. En "Buscar qué": escribe la variación (ej: "niña")
4. En "Reemplazar con": escribe el estándar (ej: "NIÑA")
5. Clic en "Reemplazar todo"
6. Repite para cada variación

**Ventajas**:
- Fácil de entender para principiantes
- No requiere conocimiento de fórmulas
- Funciona en seleccionados múltiples

**Desventajas**:
- Hay que hacerlo una y otra vez para cada variación
- "Niña" con tilde puede no encontrar "Niña" sin tilde
- Se pierde el historial de cambios (no hay "Deshacer" cruzando archivos)
- Propenso a errores si te saltas alguna variación

### Opción B: Fórmulas Automáticas (Lo que aprendimos hoy)

**Ventajas**:
- Una sola fórmula para todo el rango
- Reproducible en otros archivos
- Puedes ver la lógica y depurarla
- No modificas los datos originales (hacen copia con fórmula)
- Se pueden anidar para muchas variaciones

**Desventajas**:
- Requiere conocer las funciones
- La fórmula puede volverse larga si muchas variaciones
- Necesitas arrastra la fórmula hacia abajo

### Recomendación para el aula:

> **Empieza con `Buscar y Reemplazar`** para que los alumnos entiendan
> qué tipo de variaciones existen en sus datos.
>
> **Pasa a las fórmulas** cuando quieran automatizar el proceso
> para futuras actualizaciones de datos.

---

## Ejercicio Guiado para tus Alumnos

### Instrucciones paso a paso:

#### Parte 1: Limpiar nombres de clientes

1. Abre Excel y ve a `Archivo → Abrir → datos_sucios/clientes_sucios.csv`
2. En columna `C` (NOMBRE), observa las inconsistencias
3. En columna `D`, escribe la fórmula: `=MAYUSC(ESPACIOS(C2))`
4. Arrastra hacia abajo hasta la fila 11
5. Observa cómo se unifican todos los nombres

**Pregunta para reflexionar**: ¿Por qué `C004` ("  juan   castro") se vuelve "JUAN CASTRO" y no "JUAN" solo?

---

#### Parte 2: Unificar categorías de productos

1. En la hoja de `productos_sucios.csv`
2. En la columna `C` (Categoría), observa las 6 variaciones diferentes de "Playera"
3. En columna `D`, escribe la fórmula anidada:

```excel
=ESPACIOS(SUSTITUIR(SUSTITUIR(SUSTITUIR(SUSTITUIR(MAYUSC(ESPACIOS(C2)),"NIÑA",""),"MUJER",""),"OFICIAL",""),"DEPORTIVA",""))
```

4. Arrastra hacia abajo
5. Ahora todas las categorías deben decir "PLAYERA", "PANTALÓN", etc.

**Pregunta para reflexionar**: ¿Por qué usamos `MAYUSC` antes que `SUSTITUIR`? (Pista: "playera" ≠ "Playera" para Excel)

---

#### Parte 3: Validación cruzada

1. Una vez limpios los datos, intenta hacer `BUSCARV` con un código de producto
2. Antes de la limpieza: `=BUSCARV("P0001",Productos!A:K,10,FALSO)` → #N/A (porque la categoría estaba sucia)
3. Después de la limpieza: `=BUSCARV("P0001",Productos!A:K,10,FALSO)` → 199 (precio correcto, columna 10 de `Productos`)

---

## Consejos Adicionales para el Maestro

### 1. Flujo recomendado en clase:

```
5 min:   Mostrar ejemplos de datos sucios (proyección en pantalla)
10 min:  Demostrar `ESPACIOS` + `MAYUSC` en vivo
15 min:  Ejercicio guiado: limpiar nombres de clientes
10 min:  Demostrar `SUSTITUIR` para categorías
15 min:  Ejercicio guiado: unificar categorías de productos
5 min:   Cómo `BUSCARV` funciona DESPUÉS de limpiar
5 min:   Preguntas y dudas
```

### 2. Errores comunes que verás:

- Alumnos que aplican `ESPACIOS` después de `MAYUSC` (el orden importa: limpiar primero)
- Alumnos que intentan `BUSCARV` antes de limpiar → frustración por #N/A
- Alumnos que usan `SUSTITUIR` múltiples veces sin anidar correctamente
- Alumnos que intentan limpiar tildes con `SUSTITUIR` → funciona pero es tedioso; mejor dejar que las tildes se conserven naturalemente

### 3. Conexión con el proyecto "Mi Tienda de Ropa":

> Los datos que generamos al inicio (`datos/`) ya están **limpios** con:
> - Mayúsculas consistentes en tallas (CHICA, GORDA, PEQUEÑO)
> - Colores en MAYUSC (ROJO, AZUL, VERDE)
> - Categorías estandarizadas (PLAYERA, BLUSA, VESTIDO, etc.)
> - IDs con prefijo texto (C000, P0001, V01)
> - Un solo catálogo `Productos` a nivel SKU: no hay `datos/variantes.csv`; la talla, el color, `PrecioCosto` y `PrecioVenta` viven en `Productos`
>
> El ejercicio de hoy explica **por qué** aquella limpieza fue necesaria
> y cómo se hubiera complicado el trabajo si no la hubiéramos hecho.
> Los CSV de `datos_sucios/` se mantienen sucios a propósito para practicar; no son un error del paquete limpio.

---

## Resumen Rápido: Qué función para qué problema

| Problema | Función | Ejemplo rápido |
|----------|---------|----------------|
| Espacios al inicio/final | `ESPACIOS` | `=ESPACIOS(A2)` |
| "juan" → "JUAN" | `MAYUSC` | `=MAYUSC(A2)` |
| "PLAYERA" → "playera" | `MAYUSC` | `=MAYUSC(A2)` |
| Reemplazar "niña" por estándar | `SUSTITUIR` | `=SUSTITUIR(A2,"niña","NIÑA")` |
| Quitar varias variaciones | `SUSTITUIR` anidado | Ver fórmula de la página 3 |
| Conservar tildes naturalmente | Sin función especial | Excel las conserva si ya están |

---

## ¿Qué sigue después de esta clase?

Una vez que tus alumnos dominen la limpieza de datos:

1. **Importar los CSV limpios** a Excel (`Datos → Obtener datos → De texto/CSV`)
2. **Construir el modelo** en Vista de Modelo (relacionar `Ventas[IDCliente]` con `Clientes[IDCliente]` y `Ventas[IDProducto]` con `Productos[IDProducto]`, donde vive el SKU)
3. **Aprender medidas DAX** que son las "versiones Power Pivot" de estas funciones
4. **Crear tablas dinámicas** y dashboards de ventas

---

¿Necesitas que adapte algún ejercicio específico para el nivel de tus alumnos, o que cree una hoja de trabajo adicional con soluciones esperadas?