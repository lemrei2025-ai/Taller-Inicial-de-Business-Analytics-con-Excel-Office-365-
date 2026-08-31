# Taller Inicial de Business Analytics con Excel (Office 365)

Taller introductorio, paso a paso, para aprender los fundamentos del análisis de datos de negocio (business analytics) usando Microsoft Excel 365, el complemento **Power Query** y las herramientas estadísticas nativas de Excel (**Herramientas para análisis / Análisis de datos** y **Solver**).

El taller está redactado como una guía autocontenida: incluye teoría breve, instrucciones exactas de menú para Office 365 y un conjunto de datos de ejemplo (`data/ventas_ejemplo.csv`) para practicar cada ejercicio.

## Tabla de contenido

1. [Objetivos del taller](#1-objetivos-del-taller)
2. [Público objetivo y requisitos](#2-público-objetivo-y-requisitos)
3. [Conjunto de datos de ejemplo](#3-conjunto-de-datos-de-ejemplo)
4. [Sesión 1 — Fundamentos de Excel para análisis de negocio](#sesión-1--fundamentos-de-excel-para-análisis-de-negocio)
5. [Sesión 2 — Limpieza y transformación de datos con Power Query](#sesión-2--limpieza-y-transformación-de-datos-con-power-query)
6. [Sesión 3 — Análisis estadístico con complementos: Análisis de datos y Solver](#sesión-3--análisis-estadístico-con-complementos-análisis-de-datos-y-solver)
7. [Reto final integrador](#7-reto-final-integrador)
8. [Checklist de habilidades adquiridas](#8-checklist-de-habilidades-adquiridas)
9. [Recursos adicionales](#9-recursos-adicionales)
10. [Estructura del repositorio](#10-estructura-del-repositorio)

---

## 1. Objetivos del taller

Al finalizar el taller, el participante estará en capacidad de:

- Organizar datos de negocio en formato de tabla dentro de Excel, aplicando buenas prácticas.
- Calcular indicadores básicos con fórmulas nativas de Excel.
- Construir tablas y gráficos dinámicos para resumir información.
- Importar, limpiar y transformar datos "sucios" utilizando Power Query.
- Activar y usar el complemento **Herramientas para análisis** para calcular estadística descriptiva y construir un histograma.
- Activar y usar el complemento **Solver** para resolver un problema simple de optimización de negocio.
- Integrar todo lo anterior en un mini-tablero de análisis.

## 2. Público objetivo y requisitos

Este taller está dirigido a personas sin experiencia previa en análisis de datos que deseen dar sus primeros pasos en business analytics.

Requisitos:

- Microsoft Excel, versión de **Microsoft 365** (de escritorio, Windows o Mac). Los menús descritos corresponden a la interfaz de Office 365; en versiones anteriores (Excel 2016/2019) los nombres de algunos menús pueden variar levemente.
- No se requiere conocimiento previo de programación ni de estadística avanzada.
- Conocimientos básicos de manejo de archivos (abrir, guardar, copiar).

No es necesario instalar nada adicional: Power Query, Herramientas para análisis y Solver ya vienen incluidos en Excel 365; solo es necesario activarlos, lo cual se explica en la Sesión 2 y la Sesión 3.

## 3. Conjunto de datos de ejemplo

El archivo [`data/ventas_ejemplo.csv`](data/ventas_ejemplo.csv) contiene un registro de ventas ficticio con las siguientes columnas:

| Columna | Descripción |
|---|---|
| `Fecha` | Fecha de la venta (AAAA-MM-DD) |
| `Region` | Ciudad donde ocurrió la venta |
| `Producto` | Nombre del producto vendido |
| `Vendedor` | Nombre de la persona que realizó la venta |
| `Unidades` | Cantidad de unidades vendidas |
| `PrecioUnitario` | Precio de venta por unidad (COP) |

El archivo contiene **426 registros** de ventas, correspondientes a 7 productos, 6 ciudades y 6 vendedores, distribuidos a lo largo de 18 meses (enero de 2025 a junio de 2026). Este volumen es suficiente para que las tablas dinámicas, el histograma y el ejercicio de Solver arrojen resultados representativos, en lugar de una muestra demasiado pequeña.

Además, el archivo se dejó **intencionalmente con inconsistencias típicas de datos reales**, para que sirvan de material de práctica en la Sesión 2:

- 16 valores de `Region` escritos con combinaciones de mayúsculas y minúsculas distintas, y con espacios extra (por ejemplo `"MEDELLÍN"`, `"  cali  "`).
- 5 nombres de `Vendedor` con espacios adicionales al final.
- 6 filas duplicadas exactas.
- 6 celdas vacías en la columna `Unidades`.
- 4 valores negativos por error de digitación en `PrecioUnitario`.

Se recomienda descargar este archivo antes de comenzar y guardarlo en una carpeta de trabajo local.

---

## Sesión 1 — Fundamentos de Excel para análisis de negocio

**Duración estimada:** 45-60 minutos.

### 1.1 Preparar el archivo de trabajo

1. Se abre Microsoft Excel 365 y se crea un libro en blanco.
2. Se guarda el libro con el nombre `taller_business_analytics.xlsx` en la carpeta de trabajo.
3. En una hoja llamada `Datos_Crudos`, se importa el archivo `ventas_ejemplo.csv`: pestaña **Datos > Obtener datos > Desde un archivo > Desde texto/CSV**, se selecciona el archivo y se elige **Cargar**.

> Nota: este mismo archivo se volverá a importar en la Sesión 2, pero esta vez a través de Power Query, para poder limpiarlo antes de cargarlo. En esta primera sesión se trabaja con los datos tal como llegan, para practicar fórmulas básicas.

### 1.2 Buenas prácticas de organización de datos

Antes de analizar cualquier información, conviene verificar que los datos estén en formato "tabular", es decir:

- Una sola fila de encabezados, con un nombre único por columna.
- Un solo dato por celda (sin celdas combinadas).
- Un registro por fila (cada fila es una venta).
- Sin filas ni columnas totalmente vacías intercaladas entre los datos.

El archivo de ejemplo ya cumple con este formato, lo cual permite convertirlo directamente en una tabla de Excel.

### 1.3 Convertir el rango en una Tabla de Excel

1. Se selecciona cualquier celda dentro del rango de datos.
2. Se aplica el atajo **Ctrl + T** (o **Insertar > Tabla**).
3. Se confirma que la opción "La tabla tiene encabezados" esté marcada y se acepta.
4. En la pestaña **Diseño de tabla**, se renombra la tabla como `tblVentas` (campo "Nombre de la tabla" en el extremo izquierdo).

Trabajar con tablas de Excel (en lugar de rangos sueltos) permite que las fórmulas se expandan automáticamente al agregar nuevas filas y facilita referirse a columnas por su nombre.

### 1.4 Fórmulas básicas de análisis

En una hoja nueva llamada `Resumen`, se calculan los siguientes indicadores usando referencias a `tblVentas`:

| Indicador | Fórmula sugerida |
|---|---|
| Unidades totales vendidas | `=SUMA(tblVentas[Unidades])` |
| Precio promedio | `=PROMEDIO(tblVentas[PrecioUnitario])` |
| Número de ventas registradas | `=CONTARA(tblVentas[Fecha])` |
| Ventas del producto "Laptop" | `=CONTAR.SI(tblVentas[Producto];"Laptop")` |
| Unidades vendidas en Bogotá | `=SUMAR.SI(tblVentas[Region];"Bogotá";tblVentas[Unidades])` |
| Precio unitario máximo | `=MAX(tblVentas[PrecioUnitario])` |
| Precio unitario mínimo | `=MIN(tblVentas[PrecioUnitario])` |

> Nota: dado que los datos crudos aún contienen inconsistencias de mayúsculas/minúsculas y espacios en `Region`, funciones como `SUMAR.SI` pueden no capturar todas las variantes de una misma ciudad (por ejemplo, no sumarán juntas `"Bogotá"` y `"BOGOTÁ "`). Esta limitación es intencional: sirve para evidenciar, en la práctica, por qué es necesario limpiar los datos antes de analizarlos, tal como se hará en la Sesión 2.

### 1.5 Búsqueda de datos con BUSCARX (o BUSCARV)

Como ejercicio adicional, se crea una pequeña tabla auxiliar en la hoja `Resumen` con dos columnas, `Producto` y `Categoría` (por ejemplo: Laptop-Tecnología, Monitor-Tecnología, Teclado-Accesorios, Mouse-Accesorios, Impresora-Oficina, Audífonos-Accesorios, Webcam-Tecnología). Luego, en `tblVentas`, se agrega una columna `Categoría` que busca el valor correspondiente:

- En Excel 365: `=BUSCARX([@Producto];TablaAuxiliar[Producto];TablaAuxiliar[Categoría])`
- Alternativa clásica (también válida en 365): `=BUSCARV([@Producto];TablaAuxiliar;2;FALSO)`

### 1.6 Tabla dinámica básica

1. Se selecciona cualquier celda de `tblVentas`.
2. Se va a **Insertar > Tabla dinámica** y se elige ubicarla en una hoja nueva llamada `TD_Resumen`.
3. En el panel de campos, se arrastra `Region` al área de **Filas**, `Producto` al área de **Columnas** y `Unidades` al área de **Valores** (se verifica que agregue como "Suma de Unidades").
4. Se observa cómo la tabla dinámica resume automáticamente las unidades vendidas por región y producto.

### 1.7 Gráfico dinámico simple

1. Con la tabla dinámica seleccionada, se va a **Analizar tabla dinámica > Gráfico dinámico**.
2. Se elige un gráfico de columnas agrupadas y se acepta.
3. Se ajusta el título del gráfico a "Unidades vendidas por región y producto".

Con esto finaliza la Sesión 1: el participante ya cuenta con una tabla estructurada, indicadores básicos y una primera visualización, aunque construidos sobre datos que todavía tienen inconsistencias. La Sesión 2 aborda cómo corregir esas inconsistencias de forma sistemática.

---

## Sesión 2 — Limpieza y transformación de datos con Power Query

**Duración estimada:** 60-75 minutos.

### 2.1 ¿Qué es Power Query y cuándo usarlo?

Power Query es el complemento de Excel para conectarse a fuentes de datos, limpiarlas y transformarlas antes de llevarlas a una hoja de cálculo. Es especialmente útil cuando los datos vienen de sistemas externos (como el CSV de este taller) y contienen errores de formato, duplicados o valores faltantes. A diferencia de limpiar los datos manualmente, Power Query registra cada paso aplicado, por lo que el proceso se puede repetir automáticamente cada vez que se actualicen los datos de origen.

En Excel 365, Power Query está integrado de forma nativa en la pestaña **Datos**; no requiere instalación aparte.

### 2.2 Importar el archivo a través de Power Query

1. En el libro `taller_business_analytics.xlsx`, se va a **Datos > Obtener datos > Desde un archivo > Desde texto/CSV**.
2. Se selecciona nuevamente `ventas_ejemplo.csv`.
3. En la ventana de vista previa, en lugar de elegir "Cargar", se elige **Transformar datos**. Esto abre el **Editor de Poder Query** (Power Query Editor) sin haber cargado aún los datos a la hoja.

### 2.3 Corregir los tipos de datos

1. En el editor, se revisan los íconos en el encabezado de cada columna, que indican el tipo de dato detectado.
2. Se verifica que `Fecha` sea de tipo **Fecha**, `Unidades` sea **Número entero** y `PrecioUnitario` sea **Número decimal** o **Número entero**. Si algún tipo es incorrecto, se hace clic derecho en el encabezado de la columna y se elige **Cambiar tipo**, seleccionando el tipo correcto.

### 2.4 Limpiar la columna `Region`

1. Se selecciona la columna `Region`.
2. Se va a **Transformar > Formato > Recortar** (Trim), para eliminar espacios al inicio y al final de cada valor.
3. Se va nuevamente a **Transformar > Formato > Poner en mayúsculas cada palabra** (o **Capitalizar cada palabra**), para unificar el uso de mayúsculas y minúsculas (por ejemplo, que `"MEDELLÍN"` y `"medellín"` queden ambas como `"Medellín"`).

### 2.5 Limpiar la columna `Vendedor`

Se repite el paso de **Recortar** (Trim) sobre la columna `Vendedor`, para eliminar los espacios adicionales detectados en algunos nombres.

### 2.6 Eliminar filas duplicadas

1. Se seleccionan todas las columnas (clic en la esquina superior izquierda de la tabla o **Ctrl + A** dentro de la vista de datos).
2. Se va a **Inicio > Quitar filas > Quitar duplicados**.
3. Power Query conserva solo la primera aparición de cada fila idéntica.

### 2.7 Tratar los valores faltantes en `Unidades`

Existen dos enfoques válidos; se recomienda usar el primero como práctica inicial:

- **Opción A — Eliminar las filas incompletas:** se hace clic en la flecha del encabezado de `Unidades` y se desmarca la opción `(vacío)` o `null`, dejando fuera esas filas.
- **Opción B — Rellenar con un valor:** se selecciona la columna `Unidades`, clic derecho, **Reemplazar valores**, y se reemplaza `null` por `0`. Esta opción es útil cuando se quiere conservar el registro de la venta aunque falte el dato de cantidad.

### 2.8 Corregir el valor negativo en `PrecioUnitario`

1. Se va a **Agregar columna > Columna personalizada**.
2. Se asigna el nombre `PrecioCorregido` y se escribe la fórmula: `= Number.Abs([PrecioUnitario])`.
3. Esto convierte cualquier valor negativo en positivo, corrigiendo el error de digitación detectado en el conjunto de datos.
4. Se elimina la columna original `PrecioUnitario` y se renombra `PrecioCorregido` como `PrecioUnitario` (clic derecho sobre el encabezado > **Cambiar nombre**).

### 2.9 Crear una columna calculada: Total de la venta

1. Se va a **Agregar columna > Columna personalizada**.
2. Se asigna el nombre `Total` y se escribe la fórmula: `= [Unidades] * [PrecioUnitario]`.
3. Se cambia el tipo de la nueva columna a **Número decimal**.

### 2.10 Cargar los datos limpios a Excel

1. Se va a **Inicio > Cerrar y cargar > Cerrar y cargar en...**.
2. Se elige la opción **Tabla** y se selecciona ubicarla en una hoja nueva, que se puede renombrar como `Datos_Limpios`.
3. Se confirma. Power Query crea la tabla depurada en la hoja indicada y deja registrada la consulta (visible en el panel **Consultas y conexiones**).

### 2.11 Actualizar los datos (concepto de refresco)

Uno de los beneficios principales de Power Query es que, si el archivo `ventas_ejemplo.csv` cambia en el futuro (por ejemplo, se agregan nuevas ventas), basta con hacer clic derecho sobre la tabla `Datos_Limpios` y elegir **Actualizar**, o usar **Datos > Actualizar todo**, para que todos los pasos de limpieza se vuelvan a aplicar automáticamente sobre los datos nuevos.

Con esto finaliza la Sesión 2: el participante cuenta ahora con una tabla `Datos_Limpios` confiable, sin duplicados, con textos normalizados y con una columna de `Total` calculada, lista para el análisis estadístico de la Sesión 3.

---

## Sesión 3 — Análisis estadístico con complementos: Análisis de datos y Solver

**Duración estimada:** 60-75 minutos.

### 3.1 Activar los complementos de Excel

Los complementos **Herramientas para análisis** (Analysis ToolPak) y **Solver** vienen incluidos en Excel 365, pero no están activados por defecto. Para activarlos:

1. Se va a **Archivo > Opciones**.
2. En el panel izquierdo, se selecciona **Complementos**.
3. En la parte inferior, junto a "Administrar", se verifica que esté seleccionado **Complementos de Excel** y se hace clic en **Ir...**.
4. En la ventana emergente, se marcan las casillas **Herramientas para análisis** y **Solver**.
5. Se hace clic en **Aceptar**.
6. Tras la activación, aparece un nuevo grupo llamado **Análisis** dentro de la pestaña **Datos**, con los botones **Análisis de datos** y **Solver**.

### 3.2 Estadística descriptiva

1. Se ubica en la hoja `Datos_Limpios`.
2. Se va a **Datos > Análisis de datos** y se selecciona **Estadística descriptiva**.
3. En **Rango de entrada**, se selecciona la columna `Total` (incluyendo el encabezado) y se marca la casilla **Rótulos en la primera fila**.
4. En **Opciones de salida**, se elige **En una hoja nueva** y se le asigna el nombre `Estadistica_Descriptiva`.
5. Se marca la casilla **Resumen de estadísticas** y se acepta.
6. Excel genera automáticamente indicadores como media, mediana, desviación estándar, mínimo, máximo y rango del total de ventas.

Se recomienda que el participante interprete brevemente por escrito, en la misma hoja, qué indican estos resultados sobre el comportamiento de las ventas (por ejemplo: si la media y la mediana están muy alejadas, esto sugiere la presencia de ventas atípicas o "outliers").

### 3.3 Construcción de un histograma

1. Antes de generar el histograma, se define un rango de "clases" (bins) en una columna auxiliar. Por ejemplo, en la hoja `Estadistica_Descriptiva`, se crea una columna `Clases` con los valores: `500000`, `1000000`, `2000000`, `3000000`, `5000000`, `8000000` (límites superiores de cada rango de valor total de venta).
2. Se va a **Datos > Análisis de datos** y se selecciona **Histograma**.
3. En **Rango de entrada**, se selecciona la columna `Total` de `Datos_Limpios`.
4. En **Rango de clases**, se selecciona la columna `Clases` creada en el paso 1.
5. En **Opciones de salida**, se elige **En una hoja nueva** con el nombre `Histograma_Ventas`, y se marca la casilla **Crear gráfico**.
6. Se acepta. Excel genera una tabla de frecuencias y un gráfico de barras que muestra cuántas ventas caen dentro de cada rango de valor.

Este histograma permite identificar, por ejemplo, si la mayoría de las ventas del negocio corresponden a montos bajos (accesorios) o si existe un número relevante de ventas de alto valor (equipos como laptops).

### 3.4 Optimización simple con Solver

Solver permite resolver problemas en los que se busca maximizar o minimizar un resultado, sujeto a restricciones. A continuación se plantea un ejercicio simple de mezcla de productos.

**Escenario:** una tienda debe decidir cuántas unidades vender de tres productos (Laptop, Monitor, Teclado) en el próximo mes, con el objetivo de maximizar la utilidad total, sabiendo que:

- La utilidad por unidad es: Laptop = 400.000, Monitor = 90.000, Teclado = 25.000 (valores en COP, usados solo con fines didácticos).
- La bodega solo tiene capacidad para almacenar 60 unidades en total entre los tres productos.
- El presupuesto disponible para comprar inventario es de 30.000.000 COP, y el costo de compra por unidad es: Laptop = 2.200.000, Monitor = 500.000, Teclado = 90.000.

**Preparación de la hoja de cálculo** (se sugiere una hoja nueva llamada `Solver_Optimizacion`):

| Celda | Contenido |
|---|---|
| B2:B4 | Unidades a vender de Laptop, Monitor y Teclado (celdas variables, inicialmente en 0) |
| C2:C4 | Utilidad unitaria de cada producto (400000, 90000, 25000) |
| D2:D4 | Costo unitario de cada producto (2200000, 500000, 90000) |
| B6 | Utilidad total: `=SUMAPRODUCTO(B2:B4;C2:C4)` |
| B7 | Unidades totales: `=SUMA(B2:B4)` |
| B8 | Costo total de inventario: `=SUMAPRODUCTO(B2:B4;D2:D4)` |

**Configuración de Solver:**

1. Se va a **Datos > Solver**.
2. En **Establecer objetivo**, se selecciona la celda `B6` (Utilidad total) y se marca **Máx**.
3. En **Cambiando las celdas de variables**, se seleccionan las celdas `B2:B4`.
4. Se agregan las restricciones con el botón **Agregar**:
   - `B7 <= 60` (capacidad de bodega)
   - `B8 <= 30000000` (presupuesto disponible)
   - `B2:B4 >= 0` (no se pueden vender unidades negativas)
5. En el método de resolución, se elige **Simplex LP** (adecuado para modelos lineales como este).
6. Se hace clic en **Resolver**.
7. En la ventana de resultados, se elige **Mantener la solución de Solver** y se acepta.

Solver devuelve la combinación de unidades de cada producto que maximiza la utilidad total sin exceder ni la capacidad de bodega ni el presupuesto disponible. Se recomienda que el participante pruebe modificar alguna restricción (por ejemplo, aumentar la capacidad de bodega a 80 unidades) y vuelva a ejecutar Solver, para observar cómo cambia la solución óptima.

Con esto finaliza la Sesión 3: el participante ha aplicado estadística descriptiva, ha construido un histograma y ha resuelto un primer problema de optimización de negocio con Solver.

---

## 7. Reto final integrador

Como cierre del taller, se propone que el participante construya, en una hoja nueva llamada `Tablero_Final`, un mini-tablero de business analytics que combine lo aprendido en las tres sesiones:

1. Una tabla dinámica basada en `Datos_Limpios` que muestre el total de ventas (`Total`) por `Region` y por `Producto`.
2. Un gráfico dinámico asociado a esa tabla dinámica.
3. El resumen de estadística descriptiva de la columna `Total` (puede copiarse desde la hoja `Estadistica_Descriptiva`).
4. El histograma construido en la Sesión 3.
5. Un breve texto (3 a 5 líneas) redactado por el participante con las principales conclusiones de negocio observadas en los datos.

## 8. Checklist de habilidades adquiridas

- [ ] Organizar datos en una Tabla de Excel (`Ctrl + T`).
- [ ] Calcular indicadores con `SUMA`, `PROMEDIO`, `CONTAR.SI`, `SUMAR.SI`, `MAX`, `MIN`.
- [ ] Buscar datos entre tablas con `BUSCARX` o `BUSCARV`.
- [ ] Crear una tabla dinámica y su gráfico asociado.
- [ ] Importar un archivo mediante Power Query.
- [ ] Aplicar limpieza de texto (Recortar, Capitalizar), quitar duplicados y tratar valores faltantes en Power Query.
- [ ] Crear columnas personalizadas en Power Query (por ejemplo, con `Number.Abs` o multiplicaciones).
- [ ] Activar los complementos Herramientas para análisis y Solver.
- [ ] Generar estadística descriptiva y un histograma.
- [ ] Configurar y resolver un modelo simple de optimización con Solver.

## 9. Recursos adicionales

- Documentación oficial de Power Query: https://learn.microsoft.com/es-es/power-query/
- Documentación oficial de Solver: https://support.microsoft.com/es-es/office/definir-y-resolver-un-problema-mediante-solver-5d1a388f-079d-43ac-a7eb-f63e45925040
- Documentación oficial de Herramientas para análisis: https://support.microsoft.com/es-es/office/usar-las-herramientas-de-análisis-para-realizar-análisis-de-datos-complejos-6c67ccf0-f4a9-487c-8dec-bdb5a2cefab6
- Guía de funciones de Excel: https://support.microsoft.com/es-es/office/funciones-de-excel-por-categoría-5f91f4e9-7b42-46d2-9bd1-63f26a86c0eb

## 10. Estructura del repositorio

```
taller-business-analytics-excel/
├── README.md                 # Este taller, paso a paso
└── data/
    └── ventas_ejemplo.csv    # Conjunto de datos de ejemplo usado en los ejercicios
```

Para reutilizar este taller, basta con clonar o descargar el repositorio y abrir Excel 365 siguiendo las instrucciones de cada sesión en el orden presentado.
