# Guía Práctica Completa: Looker Studio (Semana 02), Power Query (Semana 03) y Power BI (Semana 04)

> **Propósito:** Esta guía acompaña la base de datos `Riwi_Asistencia_BD.xlsx`, el script `crear_en_google_sheets.gs`, los CSV en `csv_exportados/` y el libro `Riwi_Seguimiento_Integral.xlsx`. Contiene **todas las fórmulas exactas, pasos reproducibles, validaciones, diagrama de modelo estrella, RLS, accesibilidad e insights calculados con los datos reales del paquete** para que el equipo construya y sustente las Semanas 02, 03 y 04 sin fricción.

---

## Semana 02 — Dashboard «Riwi Asistencia» en Looker Studio

### 1. Conexión y verificación de tipos de datos
1. Abre [Looker Studio](https://lookerstudio.google.com) → **Crear › Informe**.
2. Selecciona el conector **Hojas de cálculo de Google** → elige tu archivo `Riwi_Asistencia_BD` (importado desde `Riwi_Asistencia_BD.xlsx` o generado con `crear_en_google_sheets.gs`).
3. Selecciona la hoja **`Asistencias`** (marca *Usar la primera fila como encabezados*).
4. En **Recurso › Gestionar las fuentes de datos añadidas › Editar**, valida los tipos de cada columna:
   - `Fecha` → **Fecha (`AAAAMMDD`)**
   - `MinutosTarde` → **Número** (agregación por defecto: *Promedio* o *Suma* según gráfico)
   - `EsAsistencia` → **Número**
   - `RegistroID`, `SesionID`, `CoderID`, `Estado`, `Clan`, `DiaSemana`, `Justificacion` → **Texto**
5. Añade como segunda fuente de datos la hoja **`Coders`** (para la combinación de datos del paso 5).

### 2. Campos calculados exactos en Looker Studio
En la fuente de datos `Asistencias`, haz clic en **Añadir un campo** y crea exactamente estos 4 campos:

```sql
-- 1. Asistio (Tipo: Número)
CASE WHEN Estado IN ("Presente","Tarde") THEN 1 ELSE 0 END

-- 2. Puntual (Tipo: Número)
CASE WHEN Estado = "Presente" THEN 1 ELSE 0 END

-- 3. % Asistencia (Tipo: Porcentaje)
SUM(Asistio)/COUNT(RegistroID)

-- 4. % Puntualidad (Tipo: Porcentaje)
SUM(Puntual)/COUNT(RegistroID)
```

> **Tip:** Asigna explícitamente el tipo de dato **Porcentaje (`0,0%`)** a `% Asistencia` y `% Puntualidad`. Para el indicador de ausencias puedes crear también `Ausente = CASE WHEN Estado = "Ausente" THEN 1 ELSE 0 END` y sumar `SUM(Ausente)`.

### 3. Fila superior de KPIs (4 tarjetas con comparación temporal)
Coloca 4 **Tarjetas de resultados (Scorecards)** en la franja superior siguiendo el **patrón de lectura en Z** (de izquierda a derecha, de mayor a menor prioridad):

| Tarjeta | Métrica | Formato | Valor esperado en nuestro dataset | Comparación |
|---|---|---|---|---|
| **1. % Asistencia** | `% Asistencia` | Porcentaje (`0,0%`) | **85,8%** (309 / 360) | Periodo anterior |
| **2. % Puntualidad** | `% Puntualidad` | Porcentaje (`0,0%`) | **73,6%** (265 / 360) | Periodo anterior |
| **3. Retraso promedio** | `AVG(MinutosTarde)` con filtro `Estado = "Tarde"` | Número (`0,0 min`) | **15,7 min** (44 llegadas tarde) | Periodo anterior |
| **4. Total Ausencias** | `SUM(Ausente)` (o `COUNT(RegistroID)` con filtro `Estado = "Ausente"`) | Entero | **38 ausencias** | Periodo anterior |

- Activa en cada tarjeta: **Rango de fechas de comparación › Periodo anterior** (con flecha verde/roja invertida en Retraso y Ausencias para que bajar sea positivo).

### 4. Tendencia semanal y comparación (orden ascendente para resaltar lo crítico)
1. **Serie temporal semanal de `% Asistencia`:**
   - Dimensión: `Fecha` (agrupada por **Semana ISO**).
   - Métrica: `% Asistencia`.
   - Título orientador: *"¿Cómo evolucionó la asistencia semana a semana en Cohorte 4?"*
2. **Barras horizontales de `% Asistencia` por Clan (ordenadas de menor a mayor):**
   - Dimensión: `Clan` · Métrica: `% Asistencia` · Orden: **Ascendente** (para que el clan más crítico aparezca primero).
   - Resultado real del dataset: **`Ritchie` (82,5%)** < `Lovelace` (87,5%) = `Turing` (87,5%).
3. **Barras de `% Asistencia` por Día de la semana (ordenadas de menor a mayor):**
   - Dimensión: `DiaSemana` · Métrica: `% Asistencia` · Orden: **Ascendente**.
   - Resultado real del dataset: **`lunes` (74,2%)** < `viernes` (90,0%) < `miércoles` (93,3%).

### 5. Tabla de detalle con mapa de calor + Combinación de datos (Data Blend)
1. Ve a **Recurso › Gestionar combinaciones › Añadir combinación**:
   - **Tabla 1 (izquierda):** `Asistencias` (Clave de unión: `CoderID`; Métricas: `Ausencias`, `Promedio MinutosTarde`, `% Asistencia`).
   - **Tabla 2 (derecha):** `Coders` (Clave de unión: `CoderID`; Dimensiones: `Nombre ficticio`, `Clan`, `Jornada`, `Ruta`).
   - **Tipo de unión:** `Left Outer Join` (Izquierda externa) por `CoderID`.
2. Inserta una **Tabla con mapa de calor** usando la combinación:
   - Dimensiones: `CoderID`, `Nombre ficticio`, `Clan`, `Jornada`, `Ruta`.
   - Métricas: `Ausencias` (mapa de calor rojo), `Promedio MinutosTarde` (mapa de calor ámbar), `% Asistencia`.
   - Ordenar por `Ausencias` descendente.

### 6. Filtros e interacción (Cross-filtering)
- Añade en la barra superior derecha 4 controles:
  1. **Control de periodo** (`Fecha`).
  2. **Lista desplegable:** `Clan` (`Turing`, `Ritchie`, `Lovelace`).
  3. **Lista desplegable:** `Jornada` (`Mañana`, `Tarde`).
  4. **Lista desplegable:** `Ruta` (`Desarrollo Web`, `IA y Datos`).
- Activa **Filtro cruzado (Cross-filtering)** en la pestaña *Configuración* de todos los gráficos de barras y la tabla.

### 7. Diseño visual, Página 2 «Coders en seguimiento» y entrega
- **Reglas de diseño (patrón Z):**
  - Fondo neutro (`#F8FAFC`), tarjetas blancas con borde sutil (`#E2E8F0`), un único color principal corporativo (`#1B365D`) y rojo coral (`#DC2626`) reservado exclusivamente para alertas (`>= 3` ausencias).
  - Títulos que responden una pregunta (evitar títulos genéricos como *"Gráfico 1"*).
  - Contraste mínimo WCAG AA (4.5:1) y etiquetas de datos visibles para que el coordinador decida en **menos de 10 segundos**.
- **Página 2 — «Coders en seguimiento»:**
  - Duplica el encabezado y los filtros.
  - Crea una tabla filtrada por **condición de métrica `Ausencias >= 3`** (en nuestro dataset aparecerán exactamente los **6 coders prioritarios**: `C012`, `C015`, `C007`, `C019`, `C024`, `C028`).
  - Añade una tarjeta de conteo: *"Coders en seguimiento inmediato: 6 (20,0% de la cohorte)"*.
- **Entrega y exportación:**
  - Comparte el informe con tu TL con permiso de **Lector**.
  - Exporta `Coders`, `Sesiones` y `Asistencias` como CSV (ya incluidos y verificados en [`csv_exportados/`](csv_exportados/)).

### 8. Hallazgo y recomendación listos para presentar (Semana 02)
- **Hallazgo:** La asistencia global de Cohorte 4 es del **85,8%** (puntualidad **73,6%**, retraso promedio **15,7 min**), pero los **lunes** concentran **28 de las 38 ausencias (73,7%)** y **23 de las 44 llegadas tarde (52,3%)**, bajando la asistencia a **74,2%** frente a **93,3% los miércoles**. Por clan, **Ritchie (jornada tarde)** presenta el desempeño más crítico (**82,5%** asistencia, **20** llegadas tarde y **3 de los 6 coders** con ≥ 3 ausencias: `C012`, `C015`, `C019`).
- **Recomendación para coordinación:** Activar recordatorios preventivos el domingo en la noche para toda la cohorte, realizar un *check-in* de seguimiento personalizado los lunes a primera hora con los **6 coders en alerta** (`C012`, `C015`, `C007`, `C019`, `C024`, `C028`) y revisar con el TL de **Ritchie** (Andrés Mejía) posibles barreras de transporte o inicio de jornada de la tarde.

---

## Semana 03 — «Riwi Seguimiento Integral» en Excel (Power Query)

> El resultado consolidado y validado con fórmulas vivas ya está construido en [`Riwi_Seguimiento_Integral.xlsx`](Riwi_Seguimiento_Integral.xlsx). A continuación se documentan los pasos exactos de **Power Query** para reproducir el ETL de principio a fin con `Datos › Actualizar todo`.

### Paso a paso reproducible en Power Query
1. **Importar los 4 CSV** (`Datos › Obtener datos › Desde un archivo › Desde el texto/CSV` → **Transformar datos**):
   - `csv_exportados/Asistencias.csv`
   - `csv_exportados/Coders.csv`
   - `csv_exportados/Evaluaciones.csv`
   - `csv_exportados/Ingles.csv`
2. **Limpiar y tipificar con configuración regional `Español (Colombia)`:**
   - En `Asistencias`:
     - `Fecha` → *Usar configuración regional › Fecha › Español (Colombia)* (o ISO `yyyy-mm-dd`).
     - `MinutosTarde` y `EsAsistencia` → *Número entero*.
     - Seleccionar columnas de texto (`Estado`, `Clan`, `Justificacion`) → **Transformar › Formato › Recortar** y **Poner en mayúsculas cada palabra**.
     - Seleccionar `RegistroID` → **Quitar filas › Quitar duplicados**.
     - *Reemplazar valores* en `Estado` para corregir posibles errores de digitación (ej. `"tarde "` → `"Tarde"`, `"presente"` → `"Presente"`).
   - En `Evaluaciones`:
     - `Nota` → *Número decimal* (respetando punto decimal de origen o configuración regional correspondiente) y `Fecha` → *Fecha*.
3. **Agrupar (`Transformar › Agrupar por`):**
   - Desde `Asistencias` (consulta `Resumen_Asistencia`), agrupar por **`CoderID`**:
     - `Total_Registros` = Recuento de filas
     - `Asistencias` = Suma de `EsAsistencia`
     - `Ausencias` = Recuento condicional (`List.Count(List.Select([Estado], each _ = "Ausente"))`)
     - `Prom_Min_Tarde` = Promedio de `MinutosTarde` (filtrando `Estado = "Tarde"` o condicional)
     - Columna personalizada `% Asistencia` = `[Asistencias] / [Total_Registros]`
   - Desde `Evaluaciones` (consulta `Resumen_Evaluaciones`), agrupar por **`CoderID`**:
     - `Nota_Promedio` = Promedio de `Nota`
4. **Combinar en `Maestra_Coders` (`Combinar consultas › Externa izquierda`):**
   - Base: `Coders` + `Resumen_Asistencia` (por `CoderID`) + `Resumen_Evaluaciones` (por `CoderID`) + `Ingles` (por `CoderID`).
   - Expandir las columnas numéricas y de nivel de inglés sin prefijo.
5. **Agregar columna condicional `Riesgo`:**
   - En Power Query (**Agregar columna › Columna condicional**) o como fórmula en Excel (Columna `N` de `Maestra_Coders`):
     ```excel
     =SI(O(H2<0,8;K2<3);"Alto";SI(O(H2<0,9;K2<3,5);"Medio";"Bajo"))
     ```
     *(En OOXML/inglés: `=IF(OR(H2<0.8,K2<3),"Alto",IF(OR(H2<0.9,K2<3.5),"Medio","Bajo"))`)*
   - Regla exacta:
     - **Alto:** `% Asistencia < 80%` **o** `Nota_Promedio < 3,0`
     - **Medio:** `% Asistencia < 90%` **o** `Nota_Promedio < 3,5`
     - **Bajo:** en otro caso
6. **Analizar y validar (hoja `Analisis_y_Correlacion` en `Riwi_Seguimiento_Integral.xlsx`):**
   - **Coders por Riesgo y Clan:** Total = **11 Alto** (Ritchie: 5, Lovelace: 4, Turing: 2), **4 Medio** (Turing: 2, Lovelace: 2, Ritchie: 0), **15 Bajo** (Turing: 6, Ritchie: 5, Lovelace: 4).
   - **Nota promedio por rango de asistencia:**
     - `< 80%` (9 coders): nota promedio **3,41**
     - `80% - 89%` (4 coders): nota promedio **3,30** *(arrastrada por `C004` con 83,3% de asistencia y nota 2,48)*
     - `90% - 100%` (17 coders): nota promedio **3,99**
   - **Correlación (`=COEF.DE.CORREL(Maestra_Coders!H2:H31;Maestra_Coders!K2:K31)`):** **`r = 0,59`** (`R² = 35,1%`).
   - **Interpretación no causal:** Existe una asociación lineal positiva moderada entre asistencia y nota promedio (`r = 0,59`), pero **no podemos afirmar causalidad** porque variables no medidas (hábitos de estudio autónomo, base técnica previa o conectividad) influyen simultáneamente en ambos indicadores.
   - **Validación manual (Spot-check):** Verificados `C012` (Alto por doble factor), `C004` (Alto por nota pese a 83,3% asistencia) y `C001` (Bajo) con `INDEX/MATCH` (`BUSCARX`), confirmando **100% de coincidencia (`OK - Coincide`)**.

---

## Semana 04 — Tablero «Riwi Alerta Temprana» en Power BI

### 1. Modelo en Esquema Estrella (Star Schema)
Importa los CSV de `csv_exportados/` (`Asistencias`, `Evaluaciones`, `Coders`, `Ingles`) y crea la tabla `Clanes` (desde `Riwi_Asistencia_BD.xlsx` o *Especificar datos*).

```mermaid
erDiagram
    CLANES ||--o{ CODERS : "1 a muchos (Clan)"
    CODERS ||--o{ ASISTENCIAS : "1 a muchos (CoderID)"
    CODERS ||--o{ EVALUACIONES : "1 a muchos (CoderID)"
    CODERS ||--|| INGLES : "1 a 1 (CoderID)"
    CALENDARIO ||--o{ ASISTENCIAS : "1 a muchos (Date -> Fecha)"
    CALENDARIO ||--o{ EVALUACIONES : "1 a muchos (Date -> Fecha)"

    CLANES {
        string Clan PK
        string TL
        string Jornada
    }
    CODERS {
        string CoderID PK
        string NombreFicticio
        string Clan FK
        string Cohorte
        string Jornada
        string Ruta
        string Estado
    }
    CALENDARIO {
        date Date PK
        int Semana
        string Dia
    }
    ASISTENCIAS {
        string RegistroID PK
        date Fecha FK
        string SesionID
        string CoderID FK
        string Estado
        int MinutosTarde
    }
    EVALUACIONES {
        string EvalID PK
        string CoderID FK
        date Fecha FK
        string Modulo
        float Nota
    }
    INGLES {
        string CoderID PK
        string NivelIngles
        int PuntajeDiagnostico
    }
```

- **Relaciones:** Todas **1 a muchos (`1:*`)** con dirección de filtro cruzado **Única** (excepto `Coders`–`Ingles` `1:1`), evitando relaciones bidireccionales innecesarias.

### 2. Tabla `Calendario` en DAX (marcar como Tabla de fechas)
En **Modelado › Nueva tabla**:

```dax
Calendario =
ADDCOLUMNS(
    CALENDAR(MIN(Asistencias[Fecha]), MAX(Asistencias[Fecha])),
    "Semana", WEEKNUM([Date], 2),
    "Dia", FORMAT([Date], "dddd", "es-CO")
)
```
> Haz clic derecho en `Calendario` → **Marcar como tabla de fechas** seleccionando la columna `[Date]`.

### 3. Medidas DAX exactas (con valores de validación cruzada vs. Semana 03)
Crea una tabla contenedora `_Medidas` y añade exactamente estas 5 medidas:

```dax
Registros = COUNTROWS(Asistencias)

% Asistencia =
DIVIDE(
    CALCULATE([Registros], Asistencias[Estado] IN {"Presente", "Tarde"}),
    [Registros]
)

Ausencias =
CALCULATE([Registros], Asistencias[Estado] = "Ausente")

Nota Promedio = AVERAGE(Evaluaciones[Nota])

Coders en Riesgo =
COUNTROWS(
    FILTER(
        VALUES(Coders[CoderID]),
        [% Asistencia] < 0.8 || [Nota Promedio] < 3
    )
)
```

#### Validación cruzada Power BI vs. Excel (Semana 03)
Comprueba al menos 2 valores contra `Riwi_Seguimiento_Integral.xlsx`:
- **`% Asistencia` global:** debe dar exactamente **85,8%** (`309 / 360`).
- **`Nota Promedio` global:** debe dar exactamente **3,72**.
- **`Coders en Riesgo` (Alto):** debe dar exactamente **11** (`Ritchie: 5`, `Lovelace: 4`, `Turing: 2`).
- **Check puntual `C012`:** `% Asistencia = 66,7%`, `Ausencias = 4`, `Nota Promedio = 2,51` → coincide 100%.

### 4. Visuales y semáforo accesible (ícono + texto)
1. **3 Tarjetas KPI superiores:** `% Asistencia` (**85,8%**), `Nota Promedio` (**3,72**), `Coders en Riesgo` (**11**).
2. **Línea semanal de `% Asistencia`:** Eje X = `Calendario[Semana]`, Eje Y = `[% Asistencia]`, línea constante objetivo en `0,80` (umbral de riesgo).
3. **Barras por Clan:** Eje = `Clanes[Clan]`, Valores = `[% Asistencia]` y `[Coders en Riesgo]`.
4. **Matriz por Coder con semáforo accesible (ícono + texto):**
   - Filas: `Coders[CoderID]`, `Coders[Nombre ficticio]`, `Clanes[Clan]`.
   - Valores: `[% Asistencia]`, `[Ausencias]`, `[Nota Promedio]`, y medida auxiliar:
     ```dax
     Estado Riesgo =
     VAR att = [% Asistencia]
     VAR nota = [Nota Promedio]
     RETURN
     IF(att < 0.8 || nota < 3, "🔴 Alto",
         IF(att < 0.9 || nota < 3.5, "🟡 Medio", "🟢 Bajo")
     )
     ```
   - Configura **Formato condicional › Íconos + texto** (nunca depender solo del color, para accesibilidad daltónica).
5. **Segmentadores (Slicers):** `Clanes[Clan]`, `Coders[Jornada]` y `Calendario[Semana]`.

### 5. Accesibilidad y Seguridad a Nivel de Fila (RLS)
- **Checklist de accesibilidad:**
  - **Texto alternativo (Alt Text)** en cada visual (*Formato › General › Texto alternativo*), describiendo qué responde cada gráfico (ej.: *"Barras horizontales que muestran el porcentaje de asistencia por clan; Ritchie tiene el menor valor con 82,5%"*).
  - **Orden de tabulación (Tab Order):** en *Ver › Selección › Orden de tabulación*, ordenar de arriba-izquierda hacia abajo-derecha: Segmentadores → Tarjetas KPI → Tendencia semanal → Barras por Clan → Matriz de alerta.
  - **Contraste:** texto oscuro `#1F2937` sobre blanco `#FFFFFF` (ratio > 12:1) y etiquetas de riesgo con ícono + palabra (`Alto`, `Medio`, `Bajo`).
- **Seguridad a Nivel de Fila (RLS — `Modelado › Administrar roles`):**
  Crea 3 roles aplicando el filtro DAX sobre la tabla **`Clanes`** (que filtra en cascada `Coders` → `Asistencias` y `Evaluaciones`):

  | Nombre del Rol | Tabla filtrada | Expresión DAX | TL asignado | Coders visibles |
  |---|---|---|---|---|
  | `TL_Turing` | `Clanes` | `[Clan] = "Turing"` | Camila Restrepo | `C001`–`C010` (2 en riesgo Alto) |
  | `TL_Ritchie` | `Clanes` | `[Clan] = "Ritchie"` | Andrés Mejía | `C011`–`C020` (5 en riesgo Alto) |
  | `TL_Lovelace` | `Clanes` | `[Clan] = "Lovelace"` | Sofía Cardona | `C021`–`C030` (4 en riesgo Alto) |

  - Prueba cada rol en **Modelado › Ver como** para comprobar que cada TL únicamente visualiza los 10 coders de su clan y sus métricas filtradas.

### 6. Historia de datos: Insight en 1 frase + Recomendación final (Presentación al Coordinador Académico)
- **Insight (dato + comparación + implicación):**
  > *"En Cohorte 4, el **36,7% de los coders (11 de 30)** clasifica en **riesgo Alto** —concentrándose casi la mitad en el clan **Ritchie (5 de 10, vs. 2 de 10 en Turing)** y con caídas de asistencia los **lunes al 74,2%** frente al **93,3% los miércoles**—, lo que evidencia que monitorear únicamente la asistencia deja ciegos casos críticos como `C004` (83,3% de asistencia y nota 2,48) y `C022` (91,7% y nota 2,78)."*
- **Recomendación accionable para coordinación académica:**
  > *"Instaurar una rutina de alerta temprana cada lunes a las 8:00 a. m. usando el tablero con RLS por clan para priorizar tres frentes: (1) contacto inmediato con **`C012` Sofía Benítez Arias** (doble alerta crítica: 66,7% de asistencia, 4 ausencias y nota 2,51), (2) tutorías académicas focalizadas para coders con buena asistencia pero bajo rendimiento (**`C004`** y **`C022`**), y (3) plan de puntualidad de lunes en la jornada tarde de **Ritchie** junto a su TL."*
