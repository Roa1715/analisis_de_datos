# Análisis de Datos — Paquete Completo (Semanas 01 a 04 · Trayecto 2 Riwi)

Este directorio contiene **todos los entregables, archivos listos para Google Sheets, CSV normalizados, libro de Excel analítico y guía paso a paso** del módulo **Análisis de Datos** de Riwi (*Proyecto 1: «Riwi Asistencia»* y *Proyecto 2: «Riwi Seguimiento Integral / Alerta Temprana»*).

---

## Contenido del paquete

| Archivo / Carpeta | Semana | Descripción |
|---|---|---|
| [`Riwi_Asistencia_BD.xlsx`](Riwi_Asistencia_BD.xlsx) | **Semana 01** | Base de datos completa lista para subir a **Google Sheets** (o abrir en Excel). Incluye las **6 hojas exactas** (`Coders`, `Clanes`, `Sesiones`, `Asistencias`, `Catalogos` protegida, `KPIs`), 360 registros, fórmulas vivas, validaciones de datos y formato condicional. |
| [`crear_en_google_sheets.gs`](crear_en_google_sheets.gs) | **Semana 01** | Script de **Google Apps Script** que construye la BD nativa en Google Sheets con configuración regional **`es_CO`**, fórmulas exactas en español (`=BUSCARX`, `=TEXTO`, `=SI`, `=QUERY`, etc.) **y además crea y vincula automáticamente el Google Form «Registro de asistencia»**. |
| [`csv_exportados/`](csv_exportados/) | **Semanas 02–04** | Los 5 archivos CSV limpios en UTF-8 (`Coders.csv`, `Sesiones.csv`, `Asistencias.csv`, `Evaluaciones.csv`, `Ingles.csv`) listos para Looker Studio, Excel Power Query y Power BI. |
| [`Riwi_Seguimiento_Integral.xlsx`](Riwi_Seguimiento_Integral.xlsx) | **Semana 03** | Libro consolidado de seguimiento integral con 5 hojas (`Maestra_Coders`, `Analisis_y_Correlacion`, `Datos_Asistencias`, `Datos_Evaluaciones`, `Datos_Ingles`), regla condicional de `Riesgo`, tablas resumen, correlación `=CORREL()` y validación manual (*spot-check*) de 3 coders. |
| [`guia_looker_studio_y_powerbi.md`](guia_looker_studio_y_powerbi.md) | **Semanas 02–04** | Guía paso a paso con fórmulas calculadas de **Looker Studio**, ETL de **Power Query**, esquema estrella + medidas **DAX** + **RLS** + accesibilidad de **Power BI**, e insight + recomendación listos para presentar. |
| [`README.md`](README.md) | **Todas** | Este documento: explicación completa de cada hoja, cada fórmula, los KPIs exactos, cumplimiento Ley 1581 y respuestas de sustentación para las 4 semanas. |

---

## Cómo poner la BD en vivo en Google Sheets (2 opciones instantáneas)

### Opción A — Importación directa del `.xlsx` (30 segundos)
1. Abre [Google Sheets](https://sheets.google.com) y crea una hoja de cálculo en blanco.
2. Ve a **Archivo › Importar › Subir** y selecciona [`Riwi_Asistencia_BD.xlsx`](Riwi_Asistencia_BD.xlsx).
3. Elige **Reemplazar hoja de cálculo** y haz clic en **Importar datos**.
4. Verifica en **Archivo › Configuración** que la configuración regional sea **Colombia (`es_CO`)** y la zona horaria **`(GMT-05:00) Bogotá`**.
5. Google Sheets traducirá automáticamente todas las fórmulas OOXML al español y conservará las 6 hojas, validaciones desplegables, protección de `Catalogos` y el formato condicional de `KPIs`.

### Opción B — Generación 100% nativa + Google Form automático con Apps Script (Recomendada)
1. Abre una hoja en blanco en [sheets.new](https://sheets.new).
2. Ve a **Extensiones › Apps Script**.
3. Borra el código de plantilla, copia y pega todo el contenido de [`crear_en_google_sheets.gs`](crear_en_google_sheets.gs) y guarda (`Ctrl+S`).
4. Selecciona la función **`construirBaseDeDatosRiwi`** y haz clic en **Ejecutar** (autoriza permisos la primera vez).
   - Esto crea las 6 hojas exactas en español Colombia (`es_CO`) con las fórmulas exactas de la guía Riwi (`=BUSCARX`, `=TEXTO`, `=SI`, `=SUMA`, `=CONTAR.SI`, `=PROMEDIO.SI`, `=QUERY`).
5. Luego selecciona la función **`crearFormularioAsistencia`** y haz clic en **Ejecutar**:
   - Crea automáticamente el **Google Form «Registro de asistencia»** con los 5 campos (`CoderID`, `Sesión`, `Estado`, `Hora de llegada`, `Justificación`) y lo vincula directamente a la hoja de cálculo.
   - En el *Registro de ejecución* verás los enlaces para abrir y responder el formulario (registra 5 respuestas de prueba para completar el paso 3 de la guía).

---

## Cumplimiento de privacidad — Ley 1581 de 2012 (Colombia)

Todos los registros de este proyecto cumplen estrictamente la **Ley Estatutaria 1581 de 2012** (Protección de Datos Personales):
- **Datos 100% ficticios:** Los 30 coders (`C001`–`C030`) tienen nombres generados sintéticamente sin correspondencia con personas reales.
- **Minimización de datos:** No se almacenan números de cédula, teléfonos, correos personales ni direcciones físicas. Todo el cruce entre tablas se realiza exclusivamente mediante la clave interna seudonimizada **`CoderID`**.
- **Gobernanza y seguridad:** La hoja `Catalogos` está protegida para evitar alteración de listas maestras, y en Power BI se documenta **Seguridad a Nivel de Fila (RLS)** para que cada Team Leader acceda únicamente a los registros de su propio clan.

---

## Explicación detallada de hojas y fórmulas

### 1. `Riwi_Asistencia_BD.xlsx` (Semana 01 — Google Sheets)

| Hoja | Filas de datos | Estructura y propósito |
|---|---|---|
| **`Coders`** | 30 (`C001`–`C030`) | Tabla maestra de coders: `CoderID`, `Nombre ficticio`, `Clan` (10 en `Turing`, 10 en `Ritchie`, 10 en `Lovelace`), `Cohorte` (`Cohorte 4`), `Jornada` (`Mañana`/`Tarde`), `Ruta` (`Desarrollo Web`/`IA y Datos`), `Estado` (`Activo`). |
| **`Clanes`** | 3 | Catálogo de clanes y responsables: `Turing` (TL: Camila Restrepo, Mañana), `Ritchie` (TL: Andrés Mejía, Tarde), `Lovelace` (TL: Sofía Cardona, Mañana). |
| **`Sesiones`** | 12 (`S01`–`S12`) | Calendario de sesiones del `2026-09-02` al `2026-09-28` (4 lunes, 4 miércoles, 4 viernes) con `Jornada`, `HoraInicio` y `Tipo` (`Presencial`, `Taller`, `Review`). |
| **`Asistencias`** | 360 (`A001`–`A360`) | Tabla de hechos (30 coders × 12 sesiones) con valores congelados en columnas `A:H`, **validaciones de datos** en `CoderID` (`D2:D500`), `Estado` (`E2:E500`) y `HoraLlegada` (`F2:F500`), más **3 columnas calculadas vivas (`I:K`)**. |
| **`Catalogos`** | 4 estados, 2 jornadas, 2 rutas | Listas controladas para validación de datos. **Hoja protegida** contra edición accidental. |
| **`KPIs`** | Tablero ejecutivo | 6 tarjetas KPI, tabla de **Ausencias y % Asistencia por coder** (con formato condicional en rojo para `>= 3` ausencias), nota con fórmula `=QUERY(...)` nativa y **tabla resumen dinámica por Clan × Día de la semana**. |

#### Fórmulas clave implementadas y su equivalente exacto en Google Sheets (`es_CO`)

| Indicador / Columna | Fórmula en `.xlsx` (OOXML universal) | Fórmula nativa Google Sheets (`es_CO` en `.gs`) | Qué hace |
|---|---|---|---|
| `Asistencias!I2` (`Clan`) | `=INDEX(Coders!$C$2:$C$31,MATCH(D2,Coders!$A$2:$A$31,0))` | `=BUSCARX(D2;Coders!A:A;Coders!C:C)` | Trae el clan de cada coder automáticamente desde `Coders` usando `CoderID`. |
| `Asistencias!J2` (`DiaSemana`) | `=TEXT(B2,"dddd")` | `=TEXTO(B2;"dddd")` | Extrae el nombre del día de la semana a partir de la fecha serial. |
| `Asistencias!K2` (`EsAsistencia`) | `=IF(OR(E2="Presente",E2="Tarde"),1,0)` | `=SI(O(E2="Presente";E2="Tarde");1;0)` | Convierte asistencia efectiva (`Presente` o `Tarde`) en bandera binaria `1/0`. |
| `% Asistencia Global` | `=SUM(Asistencias!K2:K361)/COUNTA(Asistencias!A2:A361)` | `=SUMA(Asistencias!K:K)/CONTARA(Asistencias!A2:A)` | Proporción de registros con asistencia efectiva sobre el total. |
| `% Puntualidad Global` | `=COUNTIF(Asistencias!E2:E361,"Presente")/COUNTA(Asistencias!A2:A361)` | `=CONTAR.SI(Asistencias!E2:E;"Presente")/CONTARA(Asistencias!A2:A)` | Proporción de llegadas a tiempo (`Presente`) sobre el total. |
| `Min. Promedio Retraso` | `=AVERAGEIF(Asistencias!E2:E361,"Tarde",Asistencias!G2:G361)` | `=PROMEDIO.SI(Asistencias!E:E;"Tarde";Asistencias!G:G)` | Promedio de minutos tarde considerando únicamente los casos `Tarde`. |
| `Ausencias por coder` | `=COUNTIFS(Asistencias!$D$2:$D$361,A11,Asistencias!$E$2:$E$361,"Ausente")` | `=QUERY(Asistencias!A:K;"select D, count(A) where E = 'Ausente' group by D order by count(A) desc";1)` | Ranking de inasistencias por coder; formato condicional resalta `>= 3`. |
| `Clan × Día` | `=SUMPRODUCT((Asistencias!$I$2:$I$361=$A46)*(WEEKDAY(Asistencias!$B$2:$B$361,2)=1)*Asistencias!$K$2:$K$361)/SUMPRODUCT(...)` | `=SUMAPRODUCTO(...)` | Calcula el `% Asistencia` por clan y día de forma inmune al idioma regional. |

### 2. `Riwi_Seguimiento_Integral.xlsx` (Semana 03 — Excel)

| Hoja | Propósito y fórmulas clave |
|---|---|
| **`Maestra_Coders`** | Consolida los 30 coders cruzando asistencia (`Datos_Asistencias`), evaluaciones (`Datos_Evaluaciones`) e inglés (`Datos_Ingles`). Columna `H` = `% Asistencia`, Columna `K` = `Nota_Promedio`, Columna `N` = `Riesgo` con la fórmula exacta `=IF(OR(H2<0.8,K2<3),"Alto",IF(OR(H2<0.9,K2<3.5),"Medio","Bajo"))` + semáforo condicional (rojo/ámbar/verde). |
| **`Analisis_y_Correlacion`** | Contiene: (1) Matriz de coders por `Riesgo × Clan` (`COUNTIFS`), (2) `Nota Promedio` por rango de asistencia (`AVERAGEIFS`), (3) Correlación `=CORREL(Maestra_Coders!H2:H31,Maestra_Coders!K2:K31)` + `R²` + interpretación no causal, y (4) Tabla de **validación manual (*spot-check*)** de 3 coders (`C012`, `C004`, `C001`) verificando coincidencia exacta (`OK - Coincide`). |
| **`Datos_Asistencias` / `Datos_Evaluaciones` / `Datos_Ingles`** | Fuentes tabulares exactas que respaldan las fórmulas dinámicas del libro y coinciden 1 a 1 con `csv_exportados/`. |

---

## KPIs verificados del dataset simulado (Cohorte 4 — Septiembre 2026)

### Resumen global
- **Total de registros:** `360` (`30` coders × `12` sesiones)
- **Distribución de estados:** `265` Presente · `44` Tarde · `38` Ausente · `13` Excusa
- **`% Asistencia Global`:** **`85,83%`** (`309 / 360`)
- **`% Puntualidad Global`:** **`73,61%`** (`265 / 360`)
- **`Minutos promedio de retraso` (cuando `Tarde`):** **`15,68 min`**
- **`Coders con >= 3 ausencias` (Seguimiento prioritario):** **`6` coders** (`20,0%` de la cohorte)
- **`Nota promedio global` (90 evaluaciones):** **`3,72`** (escala 2,20 – 5,00)
- **`Correlación de Pearson (r)` (% Asistencia vs. Nota Promedio):** **`r = 0,5928`** (`R² = 35,14%`, asociación positiva moderada)
- **Distribución de nivel de inglés:** `A1`: 4 · `A2`: 10 · `B1`: 13 · `B2`: 3

### Desempeño por Clan

| Clan | TL | Jornada | % Asistencia | % Puntualidad | Llegadas Tarde | Ausencias | Nota Promedio | Riesgo Alto / Medio / Bajo |
|---|---|---|---:|---:|---:|---:|---:|:---:|
| **Turing** | Camila Restrepo | Mañana | **87,5%** | **79,2%** | 10 | 10 | 3,52 | 2 / 2 / 6 |
| **Ritchie** | Andrés Mejía | Tarde | **82,5%** | **65,8%** | **20** | **17** | 3,77 | **5** / 0 / 5 |
| **Lovelace** | Sofía Cardona | Mañana | **87,5%** | **75,8%** | 14 | 11 | **3,89** | 4 / 2 / 4 |
| **Total / Global** | — | — | **85,8%** | **73,6%** | **44** | **38** | **3,72** | **11 / 4 / 15** |

### Desempeño por Día de la semana

| Día | Registros | Asistencias | % Asistencia | Llegadas Tarde | Ausencias |
|---|---:|---:|---:|---:|---:|
| **Lunes** | 120 | 89 | **74,2%** | **23** | **28** |
| **Miércoles** | 120 | 112 | **93,3%** | 11 | 5 |
| **Viernes** | 120 | 108 | **90,0%** | 10 | 5 |

### Coders en alerta prioritaria (`>= 3` ausencias)

| CoderID | Nombre ficticio | Clan | Ausencias | % Asistencia | Nota Promedio | Riesgo |
|---|---|---|---:|---:|---:|---|
| **`C012`** | Sofía Benítez Arias | Ritchie | **4** | 66,7% | **2,51** | 🔴 Alto *(doble alerta)* |
| **`C015`** | Emiliano Torres Mejía | Ritchie | **4** | 66,7% | 3,67 | 🔴 Alto |
| **`C007`** | Mariana Delgado Ortiz | Turing | **3** | 66,7% | 3,10 | 🔴 Alto |
| **`C019`** | Jerónimo Bedoya Marín | Ritchie | **3** | 75,0% | 3,70 | 🔴 Alto |
| **`C024`** | Salomé Echavarría Duque | Lovelace | **3** | 75,0% | 3,51 | 🔴 Alto |
| **`C028`** | Juliana Agudelo Villa | Lovelace | **3** | 75,0% | 4,24 | 🔴 Alto |

---

## Respuestas preparadas para sustentación (Preguntas detonantes Semanas 01–04)

### Semana 01 — *¿Cuántos coders llegaron tarde esta semana y en qué clan? ¿Podemos responderlo en menos de un minuto?*
> **Respuesta con datos:** Sí, en menos de 10 segundos desde la hoja `KPIs`. En las 4 semanas se registraron **44 llegadas tarde** con un retraso promedio de **15,7 minutos**, concentradas principalmente en el clan **Ritchie (20 tardes, 45,5% del total)** frente a **Lovelace (14)** y **Turing (10)**. Gracias a las validaciones de datos y las columnas calculadas (`Clan`, `DiaSemana`, `EsAsistencia`), la tabla se actualiza automáticamente con cada respuesta del Google Form sin conteos manuales.

### Semana 02 — *Entre un dashboard saturado y uno claro, ¿con cuál decide un coordinador de Riwi en 10 segundos?*
> **Respuesta con datos:** Con uno claro diseñado en **patrón Z**: arriba las 4 tarjetas KPI (`85,8%` asistencia, `73,6%` puntualidad, `15,7 min` retraso, `38` ausencias), al centro barras ordenadas de menor a mayor que muestran al instante los dos cuellos de botella (**lunes: 74,2%** y **clan Ritchie: 82,5%**), y en la Página 2 («Coders en seguimiento») la lista exacta de los **6 coders con ≥ 3 ausencias**. Sin ruido visual, el coordinador sabe a quién llamar y qué día intervenir en menos de 10 segundos.

### Semana 03 — *Un coder con 85 % de asistencia, ¿está en riesgo? (Pista: la asistencia sola no basta.)*
> **Respuesta con datos:** **Sí puede estar en Riesgo Alto.** En `Maestra_Coders` lo comprobamos con dos casos reales: **`C004` (Santiago Morales Vega)** tiene **83,3% de asistencia** (solo 1 ausencia) pero una nota promedio de **2,48 (< 3,00)**, y **`C022` (Manuela Zapata Giraldo)** tiene **91,7% de asistencia** pero nota **2,78 (< 3,00)**. Aunque la correlación entre asistencia y nota es positiva moderada (**`r = 0,59`**), **correlación no implica causalidad** y mirar solo asistencia dejaría invisibles a coders que asisten pero están rezagados académicamente.

### Semana 04 — *¿Qué necesita ver un TL el lunes a las 8:00 para saber a qué coder llamar primero?*
> **Respuesta con datos:** Al abrir el tablero «Riwi Alerta Temprana» en Power BI con **RLS activo**, cada TL ve únicamente su clan (sin ruido de otros clanes), 3 tarjetas de contexto y una matriz ordenada por prioridad de semáforo (ícono + texto). Por ejemplo, el TL de **Ritchie** (Andrés Mejía) ve de primero a **`C012` Sofía Benítez Arias** (única coder con doble alerta crítica: **66,7% de asistencia, 4 ausencias y nota 2,51**), seguida de **`C015`** (4 ausencias) y **`C019`** (3 ausencias); mientras el TL de **Turing** ve inmediatamente a **`C004`** (riesgo académico) y **`C007`** (3 ausencias).
