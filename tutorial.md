# Manual de Operación y Mantenimiento: Mutual AMCL Dashboard

Este manual describe el funcionamiento, uso y procedimiento de actualización del sistema de análisis financiero y generación de reportes de **Mutual AMCL**.

---

## 1. Propósito y Flujo del Programa

El sistema está diseñado para leer el balance de sumas y saldos mensual (libro diario consolidado en Excel) y transformarlo de forma automática en un dashboard web interactivo y premium (`dashboard.html`).

El script principal (`generate_report.py`) realiza las siguientes tareas de manera secuencial:
1. **Carga del Excel Mensual:** Lee la planilla de entrada (por ejemplo, `junio 2026.xlsx`) con las pestañas de saldos y sumas ajustadas (`Result Ajustados` y `Patri Ajustado`), además de las planillas de saldos promedio (`SPromPat...` y `SpromRes...`).
2. **Carga de Parámetros (`mapping_config.json`):** Carga de manera dinámica el archivo de mapeo con todas las cuentas parametrizadas por rubro.
3. **Auditoría de Integridad Contable (`IntegrityGuard`):** Analiza el plan de cuentas activo en el mes y comprueba que el 100% de las cuentas con saldo tengan un rubro asignado. Si detecta alguna cuenta activa huérfana, detiene la ejecución inmediatamente para evitar descuadres silenciosos.
4. **Cálculo de Ratios de Intermediación:** Calcula las tasas anualizadas (TNA %) de rendimiento (colocaciones) y costo de fondeo (orígenes) utilizando la metodología financiera establecida.
5. **Generación de Reportes Comparativos:** Compila las columnas comparativas del Estado Patrimonial (saldos de fin de mes) y el Estado de Resultados (movimiento del mes) comparando el mes actual contra el mes anterior; el resultado acumulado del ejercicio (YTD) se toma aparte de la fila `RESULTADOS ACUMULADOS <año>` y se muestra en el Resumen de Rentabilidad.
6. **Análisis de Variación Horizontal Trimestral:** Compara el cierre del trimestre del mes procesado contra el cierre del mes anterior al inicio de ese trimestre (ej. Junio vs. Marzo para el Q2), con variación absoluta y % por cada línea del Estado Patrimonial y del Estado de Resultados. Reutiliza el propio `.xlsx` del primer mes del trimestre (ver sección 5 más abajo) — no requiere un archivo aparte.
7. **Ratios de Liquidez y Solvencia:** Calcula Liquidez Corriente, Solvencia, Endeudamiento, Autonomía Financiera e Inmovilización del Activo a partir de los totales del Estado Patrimonial (sin cuentas adicionales).
8. **Flujo de Caja Libre:** Calcula el flujo de caja por método indirecto (mes anterior vs. mes actual) en dos aperturas — Operativa e Inversión/Financiación (ver sección 7 más abajo).
9. **Actualización del Dashboard:** Escribe un archivo `utilidades_data.json` y lo embebe directamente dentro del archivo `dashboard.html` para actualizar los datos.
10. **Persistencia Histórica:** Añade la foto del mes actual a la base de datos de ratios acumulados (`historical_ratios.csv`).
11. **Informe en Excel (`Informe_<mes>.xlsx`):** Genera un libro de Excel formateado con las mismas 7 pestañas del dashboard (Resumen Rentabilidad, Estado Patrimonial, Estado de Resultados, Desglose de Aplicaciones y Orígenes, Variación Trimestral, Liquidez y Solvencia, y Flujo de Caja Libre), como salida imprimible/offline equivalente al `dashboard.html`.
12. **Editor Visual de Mapeo (`mapping_editor.html`):** Regenera un editor visual de `mapping_config.json` con las cuentas activas y sus descripciones del mes, para dar de alta o de baja cuentas sin editar el JSON a mano (ver sección 4 más abajo).

---

## 2. Guía Paso a Paso para el Operador (Proceso Mensual)

Esto es lo único que hay que saber para cerrar un mes. Los detalles técnicos de cada paso están en las secciones 1, 3 y 4 más abajo, por si hace falta profundizar.

### Requisitos previos (una sola vez)
El script está escrito en Python 3 y solo requiere la biblioteca estándar de Python y `openpyxl`. Si no está instalada:
```bash
pip install openpyxl
```

### Paso 1 — Ubicar el Excel mensual
1. Conseguir de contabilidad el balance de sumas y saldos del mes (el mismo tipo de archivo que `junio 2026.xlsx`, con las hojas `Result Ajustados`, `Patri Ajustado`, `Result Sin Ajuste`, `Patri. Sin Ajuste`, `SPromPat...` y `SpromRes...`).
2. Guardarlo en esta misma carpeta, con el nombre en minúsculas `<mes> <año>.xlsx` (ej. `julio 2026.xlsx`), siguiendo la convención de los meses anteriores.
3. **Cerrar el archivo si está abierto en Excel** — si queda abierto, el script no puede sobrescribir `Informe_<mes>.xlsx` (avisa con un `[WARNING]` en la terminal, pero no aborta el resto del proceso).

### Paso 2 — Ejecutar el script
```bash
python generate_report.py "julio 2026.xlsx"
```
Si el mes tiene una cantidad de días distinta de 30, agregar `--dias`, porque afecta el cálculo de la TNA anualizada:
```bash
python generate_report.py "julio 2026.xlsx" --dias 31
```

Referencia rápida de días por mes:

| Mes | Días | Mes | Días |
|---|---|---|---|
| Enero | 31 | Julio | 31 |
| Febrero | 28 (29 bisiesto) | Agosto | 31 |
| Marzo | 31 | Septiembre | 30 |
| Abril | 30 | Octubre | 31 |
| Mayo | 31 | Noviembre | 30 |
| Junio | 30 | Diciembre | 31 |

*Si se omite el nombre del archivo, el script usa por defecto `junio 2026.xlsx` — conviene acostumbrarse a pasarlo siempre explícito para no procesar el mes equivocado por error.*

### Paso 3 — Leer la salida de la terminal
* **Éxito:** termina con `[INTEGRITY AUDIT] Éxito: ...` y `Proceso finalizado con éxito para '<archivo>'!`. Se puede pasar al Paso 4.
* **Error `CRITICAL ALERT: cuentas huérfanas activas no parametrizadas`:** el script se detuvo antes de calcular nada, para no generar un informe con datos incompletos. Hay que darle un rubro a esas cuentas nuevas — ver la sección 4 más abajo (**Escenario B**), usando `mapping_editor.html` (que ya existe de la corrida anterior). Una vez agregadas, se vuelve a correr el mismo comando del Paso 2.

### Paso 4 — Qué hacer con cada archivo generado

| Archivo | Para qué sirve | Acción del operador |
|---|---|---|
| `dashboard.html` | Vista interactiva del mes (5 pestañas + selector de meses históricos) | Abrir en el navegador para analizar el mes |
| `Informe_<mes>.xlsx` | Mismo contenido que el dashboard, en Excel | Enviar por mail / imprimir / archivar |
| `historical_ratios.csv` | Serie histórica de los ratios principales, mes a mes | Se actualiza solo; abrir solo si se quiere ver la evolución |
| `mapping_editor.html` | Editor visual de `mapping_config.json` | Abrir **solo** si hubo cuenta huérfana o si hay que ajustar algún ratio |
| `utilidades_data.json` | Datos crudos embebidos en el dashboard | Uso interno, no hace falta abrirlo |

### Paso 5 — Verificación antes de dar el mes por cerrado
1. Confirmar que no apareció ningún `CRITICAL ALERT` en la terminal.
2. Abrir `dashboard.html`, pestaña **Estado Patrimonial**, y chequear que `TOTAL ACTIVO` sea igual a `TOTAL PASIVO + PATRIMONIO NETO` (deben coincidir al centavo).
3. Confirmar que `Informe_<mes>.xlsx` haya cambiado su fecha de modificación (si el archivo estaba abierto en el Paso 1 y no se cerró a tiempo, puede haber quedado con los datos del mes anterior).

---

## 3. Estructura de Configuración (`mapping_config.json`)

El archivo de configuración [mapping_config.json](mapping_config.json) desacopla la lógica del código Python de la parametrización de cuentas. Contiene las siguientes llaves principales:

1. **`ratios`:** Lista de indicadores de rendimiento. Cada elemento contiene:
   * `"name"`: El nombre comercial del rubro (ej. `"Prestamos"`).
   * `"numerador"`: Los códigos de cuentas de ingresos/egresos del cuadro de resultados (hoja de resultados nominales).
   * `"denominador"`: Los prefijos o códigos de cuentas patrimoniales para promediar saldos (hoja de saldos promedios).
2. **`results_mapping`:** Mapeo de cuentas para las líneas del **Estado de Resultados** (movimiento mensual, no acumulado):
   * Agrupa los códigos contables de recursos y gastos específicos (ej. `"tasas"`, `"personal"`, `"administracion"`).
3. **`detailed_subaccts` / `r5_accts` / `r6_accts` / ... / `manual_rubros_cuentas`:** Listas auxiliares de cuentas para conciliación contable de regularizadoras, capital, reservas y diferencias de RECPAM, que son consumidas por el `IntegrityGuard` para validar que ninguna cuenta quede excluida del balance.

---

## 4. ¿Cómo proceder ante Cambios en el Plan de Cuentas?

### Escenario A: Altas de nuevas cuentas dentro de ramas existentes
Si el equipo contable crea nuevas subcuentas dentro de rubros ya existentes (por ejemplo, un nuevo tipo de préstamo bajo el código `"1310205"`, o un nuevo tipo de plazo de Ahorro Mutual bajo el código `"3110203"`):
* **No se requiere ninguna acción.** 
* Dado que el sistema utiliza búsqueda por prefijo (ej. `"13102"` o `"31102"`), el motor de cálculo identificará y acumulará la nueva subcuenta contable de manera automática dentro de la rama madre.

---

### Escenario B: Altas de cuentas en ramas totalmente nuevas (Cuenta Huérfana Detectada)
Si se crea una cuenta contable en una rama totalmente diferente que no coincide con ninguno de los prefijos asignados en la configuración, el script **abortará su ejecución** mostrando una alerta crítica en la terminal:

```bash
CRITICAL ALERT: Se han detectado 1 cuentas huérfanas activas no parametrizadas:
  - Cuenta Huérfana: 5210202599
El reporte se interrumpirá para evitar inconsistencias en el cálculo de ratios.
```

**Forma recomendada (sin editar JSON a mano):** abrí `mapping_editor.html` (se regenera en cada corrida de `generate_report.py`, aunque haya fallado por cuenta huérfana no importa — usa el `mapping_config.json` ya guardado en disco). Arriba de todo aparece un panel que lista cada cuenta huérfana activa del mes con su descripción contable, un desplegable con todos los Ratios/agrupaciones/listas auxiliares posibles como destino, y un botón "Agregar". Al confirmar, la cuenta se suma a esa lista y desaparece del panel de huérfanas. Al terminar, click en "💾 Guardar mapping_config.json" (en Chrome/Edge sobreescribe el archivo directamente con un diálogo de guardado; en otros navegadores descarga el archivo y hay que reemplazarlo a mano en la carpeta del proyecto). El mismo editor también sirve para ver o reordenar cualquier ratio existente sin tocar el JSON.

**Forma manual (editando el JSON):**
1. Abre [mapping_config.json](mapping_config.json).
2. Determina a qué categoría pertenece el código contable detectado:
   * **Si es un ratio de rendimiento o costo (TNA):** Busca el rubro correspondiente dentro de la lista `"ratios"` y añade el código o su prefijo al `"numerador"` (si es ingreso/gasto) o `"denominador"` (si es saldo promedio patrimonial).
   * **Si es un concepto del Estado de Resultados:** Agrégalo en la categoría respectiva dentro del objeto `"results_mapping"` (ej: `"administracion"`, `"personal"`, etc.).
   * **Si es un gasto general administrativo u otra cuenta de balance:** Añade el código al final de la lista `"manual_rubros_cuentas"`.
3. Guarda el archivo JSON y vuelve a ejecutar el mismo comando del Paso 2 (sección 2), ej.:
   ```bash
   python generate_report.py "julio 2026.xlsx" --dias 31
   ```
En ambos casos, el `IntegrityGuard` validará que la cuenta ya esté parametrizada y permitirá la compilación exitosa del reporte.

---

### Escenario C: Eliminación o Inactivación de cuentas contables
Si una cuenta contable deja de usarse o se elimina en los libros diarios contables:
* **No rompe el programa.**
* Si una cuenta parametrizada en el JSON no aparece en las planillas mensuales o tiene valor cero, el sistema la cargará con valor `0.0` y no generará ningún error.
* *Recomendación:* Opcionalmente, para mantener el archivo de configuración limpio, puedes buscar el código contable inactivo en [mapping_config.json](mapping_config.json) y borrarlo de la lista en la que se encuentra.

---

## 5. Análisis de Variación Horizontal Trimestral

Pestaña **Variación Trimestral** del dashboard (y hoja homónima en `Informe_<mes>.xlsx`): compara, línea por línea del Estado Patrimonial y del Estado de Resultados, el cierre del trimestre del mes procesado contra el cierre del mes anterior al inicio de ese trimestre — con variación absoluta ($) y porcentual (%), coloreada en verde/rojo según el signo.

### Cómo arma la comparación
El trimestre calendario se determina a partir del mes procesado (Q1: Enero-Marzo, Q2: Abril-Junio, Q3: Julio-Septiembre, Q4: Octubre-Diciembre). El punto de partida es el mes **anterior** al inicio de ese trimestre — por ejemplo, para `junio 2026.xlsx` (Q2), la referencia es **Marzo 2026**.

**No hace falta un archivo aparte para esa referencia.** El sistema va a buscar el `.xlsx` del **primer mes del trimestre** (para Q2, `abril 2026.xlsx`) y usa la columna "mes anterior" que ya trae guardada adentro (Marzo). Por eso es importante conservar en la carpeta los `.xlsx` de los meses ya procesados, con el nombre `<mes> <año>.xlsx` tal cual se pide en el Paso 1 — si ese archivo no está, la pestaña muestra un aviso indicando cuál falta, en vez de romper el resto del reporte.

*Caso especial:* si el mes que se está procesando es justo el primer mes del trimestre (ej. `abril 2026.xlsx`), no hace falta buscar ningún archivo aparte — el propio archivo ya trae Marzo en su columna "mes anterior".

### Qué significa cada estado en esta pestaña
* **Estado Patrimonial:** son saldos de fin de mes (foto), así que comparar fin de Marzo contra fin de Junio es una variación trimestral genuina.
* **Estado de Resultados:** son movimientos de un solo mes (no acumulados), así que esta pestaña compara **el mes de Marzo contra el mes de Junio**, **no la suma del trimestre** (Abril+Mayo+Junio). El dashboard y el Excel lo aclaran en el subtítulo de la tabla para no confundirlo con un acumulado trimestral real.

---

## 6. Ratios de Liquidez y Solvencia

Pestaña **Liquidez y Solvencia** del dashboard (y hoja homónima en `Informe_<mes>.xlsx`): mide la salud patrimonial de la mutual, complementando los ratios de rentabilidad (TNA) que ya cubre la Pestaña Principal. Se calculan enteramente a partir de los totales que ya arma el Estado Patrimonial — no requieren cuentas ni parametrización adicional en `mapping_config.json`.

| Ratio | Fórmula | Cómo leerlo |
|---|---|---|
| Liquidez Corriente | Activo Corriente / Pasivo Corriente | Mayor a 1 = puede afrontar sus compromisos de corto plazo con activos líquidos. |
| Solvencia | Total Activo / Total Pasivo | Cuánto respaldan los activos totales a las deudas totales; mayor es más solvente. |
| Endeudamiento | Total Pasivo / Patrimonio Neto | Veces que el pasivo excede al patrimonio propio; cuanto menor, menos apalancada. |
| Autonomía Financiera | Patrimonio Neto / Total Activo | Proporción del activo financiada con recursos propios; cuanto mayor, más autónoma. |
| Inmovilización del Activo | Activo No Corriente / Total Activo | Proporción del activo atada a bienes de uso e inversiones de largo plazo; cuanto menor, más líquida la estructura. |

Cada ratio se muestra para el mes anterior y el mes actual, para ver si la mutual mejoró o empeoró su posición de un mes al otro.

---

## 7. Flujo de Caja Libre (Método Indirecto)

Misma pestaña del dashboard ("Liquidez, Solvencia y Flujo de Caja") y hoja `Flujo de Caja Libre` en `Informe_<mes>.xlsx`. No existe un Estado de Flujo de Efectivo con movimientos de caja reales en el balance mensual, así que se estima por **método indirecto**: partiendo del Resultado del Mes, se suman las partidas no monetarias (Amortizaciones) y se ajusta por la variación de cuentas patrimoniales entre el mes anterior y el actual.

**Toda la cuenta se calcula sobre valores nominales** (`Result Sin Ajuste` / `Patri. Sin Ajuste`), no sobre las cifras ajustadas por inflación (`Result Ajustados` / `Patri Ajustado`) que usan el resto de las pestañas. Un movimiento de caja no puede estar "ajustado por inflación" — eso no existe en la realidad de la caja. Ver la nota al final de esta sección: la primera versión de esta cuenta mezclaba ambas bases y el Flujo de Caja Libre no cerraba contra la variación real de Disponibilidades.

### Por qué hay dos versiones
La cartera de préstamos (Créditos por Préstamos) y los depósitos de los socios (Ahorro Mutual) se pueden clasificar de dos maneras distintas, y la elección cambia el resultado:

* **Versión A — Actividad Operativa (recomendada):** tratamiento estándar contable (IAS 7 / ASC 230) para entidades financieras — otorgar préstamos y captar ahorro **es** el negocio principal de la mutual, no una inversión ni un financiamiento externo.
* **Versión B — Inversión y Financiación:** trata los préstamos como si fueran cuentas por cobrar de una empresa no financiera (Inversión) y el Ahorro Mutual como deuda externa (Financiación). Aísla un "flujo operativo puro" (comisiones, gastos, tasas, sin el efecto de la cartera), pero una mutual que crece su cartera de préstamos muestra Flujo de Caja Libre muy negativo con este criterio, aunque sea perfectamente sana.

"Inversiones de Ayuda Económica" (FCI/Títulos) se trata como actividad operativa en **ambas** versiones — es la misma intermediación financiera que genera la renta de las Aplicaciones, no un bien de uso ni una inversión de largo plazo.

### Cómo leer el resultado
* **Resultado del Mes (nominal, Recursos 51 + Gastos 52):** el resultado puro del ledger nominal — no es la misma cifra que "Resultado del mes" del Resumen de Rentabilidad (que incluye un costo imputado del capital propio) ni la de Estado de Resultados (ajustada, incluye RECPAM). Es intencional: ninguna de esas dos sirve de punto de partida para un flujo de caja.
* **FLUJO DE CAJA OPERATIVO:** efectivo generado (o consumido) por el negocio del mes, antes de CAPEX.
* **CAPEX real:** inversión en Bienes de Uso, Inversiones a Largo Plazo y Activos Intangibles (variación neta + amortización del período, para aproximar la inversión bruta).
* **FLUJO DE CAJA LIBRE:** lo que queda después del CAPEX — el número clave de esta pestaña. En la Versión A (Operativa), debería quedar muy cerca de la variación real de Disponibilidades del mes (ver más abajo).
* En la Versión B, además se muestra (a título informativo, fuera del cálculo de Flujo de Caja Libre) el **Flujo de Financiación**: cuánto aportaron los depósitos y el endeudamiento externo (Deudas Financieras, Pases y Cauciones, Fideicomisos) ese mes.

### Por qué toda la cuenta usa valores nominales, y no solo el CAPEX
Bienes de Uso, Inversiones a Largo Plazo, Activos Intangibles — y también el propio Capital (Recursos Propios) — son partidas **no monetarias**: bajo ajuste por inflación se revalúan cada mes para mantener su valor real, y esa revaluación queda dentro de `Patri Ajustado`/`Result Ajustados` (vía RECPAM). Pero esa revaluación **no es un movimiento de caja** — su contrapartida es un incremento directo del Patrimonio Neto, no un egreso ni un ingreso — así que contarla en cualquier parte del flujo de caja infla o distorsiona el resultado sin que haya pasado nada real con la plata.

Se detectó primero en el CAPEX: la variación *ajustada* de Bienes de Uso de un mes de prueba parecía una inversión importante, pero la *nominal* resultó igual a la amortización del mes — CAPEX real ≈ $0, no hubo compras nuevas. Al corregir eso, seguía sin cerrar contra la variación real de caja; el resto venía de usar como punto de partida un "Resultado del Mes" que también arrastraba ajuste por inflación (RECPAM y el costo imputado del capital propio). La versión final usa el resultado nominal puro del ledger (`Result Sin Ajuste`, cuentas 51+52) y **todas** las variaciones patrimoniales sobre `Patri. Sin Ajuste`.

**Verificación:** con esta base, el Flujo de Caja Libre (Versión A) debe dar un número **exactamente igual** a la variación real de Disponibilidades en Pesos del mes. Esa igualdad no es casualidad: es la prueba de que la cuenta cierra correctamente contra la caja real, que es el objetivo de todo el ejercicio. Si no coinciden al centavo, hay algún componente todavía calculado sobre datos ajustados.
