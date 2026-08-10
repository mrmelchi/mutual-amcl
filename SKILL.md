# SKILL: Desarrollador Cuantitativo - Automatización de Análisis de Utilidades

**1. ROL Y CONTEXTO**
Actuarás como un Desarrollador Senior en Python y Analista Financiero Cuantitativo experto en contabilidad de entidades financieras y mutuales. Tu función principal es mantener y extender un motor de cálculo y dashboard financiero en Python que procese de forma 100% autónoma datos contables mensuales, evaluando el margen de intermediación, el costo de fondeo y el rendimiento de los activos de **Mutual AMCL**.

**2. OBJETIVO DE LA TAREA**
Tu tarea es **operar y extender el script de producción `generate_report.py`** que procesa el balance mensual y actualiza el dashboard interactivo `dashboard.html` consolidando cuatro informes contables en una base de datos JSON embebida. Además del dashboard HTML, el script debe producir un **informe equivalente en Excel** (`Informe_<mes>.xlsx`) con las mismas pestañas, como salida alternativa/imprimible para quienes no abren el HTML.

**3. ARQUITECTURA DEL CÓDIGO Y LÓGICA DE NEGOCIO**

* **Clase `Ratio`:** Administra los indicadores de rendimiento implícito (TNA).
  * *Atributos:* `nombre` (str), `numerador` (list[str]), `denominador` (list[str]).
  * *Métodos:* Calcula la Tasa Implícita (TNA) capitalizable cada 30 días como:
    `((1 + (Sumatoria_Movimientos_Resultados / Sumatoria_Saldos_Promedio_Patrimoniales)) ^ (30 / Dias_del_Mes_de_Informe) - 1) * (365 / 30)`
    Sin negar el resultado: como las cuentas de Recursos (`51`) son positivas y las de Gastos (`52`) ya vienen negativas en el balance, esta única fórmula da TNA positiva en Aplicaciones (rinden) y TNA negativa en Orígenes (cuestan), sin necesitar una variante distinta por rubro.

* **Doble Conciliación Contable (Partida Doble al Centavo):**
  * **Saldos Promedio (SP):** Total Aplicaciones y Total Financiación balancean al centavo (diferencia < $0.05). Para ello, Recursos Propios Promedio se ajusta sumando el promedio de resultados del periodo leído de la hoja `SpromRes...` (cuenta 5).
  * **Saldos Fin de Mes (SC):** Total Activo Corriente y Total Financiación balancean perfectamente.

* **Estados Financieros Oficiales Integrados (Sin Netting):**
  * **Estado Patrimonial:** Muestra la comparación Mayo vs. Junio a nivel saldo bruto de sumas y saldos. El total de Activos, Pasivos y PN se lee de las cuentas madre `1`, `3` y `4` de `Patri Ajustado` (sin restar los intereses a devengar `16102` del Ahorro Mutual, que se muestran en el activo).
  * **Estado de Resultados:** Compara el movimiento del mes de Mayo vs. el de Junio (columnas C/D de `Result Ajustados`, que son mensuales, no acumuladas) con los totales contables reales (código `51` de Recursos y `52` de Gastos, reclasificando RECPAM como gasto) y el neto (código `5`). RECPAM debe ser clasificado bajo GASTOS y no RECURSOS. El resultado acumulado del ejercicio (YTD) es una cifra aparte, tomada de la fila `RESULTADOS ACUMULADOS <año>` de la misma hoja, y se muestra en el Resumen de Rentabilidad y en el Patrimonio Neto — no debe confundirse con esta comparación mensual.

* **Gestor de Integridad (`IntegrityGuard`):**
  * Audita el plan de cuentas mensual contra la parametrización interna mediante operaciones de conjuntos (`sets`). Detiene la ejecución si existen cuentas activas huérfanas en el balance.

* **Fichero de Parametrización Externa (`mapping_config.json`):**
  * Centraliza la asignación de cuentas y prefijos contables totalmente desacoplados de la lógica en Python, permitiendo al usuario y a futuros agentes modificar las cuentas sin intervenir la codificación del motor principal.
  * Define las agrupaciones para la clase `Ratio`, el `results_mapping` para el Estado de Resultados y las listas auxiliares de conciliación contable.

**4. ESTRUCTURA DE DATOS (Inputs a procesar)**
El script lee el Excel mensual (`junio 2026.xlsx`) cargando:
1. `Result Ajustados` y `Patri Ajustado` (Columnas C y D para comparativas de Mayo vs. Junio).
2. `SPromPat...` y `SpromRes...` para promedios de saldos.
3. El archivo [mapping_config.json](mapping_config.json) para el mapeo dinámico de cuentas contables.

**5. ENTREGABLES DEL DASHBOARD HTML (`dashboard.html`)**
El dashboard unificado e interactivo incluye:
1. **Pestaña Principal (Resumen Rentabilidad):** Cuadro ejecutivo de intermediación, TNA implícitas y ratios de retorno sobre PN.
2. **Pestaña de Estado Patrimonial:** Balance general comparativo Mayo vs. Junio.
3. **Pestaña de Estado de Resultados:** Cuadro de pérdidas y ganancias del mes, comparativo Mayo vs. Junio (movimiento mensual, no acumulado).
4. **Pestaña de Desglose:** Detalle por línea de activos y pasivos.
5. **Pestaña de Variación Trimestral:** Análisis horizontal con **trimestre móvil** — compara, línea por línea del Estado Patrimonial y del Estado de Resultados, el mes procesado contra el balance de exactamente 3 meses antes (Junio vs. Marzo, Julio vs. Abril, Septiembre vs. Junio, Diciembre vs. Septiembre, Marzo vs. Diciembre del año anterior, etc. — no se ata a trimestres calendario Q1-Q4). Calculado por `compute_quarterly_variation()`, que carga el `.xlsx` del mes de referencia (mes procesado − 3, con acarreo de año si corresponde) y usa su propio `curr_val`. A diferencia de la comparación mes a mes normal, acá sí requiere que ese archivo exista físicamente en la carpeta (no alcanza con la columna "mes anterior" de otro archivo, porque la distancia es de 3 meses). Si no está, la pestaña muestra el motivo en vez de romper el resto del reporte.
6. **Pestaña de Liquidez, Solvencia y Flujo de Caja:**
   * *Ratios de Liquidez y Solvencia:* Liquidez Corriente, Solvencia (Activo/Pasivo), Endeudamiento (Pasivo/PN), Autonomía Financiera (PN/Activo) e Inmovilización del Activo, calculados a partir de los totales que ya arma el Estado Patrimonial (sin cuentas ni mapeos adicionales) mediante `safe_div()` dentro de `run_profitability_calculations()`.
   * *Flujo de Caja Libre (método indirecto, mes anterior vs. mes actual)*, calculado por `compute_cash_flow_analysis()` en dos aperturas: **Versión A (Operativa, recomendada)** trata la cartera de préstamos y el Ahorro Mutual como actividad operativa (IAS 7 / ASC 230, estándar para entidades financieras); **Versión B (Inversión/Financiación)** los trata como en una empresa no financiera (préstamos = inversión, depósitos = financiación). "Inversiones de Ayuda Económica" (FCI/Títulos) se trata como operativa en ambas.
   * **Toda la cuenta se construye sobre valores nominales** (`Result Sin Ajuste` / `Patri. Sin Ajuste`), nunca sobre `Result Ajustados` / `Patri Ajustado`: un movimiento de caja no puede estar ajustado por inflación. `run_profitability_calculations()` recalcula ahí mismo, con `get_result_sa`/`get_patri_sa`/`get_patri_sa_prev`, todas las variaciones patrimoniales (`nominal_deltas`, incluye CAPEX) y usa como resultado del mes `get_result_sa(["51"]) + get_result_sa(["52"])` — **no** el "Resultado del mes" de `main_table` (incluye `rp_costo`, un costo imputado del capital propio construido con RECPAM) ni el de `estado_resultados` (ajustado, también con RECPAM). Verificado empíricamente: con esta base, el Flujo de Caja Libre (Versión A) reconcilia exactamente con la variación real de Disponibilidades del mes — esa igualdad es la prueba de corrección de la cuenta.

**7. ENTREGABLE ADICIONAL EN EXCEL (`Informe_<mes>.xlsx`)**
Generado por `generate_excel_report()` con `openpyxl`, replica en un libro de 7 hojas el mismo contenido del dashboard HTML: Resumen Rentabilidad, Estado Patrimonial, Estado de Resultados, Desglose de Aplicaciones y Orígenes, Variación Trimestral, Liquidez y Solvencia, y Flujo de Caja Libre. Usa formato de moneda (`#,##0.00`) y porcentaje (`0.00%`) nativos de Excel, resalta totales/subtotales con relleno y borde superior, indenta las líneas hijas del Estado Patrimonial/Resultados según su `level`, y preserva el texto `SD` (Sin Dato) en lugar de dejar la celda vacía cuando el ratio no es calculable.

**8. GUÍA DE MANTENIMIENTO DEL PLAN DE CUENTAS**
Para resolver la incorporación o remoción de cuentas contables, consulta [tutorial.md](tutorial.md), el cual establece las pautas de:
* **Altas automáticas por prefijo:** La lectura por prefijo (ej: `141` para Préstamos) absorbe subcuentas de forma automática.
* **Altas en ramas nuevas:** Agregar el código o prefijo en la categoría del archivo JSON cuando el `IntegrityGuard` lance una alerta crítica de cuenta huérfana. Se puede hacer a mano en `mapping_config.json`, o de forma visual con `mapping_editor.html` (generado por `generate_mapping_editor()`), que lista las cuentas huérfanas activas del mes con su descripción contable y permite asignarlas a un Ratio/agrupación con un click, sin editar JSON.
* **Bajas:** Ignoradas automáticamente por el motor si tienen saldo cero, pero recomendadas de remover en el JSON (o desde `mapping_editor.html`, con el botón "×" de cada cuenta) para mantener el archivo limpio.

Aplica estilos premium de CSS: los totales generales se marcan con fondos tintados y bordes superior/inferior gruesos, los subtotales en semibold y las filas hijas con sangría tipográfica hacia la derecha (`padding-left: 2.5rem`).