# Documentación técnica

> Prototipo académico con datos ficticios. Para instalarlo y ejecutarlo, consulta
> el [README](../README.md). Para el dashboard, consulta la
> [guía de Power BI](../powerbi/GUIA_DASHBOARD.md).

## 1. Flujo del programa

| Módulo | Función |
|---|---|
| `config.py` | Define rutas, columnas, valores permitidos y cambios de estado |
| `excel_io.py` | Crea la plantilla, lee archivos y escribe de forma segura |
| `cleaning.py` | Limpia textos, códigos, estados y fechas |
| `rules.py` | Decide el resultado de cada fila, **sin escribir en la base** |
| `database.py` | Guarda cada importación en una transacción |
| `metrics.py` | Calcula estados e indicadores en la fecha de corte |
| `reporting.py` | Crea reportes de Excel, CSV y valores para comprobar DAX |
| `drafts.py` | Crea los borradores, sin conectarse a internet |
| `cli.py` | Ejecuta los comandos y devuelve su código de salida |

Separar las reglas de la base de datos permite probarlas con ejemplos pequeños.

## 2. Funciones principales

### Lectura y limpieza
- `_read_sheet` conserva el número de fila de Excel, aunque haya filas vacías. Así
  es posible encontrar cada error en el archivo original.
- `clean_date` acepta fechas reales de Excel, `aaaa-mm-dd` y `dd/mm/aaaa`. Cada
  formato de texto se define de forma explícita y **pandas no tiene que
  adivinarlo**.
- `clean_row` guarda en `format_errors` las columnas con fechas inválidas. Así se
  puede distinguir una fecha inválida de una celda vacía.
- `safe_replace` escribe en un archivo temporal y reemplaza el anterior cuando el
  nuevo está completo.
- `write_table` guarda como texto los datos que parecen fórmulas, por ejemplo
  `=1+1`.

### Reglas
1. `_check_repeated_codes` compara los códigos del archivo y los de la base.
   Identifica filas ya guardadas, conflictos y copias idénticas.
2. `evaluate_findings` valida los hallazgos y los datos de sus auditorías.
3. `evaluate_updates` ordena las actualizaciones de cada hallazgo y aplica
   `check_transition` una por una.

Si se rechaza una actualización, también se rechazan las posteriores de ese
hallazgo en el archivo (`PREVIOUS_REJECTED`), porque **faltaría un paso**. Si no
tiene una fecha válida, no se sabe cuándo ocurrió. Por seguridad, se rechazan
todas las actualizaciones nuevas de ese hallazgo en el archivo.

Las filas ya guardadas se identifican antes de revisar los cambios de estado. Por
eso, importar el mismo archivo otra vez no agrega ni cambia hallazgos o
actualizaciones. Cada importación sí queda registrada.

| Código | Motivo |
|---|---|
| `MISSING_VALUE` | Falta un dato obligatorio |
| `INVALID_FORMAT` | La fecha es inválida o el código usa `INIT-`, reservado por el programa |
| `UNKNOWN_CODE` | El valor no está en el catálogo o en la lista |
| `FUTURE_DATE` | La fecha es posterior a la fecha de corte |
| `DUE_BEFORE_AUDIT` | La fecha compromiso es anterior a la auditoría |
| `AUDIT_CONFLICT` | Una misma auditoría tiene datos diferentes |
| `CONFLICTING_CODE` | Un mismo código tiene datos diferentes |
| `FINDING_NOT_AVAILABLE` | El hallazgo no existe o fue rechazado |
| `OUT_OF_ORDER` | La fecha es anterior al último cambio |
| `INVALID_TRANSITION` | El cambio de estado no está permitido |
| `MISSING_EVIDENCE` | Falta la referencia de evidencia para verificar |
| `MISSING_COMMENT` | Falta el comentario para cerrar o devolver |
| `SAME_PERSON` | El responsable intentó verificar su propia acción |
| `PREVIOUS_REJECTED` | Se rechazó una actualización anterior |
| `DUPLICATE` | La fila es una copia idéntica. Es un aviso, no un error |

Una fila puede tener varios motivos, pero **solo un resultado**. Son reglas
académicas. En una empresa, Calidad debe definirlas o aprobarlas.

### Base de datos
- `transaction` usa `BEGIN IMMEDIATE`, que impide que otro proceso escriba entre la
  revisión y el guardado. Si algo falla, `ROLLBACK` cancela toda la importación.
- `load_saved_data` lee los datos guardados y el último estado de cada hallazgo.
- `import_rows` revisa y guarda el archivo completo en una transacción.
- Los valores se envían con `?` o parámetros con nombre, no se unen al texto SQL.
  Esto evita la inyección SQL.

Si los datos se guardan, pero no se puede escribir `rejected_rows.xlsx`, el
programa devuelve 1 y lo explica. Al importar el archivo otra vez con la misma
fecha de corte y los mismos catálogos, se crea el reporte sin duplicar datos.

### Indicadores
- `load_findings` ignora las auditorías y los eventos posteriores a la fecha de
  corte. También calcula el estado de cada hallazgo en esa fecha.
- `calculate_kpis` calcula los indicadores de todos los hallazgos o de un grupo.
  Sin datos, las tasas son `None`, no 0 %.
- `build_backlog` crea una fila por cada hallazgo pendiente al final de cada
  domingo. Si se cierra ese domingo, ya no cuenta como pendiente.

### Borradores
- `create_drafts` genera todos los archivos en una carpeta nueva y después
  reemplaza la anterior. Así elimina los borradores de personas que ya no tienen
  hallazgos urgentes.
- Solo reemplaza carpetas con una marca creada por el programa. No sigue enlaces
  hacia otras carpetas. Si el reemplazo falla, conserva la versión anterior. En el
  caso poco probable de que también falle su recuperación, la versión anterior
  permanece en una carpeta con `_old` en el nombre.
- `check_email` solo acepta direcciones sencillas y rechaza saltos de línea, que
  podrían agregar destinatarios ocultos.
- `escape` muestra el contenido escrito por los usuarios como texto, no como HTML.
- `X-Unsent: 1` pide al programa de correo que abra el archivo como borrador.
  **Falta comprobarlo en Outlook.**

## 3. Modelo de datos

```mermaid
erDiagram
    areas ||--o{ audits : tiene
    audits ||--o{ findings : genera
    categories ||--o{ findings : clasifica
    people ||--o{ findings : "es responsable"
    findings ||--|{ finding_events : "tiene historial"
    people |o--o{ finding_events : registra
    imports ||--o{ findings : guarda
    imports ||--o{ finding_events : guarda
    imports ||--o{ import_issues : registra
```

- **El estado no se guarda en `findings`.** Es el último evento hasta la fecha de
  corte. Esto evita contradicciones y permite calcular estados anteriores.
- **El área se guarda en `audits`**, no en cada hallazgo.
- `STRICT` revisa los tipos de datos. `CHECK`, `UNIQUE` y las claves foráneas
  evitan valores inválidos, códigos repetidos y relaciones incorrectas.
- En SQLite, `PRAGMA foreign_keys = ON` se debe ejecutar **en cada conexión**.
- Los triggers impiden cambiar o borrar hallazgos y eventos. `recursive_triggers`
  activa esa protección también con `INSERT OR REPLACE`. Evitan errores
  accidentales, pero **no hacen que la base sea inalterable**.

**Error encontrado con una prueba:** SQLite 3.43 acepta `2026-02-30` si solo se
usa `date(x)`. El esquema usa `date(x, '+0 days')`, que recalcula la fecha como
`2026-03-02`. Como ya no coincide con el valor original, se rechaza.

`sql/kpis.sql` calcula los indicadores con CTE y funciones de ventana.
`sql/analysis.sql` incluye seis consultas. Una usa una CTE recursiva para contar
los pendientes de cada semana.

## 4. Conciliación

`leídas = insertadas + ya cargadas + duplicadas + rechazadas`

| Datos de demostración | Leídas | Insertadas | Ya cargadas | Duplicadas | Rechazadas |
|---|---:|---:|---:|---:|---:|
| Hallazgos, primera importación | 169 | 159 | 0 | 1 | 9 |
| Actualizaciones, primera importación | 448 | 433 | 0 | 1 | 14 |
| Hallazgos, segunda importación | 169 | 0 | 160 | 0 | 9 |
| Actualizaciones, segunda importación | 448 | 0 | 434 | 0 | 14 |

En la segunda importación, las copias también cuentan como ya cargadas. Python
calcula los conteos y SQLite comprueba los totales con `CHECK`. Si hay un error
técnico, no se guarda ningún registro de la importación.

`data/reference/injected_errors.csv` tiene 23 registros. Uno es un hallazgo con
dos versiones rechazadas, otro es una actualización con dos versiones rechazadas y
dos son duplicados informativos. Por eso, hay **23 filas rechazadas y 2
duplicadas**. El programa no lee este archivo; solo lo usan las pruebas.

## 5. Indicadores

Las definiciones están en el [README](../README.md#kpi-definitions).

**Ejemplo de cumplimiento:** vencen 10 hallazgos. Seis se cierran a tiempo, dos
se cierran tarde y dos siguen pendientes.
- Correcto: 6 / 10 = **60 %**
- Contando solo los cerrados: 6 / 8 = **75 %**, porque oculta los dos pendientes

En los datos de demostración, la diferencia es de **69.0 % a 81.3 %**.

Los días para cerrar solo incluyen hallazgos cerrados, por lo que se muestran
junto con la antigüedad de los pendientes. Los pendientes semanales no se suman:
un mismo hallazgo puede aparecer en varias semanas.

## 6. Pruebas

| Archivo | Qué comprueba |
|---|---|
| `test_excel_and_cleaning.py` | Fechas, catálogos, plantilla, lectura y datos de demostración |
| `test_rules_and_database.py` | Los 16 cambios de estado posibles, reglas, conflictos, rollback y triggers |
| `test_metrics_and_reports.py` | Cálculos a mano, fechas anteriores, pandas frente a SQL, Excel y CSV |
| `test_drafts.py` | Destinatarios, adjuntos, HTML, reemplazo de carpetas y bloqueo de red |

Las **121 pruebas** usan archivos y bases temporales. Los datos de demostración
solo se leen. Además, se hicieron estas comprobaciones por separado:

| Fecha | Comprobación | Resultado |
|---|---|---|
| 2026-11-30 | Listas revisadas en Excel, incluida la fila 900 | Correcto |
| 2026-11-30 | Filtros activos y colores del reporte en Excel | Correcto |
| 2026-11-30 | JSON del proyecto con los esquemas de Microsoft | Correcto |
| 2026-11-30 | Modelo con `TmdlSerializer`: 9 tablas, 13 relaciones y 15 medidas | Estructura válida |
| 2026-11-30 | Columnas de los 9 CSV comparadas con el modelo | Coinciden |
| 2026-11-30 | `check_dax.ps1` con Power BI cerrado | Muestra un error claro y devuelve 1 |
| **Pendiente** | Abrir y actualizar el proyecto en Power BI Desktop | Sin probar |
| **Pendiente** | Comparar los 84 valores de DAX y Python | Sin probar |
| **Pendiente** | Crear y revisar las dos páginas del dashboard | Sin hacer |
| **Pendiente** | Abrir un borrador en Outlook clásico | Sin probar |

La validación de la estructura **no ejecuta las consultas ni las medidas**. El
comportamiento de los borradores en Outlook nuevo tampoco se ha probado.

## 7. Decisiones y límites

| Decisión | Motivo | En una versión empresarial |
|---|---|---|
| SQLite | Funciona sin servidor ni contraseñas | Base central con usuarios y permisos |
| Excel para capturar datos | Es una herramienta conocida | Formulario con inicio de sesión |
| Borradores, no envíos | Una persona revisa los datos y destinatarios | Envío aprobado y registrado |
| Fecha compromiso fija | Evita ocultar retrasos | Ampliaciones aprobadas sin borrar la fecha original |
| Sin correcciones | Protege el historial | Correcciones con motivo y aprobación |

Consulta las demás limitaciones en el [README](../README.md#known-limitations).
La carga por responsable sirve para repartir apoyo, **no para evaluar a las
personas**.
