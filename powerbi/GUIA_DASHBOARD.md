# Guía para crear el dashboard

> **Estado:** el modelo ya incluye 9 tablas, 13 relaciones y 15 medidas. Su
> estructura se validó con las bibliotecas de Power BI. **Falta abrirlo en Power BI
> Desktop, actualizar los datos, comprobar las medidas DAX y crear las gráficas.**

Los nombres de los menús pueden cambiar según el idioma y la versión de Power BI.

## 1. Abrir y actualizar

1. Desde la carpeta del proyecto, crea los datos con la fecha de la demo:

   ```powershell
   .\.venv\Scripts\python.exe -m audit_tracker import data\input\demo_findings.xlsx --as-of 2026-11-30
   .\.venv\Scripts\python.exe -m audit_tracker report --as-of 2026-11-30
   ```

   La importación devuelve el código **2** porque los datos incluyen errores a
   propósito. Si ya los habías importado, no se duplican.
2. Abre `powerbi\QualityAudit.pbip`. Si Power BI no lo permite, busca la opción de
   **proyectos de Power BI (.pbip)** en **Archivo > Opciones y configuración >
   Opciones > Características de vista previa**. Si aparece, actívala y reinicia.
   Si aun así no abre, guarda el mensaje de error y no cambies los archivos.
3. Ve a **Inicio > Transformar datos > Editar parámetros**. En `DataFolder`,
   escribe la ruta completa de tu carpeta `data\output\powerbi`, sin `\` al final.
4. Aplica los cambios y selecciona **Actualizar**. Si Power BI pregunta por el
   nivel de privacidad de los archivos locales, elige **Organizativo**.
5. Guarda con **Ctrl+S**.

## 2. Comprobar las medidas DAX

Con el archivo abierto y los datos actualizados, ejecuta:

```powershell
powershell.exe -NoProfile -File .\scripts\check_dax.ps1
```

El script compara 12 medidas en 7 casos (**84 valores**) con los resultados de
Python. Debe terminar con `Differences: 0`. Si hay otros archivos de Power BI
abiertos, ciérralos antes. Si PowerShell bloquea el script, no cambies la
configuración de seguridad: compara los valores con la tabla de la sección 5.

## 3. Crear la página «Resumen»

La página ya existe y está vacía. Primero agrega una tarjeta con `Cutoff Label` y
un cuadro de texto que diga **Datos ficticios**.

| Elemento | Configuración |
|---|---|
| 4 segmentaciones | `DimArea[area_name]`, `DimCategory[category_name]`, `DimPriority[priority_name]` y `DimOwner[owner_name]` |
| 4 tarjetas | `Pending Findings`, `Overdue Findings`, `Overdue Rate` y `On-Time Rate` |
| Líneas: **Pendientes al final de cada semana** | Eje X: `DimDate[date]`; eje Y: `Weekly Backlog`. Elige la fecha, sin jerarquía |
| Barras: **Vencidos por área** | `DimArea[area_name]` y `Overdue Findings`, de mayor a menor |
| Columnas: **Pendientes por antigüedad (días)** | `DimAgeGroup[age_group]` y `Pending Findings`, por `age_group` ascendente. Si aparece una categoría vacía, quítala con el filtro del elemento visual |

```text
+--------------------------------------------------------------+
| Título y fecha de corte        [Área][Categ.][Prior.][Resp.] |
+---------------+---------------+---------------+--------------+
| Pendientes    | Vencidos      | % vencidos    | Cumplimiento |
+---------------+---------------+---------------+--------------+
| Pendientes al final de cada semana                           |
+------------------------------+-------------------------------+
| Vencidos por área            | Pendientes por antigüedad     |
+------------------------------+-------------------------------+
```

## 4. Crear la página «Seguimiento»

1. Copia la tarjeta de la fecha y las cuatro segmentaciones. Cuando Power BI
   pregunte, elige **sincronizar** las segmentaciones entre las páginas.
2. Crea una **tabla** con `FactFindings[due_date]`, `finding_code`, `situation`,
   `days_overdue` y `status`, además del responsable, el área y la prioridad de las
   dimensiones, y `description`. En cada fecha, elige el valor sin jerarquía.
3. En **Filtros de este objeto visual**, agrega `is_pending` y selecciona `1`.
   Ordena por `due_date` ascendente y desactiva los totales. Si Power BI suma
   `days_overdue`, elige **No resumir**.
4. Crea barras con `DimOwner[owner_name]`, `Pending Findings` y
   `Overdue Findings`, con el título **Carga por responsable**. Agrega esta nota:
   *Sirve para repartir apoyo, no para evaluar a las personas*.

### Diseño
- Usa un color de énfasis y grises para lo demás. La columna `situation` identifica
  los hallazgos vencidos con texto, no solo con color.
- Inicia los ejes de barras y columnas en cero. Usa títulos claros y agrega texto
  alternativo.
- **No agregues un filtro de fecha:** las tarjetas muestran la situación en la
  fecha de corte. Combinar esa fecha con un periodo confundiría los resultados.

## 5. Comprobar el dashboard

Estos valores son de los datos de demostración, con corte al **2026-11-30**.

| Filtros | Pendientes | Vencidos | Cumplimiento | Último domingo\* |
|---|---:|---:|---:|---:|
| Ninguno | 31 | 22 | 69.0 % | 34 |
| Maquinado | 9 | 9 | 48.6 % | 10 |
| Prioridad alta | 3 | 1 | 73.5 % | 5 |
| Maquinado + Calibración de equipos | 4 | 4 | 17.6 % | 5 |
| Laboratorio + Sofia Demo | 3 | 2 | 79.3 % | 3 |
| Electrónica + Capacitación + Marta Demo | 0 | 0 | 0.0 % | **0** |
| Electrónica + Ana Demo (sin hallazgos) | 0 | 0 | **en blanco** | 0 |

\* Pendientes al 29 de noviembre en la gráfica semanal. Las tarjetas muestran el
30 de noviembre, por eso los valores pueden ser diferentes.

En la sexta fila, **0.0 %** significa que el hallazgo con plazo cumplido no se
cerró a tiempo. En la última, el valor **en blanco** significa que no hay datos.
Las segmentaciones pueden ocultar algunas combinaciones; `check_dax.ps1` también
las comprueba.

- [ ] `check_dax.ps1` muestra `Differences: 0`.
- [ ] Las tarjetas coinciden con la tabla al usar cada filtro disponible.
- [ ] La gráfica semanal muestra un punto por domingo y termina el 29 de noviembre.
- [ ] Las antigüedades aparecen en orden: 0-7, 8-30, 31-60 y 60+.
- [ ] La tabla muestra 31 pendientes cuando no hay filtros.

## 6. Guardar y compartir

1. Guarda el PBIP.
2. Guarda una captura de cada página en `docs/images/` como `resumen.png` y
   `seguimiento.png`. No muestres rutas, tu nombre de usuario ni otras ventanas.
3. **Antes de subir el proyecto, vuelve a poner esta ruta de ejemplo en
   `DataFolder`, aplica el cambio y guarda:**
   `C:\path\to\quality-audit-tracker\data\output\powerbi`. Aunque la actualización
   falle, no necesitas volver a cargar los datos para subir el archivo.
4. Antes de publicar, busca datos personales en todos los archivos guardados por
   Power BI. Git no incluye `cache.abf` ni `localSettings.json`.
5. Cuando termines las comprobaciones, actualiza el estado al inicio de esta guía y
   en el README.

## 7. Qué debes poder explicar

- **`On-Time Rate`:** el denominador incluye todos los hallazgos con plazo cumplido.
  Contar solo los cerrados mostraría **81.3 % en lugar de 69.0 %**, porque ocultaría
  los pendientes vencidos.
- **`Weekly Backlog`:** busca el último domingo visible y cuenta los pendientes de
  ese día. No suma semanas, porque un mismo hallazgo puede aparecer en varias. Este
  tipo de medida se llama **semiaditiva**. Busca la fecha en `DimDate`, no en la
  tabla de hechos. Así devuelve **0** si un filtro no tiene pendientes ese domingo,
  en lugar del valor de una semana anterior.
- **Cero o en blanco:** los conteos usan `+ 0` para mostrar cero. Las tasas usan
  `DIVIDE`, que devuelve un valor en blanco si no hay datos para calcularlas.
- **`KEEPFILTERS`:** agrega una condición y conserva los filtros del usuario.
- **`USERELATIONSHIP`:** un hallazgo tiene tres fechas, pero solo puede haber una
  relación activa con `DimDate`: la fecha de auditoría. Esta función activa otra
  relación, como la fecha de cierre, dentro de una medida.
- **Modelo estrella:** las dimensiones de área, categoría, responsable, prioridad
  y fecha filtran las dos tablas de hechos. Las tablas de hechos no se relacionan
  entre sí porque tienen distinto nivel de detalle.
- **Hallazgo de la demo:** desde octubre, ninguno de los 14 hallazgos de calibración
  en Maquinado con plazo cumplido se cerró a tiempo. Antes fueron 3 de 3, pero son
  **muy pocos para demostrar una tendencia**. Además, el cambio se agregó a propósito
  y los datos no explican la causa. Con datos reales, habría que investigarla con el
  área.
