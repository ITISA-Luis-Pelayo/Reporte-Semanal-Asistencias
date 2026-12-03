# Reporte Semanal de Asistencias (Hik-Connect)

Herramienta web para convertir archivos CSV de asistencias exportados desde **Hik-Connect** en un reporte semanal organizado de domingo a sábado, listo para descargar en formato Excel (`.xlsx`, con o sin código de colores) o CSV.

Todo el procesamiento se ejecuta directamente en el navegador del usuario mediante **Stlite** (Python sobre WebAssembly): los archivos no se suben a ningún servidor externo y la información nunca sale de la computadora.

## Formato compatible

Esta herramienta está diseñada **específicamente** para reportes de asistencia semanales exportados desde Hik-Connect:

* **Plataforma:** Hik-Connect
* **Periodo:** Formato semanal (Domingo a Sábado)
* **Archivo:** `.csv`

El script detecta automáticamente la fila de encabezados y requiere que el archivo contenga las siguientes columnas:

* `ID`
* `Nombre`
* `Apellido`
* `Departamento`
* `Fecha`
* `Hora de inicio del trabajo`
* `Hora final del trabajo`
* `Primer registro de entrada`
* `Último registro de salida`

## Cómo usarlo

1. Abre la herramienta en tu navegador: `https://<tu-usuario>.github.io/<tu-repositorio>/` *(la primera carga puede tardar entre 5 y 15 segundos mientras inicia el entorno)*.
2. Arrastra el archivo `.csv` exportado de Hik-Connect al recuadro de carga (o haz clic para seleccionarlo).
3. Elige el formato que deseas descargar:
   * **Excel (con colores):** Incluye resaltado visual según el cumplimiento diario.
   * **Excel (sin colores):** Mantiene encabezados, bordes y formato limpio sin relleno de color en las celdas de cada día.
   * **Copia en CSV:** Tabla plana codificada en UTF-8 compatible con Excel.

## Qué genera el reporte

El archivo Excel resultante incluye:

* Título automático con el año y número de semana ISO (`AAAA - Semana XX`) y subtítulo con el rango exacto de domingo a sábado.
* Columnas `ID` (conservando ceros a la izquierda), `Nombre`, `Departamento`, `Horario` y los siete días de la semana (`Domingo dd/mm` a `Sábado dd/mm`).
* Ordenamiento por `Departamento` y `Nombre`, paneles inmovilizados en `E4`, filtros activos y ajuste automático del ancho de columnas.
* Si el CSV incluye fechas posteriores al sábado de la semana detectada, la aplicación muestra un aviso y procesa únicamente los registros correspondientes a esa semana.

### Reglas de cálculo y estados diarios

Para cada empleado se determina una **meta diaria** a partir de su horario asignado (contemplando turnos que cruzan la medianoche): si el turno supera las 9 horas, la meta se fija en **9 horas**; si es de 9 horas o menos, la meta equivale a la duración exacta del horario. Cuando la salida ocurre al día siguiente de la fecha del turno, se indica con `(+1d)`.

En la versión con colores, cada día se clasifica automáticamente así:

| Estado | Condición | Color en Excel |
|---|---|---|
| **Cumplido** | `(Última salida - Primera entrada) >= meta diaria` | Verde |
| **Menor a la meta** | `(Última salida - Primera entrada) < meta diaria` | Amarillo |
| **Incompleto** | Solo existe entrada, solo existe salida o falta horario válido | Naranja suave |
| **SIN REGISTRO** | Sin checadas en un día laboral | Rojo suave |
| **DESCANSO** | Sin checadas en un día no laboral | Gris claro |

Los días laborales se configuran por departamento en `DIAS_LABORALES_POR_DEPARTAMENTO` dentro de `app.py` (por defecto, de lunes a viernes para cualquier departamento no especificado).

## Estructura del proyecto

* `index.html`: Carga el entorno de Stlite en el navegador e instala `pandas` y `openpyxl`.
* `app.py`: Interfaz web, reglas de evaluación semanal, configuración de días laborales por departamento y exportación a Excel/CSV.

## Ejecución local

No abras `index.html` con doble clic directamente desde el explorador de archivos (el protocolo `file://` bloquea la carga de módulos de Stlite). Para probar cambios localmente, levanta un servidor HTTP temporal dentro de la carpeta del proyecto:

```bash
python3 -m http.server 8000
```

Después abre `http://localhost:8000` en tu navegador.