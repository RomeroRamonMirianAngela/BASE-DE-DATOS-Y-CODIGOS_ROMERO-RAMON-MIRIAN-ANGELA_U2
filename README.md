# Estructura de financiamiento, costo de fondeo y rentabilidad de la banca peruana, 2017-2025

**Finanzas I (055D) | Unidad II | Tema N.º 60 | Periodo 2026-II**  
**Universidad Nacional del Centro del Perú | Facultad de Economía**

| Campo | Detalle |
|---|---|
| Autora | Mirian Angela Romero Ramón |
| Código de matrícula | `2024200523C` |
| Tema | Estructura de financiamiento y costo de capital en el sistema bancario peruano |
| Docente | Dr. Ciro Iván Machacuay Meza |
| Periodo de estudio | Enero de 2017 a diciembre de 2025 (108 meses) |
| Parámetros fijos | `FECHA_INICIO = 2017-01-01`; `FECHA_CORTE = 2025-12-31` |
| Ventana auxiliar de la SBS | Enero-diciembre de 2016, solo para el costo móvil de 12 meses |
| Fecha de extracción documentada | 26 de noviembre de 2026; consultar `log_ejecucion.txt` |
| Repositorio | https://github.com/RomeroRamonMirianAngela/BASE-DE-DATOS-Y-CODIGOS_ROMERO-RAMON-MIRIAN-ANGELA_U2 |

## 1. Objetivo y alcance

Se construye un panel banco-mes de entidades de banca múltiple del Perú a partir de los reportes públicos de la SBS y las series BCRPData. El análisis examina la asociación entre los montos de las fuentes de financiamiento (depósitos, adeudados, deuda subordinada y patrimonio efectivo), las tasas pasivas de mercado y el costo de fondeo. Como resultado complementario se estudia la asociación entre ese costo y el ROE.

Se trata de un diseño observacional. Los coeficientes se interpretan como **asociaciones**, no como efectos causales. El costo de fondeo es un indicador contable construido para el estudio, no el WACC.

## 2. Fuentes oficiales y vías de extracción

| Vía | Institución | Datos | Página o endpoint |
|---|---|---|---|
| 1. API REST | BCRP | `PN07816NM` (TIPMN, moneda nacional) | https://estadisticas.bcrp.gob.pe/estadisticas/series/api/PN07816NM/csv/2017-1/2025-12/esp |
| 1. API REST | BCRP | `PN07836NM` (TIPMEX, moneda extranjera) | https://estadisticas.bcrp.gob.pe/estadisticas/series/api/PN07836NM/csv/2017-1/2025-12/esp |
| 2. Scraping y descarga programática | SBS | Reportes mensuales B-2201, B-2310, B-2342, B-2370, B-2390, B-2401 y B-2402 | https://www.sbs.gob.pe/app/stats_net/stats/EstadisticaSistemaFinancieroResultados.aspx |

El script 01 descarga los dos CSV originales de la API sin alterar sus bytes. El script 02 identifica enlaces Excel oficiales y descarga los XLS/XLSX de la SBS, respetando una pausa mínima y verificando el acceso permitido. Se planifican 7 reportes por 120 meses (2016-2025), es decir, **840 reportes SBS esperados**, más **2 CSV BCRP**. El número realmente disponible debe comprobarse en el inventario de archivos y en el log; los archivos `_demo` deben distinguirse de los originales completos.

La fecha normalizada permite unir la serie BCRP mensual con los registros bancarios SBS. Ambas fuentes intervienen en resultados del artículo y en las figuras de costo de fondeo y tasas pasivas.

## 3. Estructura de la carpeta N.º 3

```text
BASE-DE-DATOS-Y-CODIGOS_ROMERO-RAMON-MIRIAN-ANGELA_U2/
|-- codigo/
|   |-- 01_extraccion_api.py
|   |-- 02_scraping_web.py
|   |-- 03_limpieza_datos.py
|   `-- 04_analisis.py
|-- datos_crudos/                 # archivos oficiales originales; XLS, XLSX y CSV
|-- datos_procesados/
|   `-- datos_procesados_2024200523C.csv
|-- salidas/                      # tablas CSV/TEX y figuras PNG/PDF
|-- README.md
|-- diccionario_variables.md
|-- incidencias_fuente.md
|-- requirements.txt
|-- .env.example
|-- .gitignore
`-- log_ejecucion.txt
```

El proyecto conserva los archivos descargados tal como se obtuvieron de las fuentes. Los Excel SBS no deben sustituirse por un CSV presentado como si hubiera sido descargado sin transformación. La consigna menciona literalmente `datos_crudos_2024200523C.csv`; esta convención requiere una conciliacion formal con la presencia de originales XLS/XLSX. Si se crea un CSV consolidado auxiliar, debe declararse expresamente como **derivado**, conservando por separado los originales.

## 4. Instalación y ejecución

### 4.1. Crear el entorno

Se documenta Python 3.14; las versiones exactas de los paquetes deben tomarse directamente de `requirements.txt` y verificarse en la laptop de reproducción.

```bash
python -m venv .venv
```

Activación en Git Bash (Windows): `source .venv/Scripts/activate`  
Activación en PowerShell (Windows): `.\.venv\Scripts\Activate.ps1`  
Activación en Linux/macOS: `source .venv/bin/activate`

```bash
python -m pip install -r requirements.txt
python -m pip check
python -m compileall -q codigo
```

La compilación valida la sintaxis; no demuestra por si sola la disponibilidad de fuentes ni la correcta estimación de los modelos.

### 4.2. Descarga y reconstrucción completa

Desde la raíz del proyecto:

```bash
python codigo/01_extraccion_api.py --modo completo
python codigo/02_scraping_web.py --modo completo
python codigo/03_limpieza_datos.py
python codigo/04_analisis.py --verificar-sha
```

**Importante:** `01_extraccion_api.py` usa `completo` por defecto; `02_scraping_web.py` usa `demo` por defecto. Se indican explícitamente los modos completos para evitar ambigüedades.

El modo demo (solo para explicar las vías de extracción) se invoca con:

```bash
python codigo/01_extraccion_api.py --modo demo
python codigo/02_scraping_web.py --modo demo
```

No se recomienda repetir la extracción completa solamente para comprobar una correccion documental. Los datos oficiales pueden revisarse posteriormente y cambiar los contenidos descargados. Los originales ya almacenados no se sobrescriben silenciosamente si difieren.

### 4.3. Repetir solamente el análisis

Cuando el CSV procesado ya está disponible:

```bash
python codigo/04_analisis.py --verificar-sha
```

Este script lee la base procesada sin editarla. Comprueba su SHA-256 con `--verificar-sha` y, por seguridad, genera sus 10 tablas y 9 figuras en `salidas_revision/`, sin sobrescribir la carpeta publicada `salidas/`. Tambien agrega un registro al `log_ejecucion.txt`.

Solo tras verificar los resultados y aprobar la actualizacion de todas las referencias del articulo y dashboard puede reemplazarse la carpeta original. Para regenerar directamente la carpeta oficial (con autorizacion), usar:

```bash
python codigo/04_analisis.py --verificar-sha --salidas-dir salidas --sobrescribir-salidas
```

**Cambio sustantivo:** la prueba de robustez "Sin 2020-2021" elimina estos anos *antes* de calcular diferencias consecutivas; utiliza 78 observaciones. La asociacion de adeudados (H2) permanece robusta en 2 de 3 especificaciones comparables, en lugar de 3 de 3. El estimador principal sigue usando 124 observaciones de 16 bancos.

## 5. Funciones de los cuatro scripts

| Script | Entrada | Salida |
|---|---|---|
| `01_extraccion_api.py` | Codigos de serie BCRP y período | Dos CSV crudos BCRP |
| `02_scraping_web.py` | Paginas de SBS, reportes, meses | Excel XLS/XLSX crudos SBS |
| `03_limpieza_datos.py` | Originales SBS+BCRP | Base oficial, base maestra, incidencias y auditorias |
| `04_analisis.py` | Exclusivamente base oficial procesada | Diez tablas CSV y TEX; nueve figuras PNG y PDF |

El diccionario distingue las **13 columnas base** (incluyen identificadores, variables extraidas e indicadores construidos) de **12 variables derivadas adicionales** para los modelos. No es correcto afirmar que las primeras 13 columnas sean todas descargadas sin transformación.

## 6. Base procesada y huella SHA-256

| Indicador declarado | Valor |
|---|---|
| Archivo | `datos_procesados/datos_procesados_2024200523C.csv` |
| Observaciones banco-mes | 1 718 |
| Bancos en base oficial | 19 |
| Meses en el período | 108 |
| Columnas | 25 |
| SHA-256 del archivo oficial | `7b3c188a51051d43782c146589e61611fdc773f4be9b9302849eea824800513b` |

Las cifras corresponden a la version declarada en el diccionario. No deben confundirse con la muestra de estimación, que aplica criterios adicionales de seleccion.

PowerShell:

```powershell
(Get-FileHash "datos_procesados/datos_procesados_2024200523C.csv" -Algorithm SHA256).Hash
```

Git Bash, Linux o macOS:

```bash
sha256sum datos_procesados/datos_procesados_2024200523C.csv
```

El valor obtenido debe coincidir con el mostrado arriba. Un hash coincidente verifica identidad de bytes, pero no es prueba suficiente de validez económica.

## 7. Modelos econométricos

**Modelo principal:** panel anual con observaciones de diciembre en primeras diferencias y errores agrupados por banco. La muestra declarada comprende 124 observaciones de 16 bancos entre 2018 y 2025. Los regresores son los cambios en `ln(1+depositos)`, `ln(1+adeudados)`, `ln(1+deuda_subordinada)`, `ln(1+patrimonio_efectivo)` y en los promedios de 12 meses de TIPMN y TIPMEX.

**Especificaciones de contraste:** panel mensual con efectos fijos de banco y errores Driscoll-Kraay (12 rezagos); panel anual en niveles con efectos fijos de banco.

**Modelo complementario:** ROE anual en funcion del costo de fondeo, participacion de deuda subordinada, capitalización, tamano y promedio de TIPMN, con efectos fijos por banco.

**Diagnósticos:** contrastes de seleccion de modelos, VIF, heterocedasticidad, dependencia serial y transversal, normalidad residual, y variantes de robustez. No rechazar una hipótesis nula no equivale a confirmar ausencia de problemas econométricos.

El costo de fondeo utiliza una ventana móvil de doce meses, por lo cuál las observaciones mensuales presentan solapamiento. Usar diciembre como punto anual limita el solapamiento entre ventanas sucesivas.

## 8. Tablas y figuras del análisis

| Archivo base | Contenido | Tabla declarada en el artículo actualizado |
|---|---|---|
| `tabla1_descriptivos` | Estadísticos descriptivos | 4 |
| `tabla2_estructura_bancos` | Estructura del fondeo por banco | 5 |
| `tabla3_construccion_muestra` | Seleccion de las muestras | 3 |
| `tabla4_seleccion_modelo` | Seleccion de especificación | 6 |
| `tabla5_modelos_costo_fondeo` | Tres modelos de costo | 7 |
| `tabla6_pruebas_diagnostico` | Diagnósticos | 9 |
| `tabla7_robustez` | Pruebas de robustez | 10 |
| `tabla8_efectos_economicos` | Efectos economicos | 11 |
| `tabla9_modelo_roe` | Rentabilidad | 8 |
| `tabla10_contraste_hipotesis` | Hipotesis H1-H6 | 12 |

Cada tabla se guarda en `.csv` y `.tex`.

| Archivo base | Contenido |
|---|---|
| `figura1_composicion_fondeo` | Composicion del fondeo |
| `figura2_costo_y_tasas` | Costo y tasas pasivas BCRP |
| `figura3_costo_por_banco` | Distribucion bancaria |
| `figura4_mapa_calor_banco_anio` | Matriz banco-anio |
| `figura5_correlaciones` | Correlaciones |
| `figura6_regresion_parcial` | Regresiones parciales |
| `figura7_comparacion_modelos` | Comparacion de especificaciones |
| `figura8_costo_y_roe` | Relacion de costo y ROE |
| `figura9_diagnostico_residuos` | Diagnóstico residual |

Cada figura se guarda en `.png` y `.pdf`. La correspondencia con la numeracion del manuscrito debe comprobarse contra la version definitiva del artículo, antes de publicar correcciones de resultados.

## 9. Dependencias, trazabilidad y observaciones

- `requirements.txt`: dependencia y version exacta para reproducir el entorno. No se anaden bibliotecas que no use el código.
- `.env.example`: plantilla sin contrasenas ni tokens privados.
- `log_ejecucion.txt`: evidencias de fechas, consultas HTTP y tareas de procesamiento, cuando los scripts se ejecutan.
- `incidencias_fuente.md`: incidencias y limitaciones de la disponibilidad de fuente.
- `diccionario_variables.md`: definicion, unidad, frecuencia, fuente y URL de cada variable.

En el proceso de lectura, algunos guiones SBS se interpretan como cero bajo una regla documentada cuando corresponde; las celdas vacias no se imputan libremente. El ROE tiene valores faltantes y observaciones extremas que requieren cautela interpretativa.

## 10. Advertencias y estado de validación

1. El costo de fondeo es una medida contable basada en gastos y saldos, no el WACC ni una tasa contractual de cada banco.
2. `patrimonio_efectivo` es capital regulatorio SBS; `capitalizacion = 100 * patrimonio_efectivo / fondeo_total` no equivale al ratio de capital global SBS.
3. No se atribuyen efectos causales a los coeficientes observacionales.
4. Una nueva descarga puede diferir de los archivos de referencia si las fuentes oficiales publican revisiones.
5. La compatibilidad integral de Python, las dependencias y las cuatro etapas debe comprobarse en una copia limpia del proyecto.
6. **Control documental pendiente:** un PDF antiguo del artículo disponible durante la revisión presenta 1 702 observaciones / 18 bancos y una especificación principal distinta. Es imprescindible identificar cuál es el PDF definitivo antes de declarar coherencia entre artículo, dashboard y repositorio.

**Repositorio:** https://github.com/RomeroRamonMirianAngela/BASE-DE-DATOS-Y-CODIGOS_ROMERO-RAMON-MIRIAN-ANGELA_U2
