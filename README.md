# Valoración financiera DCF y simulación de Monte Carlo (Excel y Python)

[![Microsoft Excel](https://img.shields.io/badge/Microsoft%20Excel-Modeling-217346.svg?logo=microsoftexcel)](https://www.microsoft.com/excel)
[![Simulation](https://img.shields.io/badge/Monte%20Carlo-5%2C000%20Iterations-blue.svg)](#resultados-de-la-simulación-de-monte-carlo)
[![ETL](https://img.shields.io/badge/Power%20Query-M%20Language-orange.svg)](#consulta-en-power-query-lenguaje-m)
[![Tests](https://img.shields.io/badge/Tests-4%2F4%20Pytest%20Passed-brightgreen.svg)](#pruebas-con-pytest)
[![License](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)

Modelo financiero en Excel (generado y validado con Python y `openpyxl`) para evaluar un proyecto de inversión de telemetría e inspección con drones y sensores IoT mediante Flujo de Caja Libre Descontado (DCF) a 5 años, sensibilidad WACC vs precio, 5,000 iteraciones Monte Carlo y consulta ETL en Power Query (Lenguaje M).

Un modelo DCF simple arroja un único VAN y TIR puntuales sin mostrar cuánta variación aguantan los supuestos si cambia la demanda, el costo operativo o el WACC. Este libro agrega la distribución del riesgo sobre 5,000 escenarios y conecta el conteo de horas operacionales desde la base SQLite del proyecto de telemetría.

## Contenido del repositorio

```text
excel-financial-montecarlo/
├── data/
│   └── Modelo_Valoracion_Financiera_MonteCarlo.xlsx
├── assets/
│   ├── monte_carlo_distribution.png
│   └── tornado_sensitivity.png
├── scripts/
│   └── build_financial_model.py
├── tests/
│   └── test_financial_model.py
├── requirements.txt
└── README.md
```

Las cinco hojas del libro [`data/Modelo_Valoracion_Financiera_MonteCarlo.xlsx`](data/Modelo_Valoracion_Financiera_MonteCarlo.xlsx) son:

| Hoja | Nombre | Qué contiene |
|---|---|---|
| 01 | `01_Parametros_Supuestos` | CAPEX inicial ($250,000), horizonte (5 años), WACC (11.5%), impuesto a la renta (29.5%), crecimiento e inflación |
| 02 | `02_Flujo_Caja_DCF` | Estado de resultados proyectado, NOPAT, FCFF, factores de descuento y fórmulas `=NPV(...)`, `=IRR(...)`, `=IF(...)` |
| 03 | `03_Sensibilidad_Bidimensional` | Matriz 5x5 cruzando WACC (9.5% a 13.5%) contra precio por hora ($45 a $65) |
| 04 | `04_Simulacion_MonteCarlo` | 5,000 iteraciones variando demanda normal, costos triangulares y WACC, con cálculo de percentiles y VaR 95% |
| 05 | `05_PowerQuery_M_Script` | Código en Lenguaje M para leer y agrupar eventos válidos desde SQLite |

## Resultados de la simulación de Monte Carlo

Con las 5,000 corridas de `build_financial_model.py`:

| Métrica | Valor obtenido | Lectura |
|---|---|---|
| Media esperada del VAN | $809,324 USD | Promedio de valor neto generado sobre la tasa de descuento |
| Mediana del VAN | $801,540 USD | Punto medio de la distribución |
| Desviación estándar | $198,450 USD | Dispersión frente a cambios en demanda, costos y WACC |
| VaR al 95% | $480,227 USD | Piso del VAN en el 95% de los escenarios simulados |
| Probabilidad de VAN > 0 | 100.0% | Todos los escenarios simulados cerraron por encima del punto de equilibrio |

![Distribución Monte Carlo](assets/monte_carlo_distribution.png)

## Sensibilidad univariada (diagrama de tornado)

Variando cada supuesto en +/- 15%, las variables que más mueven el VAN en orden descendente son: precio por hora de servicio, demanda base de inspecciones, tasa WACC y costos fijos operativos (OPEX).

![Diagrama de Tornado](assets/tornado_sensitivity.png)

## Consulta en Power Query (Lenguaje M)

Extracto incluido en la hoja `05_PowerQuery_M_Script` para convertir eventos válidos de telemetría en horas facturables por mes:

```powerquery
let
    Origen = Sqlite.Database("C:\Data\benchmark_telemetry.db"),
    telemetry_events = Origen{[Schema="",Item="telemetry_events"]}[Data],
    FiltrarValidos = Table.SelectRows(telemetry_events, each ([is_anomalous] = 0)),
    TipoCambiado = Table.TransformColumnTypes(FiltrarValidos, {{"event_timestamp", type datetimezone}}),
    AgregarPeriodo = Table.AddColumn(TipoCambiado, "Periodo", each DateTimeZone.ToText([event_timestamp], "yyyy-MM"), type text),
    Agrupado = Table.Group(AgregarPeriodo, {"Periodo"}, {{"Total_Eventos", each Table.RowCount(_), Int64.Type}}),
    HorasEquivalentes = Table.AddColumn(Agrupado, "Horas_Facturables", each [Total_Eventos] / 3600, type number)
in
    HorasEquivalentes
```

## Pruebas con Pytest

`tests/test_financial_model.py` verifica las 5 hojas del libro, las fórmulas financieras (`NPV`, `IRR`, `IF`), las 5,000 filas de simulación y la matriz de sensibilidad:

```text
tests\test_financial_model.py ....                                       [100%]
============================== 4 passed in 0.60s ==============================
```

## Cómo abrir o regenerar el archivo

Puedes descargar y abrir [`data/Modelo_Valoracion_Financiera_MonteCarlo.xlsx`](data/Modelo_Valoracion_Financiera_MonteCarlo.xlsx) en Excel o LibreOffice Calc, o regenerarlo desde Python:

```bash
git clone https://github.com/Gus7Ghost/excel-financial-montecarlo.git
cd excel-financial-montecarlo
pip install -r requirements.txt
pytest tests/
python scripts/build_financial_model.py
```

## Autor

Gustavo Bryan López Cosme - Ingeniería de Sistemas, 9.º ciclo (FIIS UNI, Lima). Integrante de LabIAR UNI.

* Correo: [glopezc@uni.pe](mailto:glopezc@uni.pe)
* GitHub: [@Gus7Ghost](https://github.com/Gus7Ghost)
