"""Generates the Spanish user manual of XLRisk in two formats from one source:

    docs/XLRisk_Manual_ES.xlsx   (Excel workbook, with a runnable example model)
    docs/manual-es.md            (the same text for GitHub)

Usage:  python docs/build_manual.py      (needs openpyxl)
"""
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.drawing.image import Image as XLImage

import illustrations

VERSION = "1.4.0"
REPO = "https://github.com/Fjgl96/XLRisk"
RELEASE = f"{REPO}/raw/master/XLRisk.xlam"
# Checks of the self tests of this version (the number XLRiskSelfTests reports)
SELFTESTS = "247"
HERE = Path(__file__).resolve().parent

# ---------------------------------------------------------------------------
# Content (single source for the workbook and the Markdown file)
# ---------------------------------------------------------------------------

INTRO = [
    "XLRisk es un complemento gratuito y de código abierto para hacer simulación Monte Carlo en Excel.",
    "Convierte un modelo determinístico (un solo escenario) en uno probabilístico: los supuestos inciertos "
    "pasan a ser distribuciones, Excel recalcula el modelo miles de veces y el resultado deja de ser un "
    "número para convertirse en un rango con su probabilidad.",
    "Ejemplo: en vez de \"la utilidad será S/ 30,000\", el modelo dice \"la utilidad esperada es S/ 28,850 "
    "y hay 35% de probabilidad de pérdida\".",
    f"Este manual corresponde a la versión {VERSION} del fork {REPO}, compatible con los libros hechos "
    "con el XLRisk original.",
]

INSTALL = [
    ("Descargar", f"Baja XLRisk.xlam desde {RELEASE}."),
    ("Desbloquear", "Clic derecho en el archivo > Propiedades > marca Desbloquear > Aceptar. Sin esto Excel lo "
                    "abre en Vista protegida y no carga."),
    ("Copiar a la carpeta de complementos", "Cópialo a %APPDATA%\\Microsoft\\AddIns. Es una ubicación de "
                    "confianza de Excel, así que no vuelve a bloquearse."),
    ("Activar en Excel", "Desarrollador > Complementos de Excel > Examinar > elige XLRisk.xlam > Aceptar. Si "
                    "tenías una versión anterior, desmárcala primero. Aparece la pestaña XLRisk en la cinta."),
    ("Verificar", f"En cualquier celda escribe =XLRiskVersion(). Devuelve la versión instalada, por ejemplo {VERSION}."),
]

WORKFLOW = [
    ("1. Setup", "Crea la hoja XLRisk en el libro, con la configuración y la lista de inputs y outputs. "
                 "También abre el formulario de opciones."),
    ("2. Definir inputs", "Reemplaza cada supuesto incierto por una función de riesgo. Ejemplo: el precio 50 "
                 "pasa a =RiskTriang(45, 50, 56)."),
    ("3. Definir outputs", "Selecciona la celda resultado (utilidad, VAN, caja) y pulsa Add Output. Le pones un "
                 "nombre. Desde la versión 1.2 también puedes escribirlo en la fórmula, como en @RISK: "
                 "=RiskOutput(\"Utilidad\") + ... Puedes tener varios outputs."),
    ("4. Iteraciones y semilla", "Elige las iteraciones en la cinta (1,000 a 10,000). Con una semilla distinta "
                 "de 0 en la hoja XLRisk, la simulación se puede reproducir exacta."),
    ("5. Run", "Corre la simulación. Stop la detiene. Al terminar crea una hoja de resultados nueva y, a su lado, "
                 "la hoja Risk Summary con el resumen para decidir (versión 1.4). Si el modelo usa "
                 "RiskSimtable y en la hoja XLRisk Scenario to run dice All, una sola pulsación simula todos los "
                 "escenarios, uno por uno (versión 1.3)."),
]

RIBBON = [
    ("Setup", "Crea la hoja XLRisk y abre las opciones de simulación."),
    ("Show Samples", "Si está activo, las funciones de riesgo muestran valores aleatorios y cambian con F9. "
                     "Si está apagado, muestran su valor esperado (el caso base)."),
    ("Iterations", "Número de iteraciones de la simulación."),
    ("Add Output", "Registra la celda o rango seleccionado como output."),
    ("Run / Stop", "Corre o detiene la simulación. Con RiskSimtable y Scenario to run = All, Run simula todos los "
                   "escenarios (versión 1.3)."),
    ("Compare Runs", "Superpone en una hoja nueva (Risk Compare) las curvas acumuladas de un output en todas las "
                     "hojas Risk Results, con una tabla de media, desviación, P5, mediana, P95 y probabilidad "
                     "de quedar bajo 0 de cada corrida. Desde la versión 1.2."),
    ("Swap Functions", "Cambia cada función Risk del libro por su valor: el esperado de las distribuciones, 0 para "
                       "RiskOutput y el último resultado de las estadísticas. Así el modelo funciona en una Excel sin "
                       "XLRisk. Al pulsarlo otra vez, devuelve las funciones. Desde la versión 1.2."),
    ("Help / About", "Ayuda en línea y versión."),
]

# (function, syntax, parameters, value outside the simulation, when to use it, example)
FUNCTIONS = [
    ("RiskTriang", "RiskTriang(min, moda, max)",
     "Mínimo, valor más probable y máximo. Exige min < max; la moda puede ser igual al mínimo o al máximo "
     "(versión 1.3).",
     "(min + moda + max) / 3",
     "Juicio experto en tres puntos: pesimista, más probable, optimista.",
     "=RiskTriang(45, 50, 56)"),
    ("RiskTriGen", "RiskTriGen(P10, moda, P90, [p_inf], [p_sup])",
     "Valor en el percentil bajo, valor más probable y valor en el percentil alto. Los percentiles son 10% y "
     "90% si no se indican. Desde la versión 1.2.",
     "Media de la triangular que cumple esos percentiles",
     "Juicio experto cuando el experto prefiere decir P10 y P90 en lugar de mínimo y máximo absolutos.",
     "=RiskTriGen(80, 100, 130)"),
    ("RiskPert", "RiskPert(min, moda, max)",
     "Igual que RiskTriang. Exige min < max; la moda puede ser igual al mínimo o al máximo (versión 1.3).",
     "(min + 4 x moda + max) / 6",
     "Como la triangular, pero con menos peso en los extremos. Plazos y costos de proyectos.",
     "=RiskPert(80, 100, 150)"),
    ("RiskStudentT", "RiskStudentT(grados, [media], [escala])",
     "Grados de libertad (1 o más; se usa la parte entera, como en Excel). Media y escala opcionales (0 y 1): "
     "el valor es media + escala x t(grados). En @RISK se llama RiskStudent, y XLRisk acepta los dos nombres. "
     "Versión 1.3.",
     "media (no existe con 1 grado de libertad: #N/A)",
     "Como una normal, pero con colas más gruesas: rendimientos y errores de pronóstico con más extremos.",
     "=RiskStudentT(5)"),
    ("RiskLogistic", "RiskLogistic(media, escala)",
     "Media y parámetro de escala, como en @RISK. La desviación estándar es escala x PI / RAIZ(3). Versión 1.3.",
     "media",
     "Simétrica como la normal, con colas algo más gruesas.",
     "=RiskLogistic(100, 10)"),
    ("RiskExtValue", "RiskExtValue(alfa, beta)",
     "Ubicación (la moda) y escala de una Gumbel (valor extremo), como en @RISK. "
     "La desviación estándar es beta x PI / RAIZ(6). Versión 1.3.",
     "alfa + 0.5772 x beta",
     "El mayor de muchas observaciones: caudales máximos, carga pico, pérdida máxima.",
     "=RiskExtValue(100, 10)"),
    ("RiskChiSq", "RiskChiSq(grados)",
     "Grados de libertad. Versión 1.3.",
     "grados",
     "Suma de cuadrados de normales: positiva y asimétrica. Varianza 2 x grados.",
     "=RiskChiSq(8)"),
    ("RiskIntUniform", "RiskIntUniform(min, max)",
     "Enteros mínimo y máximo, ambos incluidos. Versión 1.3.",
     "(min + max) / 2",
     "Un entero al azar: número de equipos, personas o eventos.",
     "=RiskIntUniform(1, 6)"),
    ("RiskGeometric", "RiskGeometric(p)",
     "Probabilidad de éxito en cada intento. En @RISK se llama RiskGeomet, y XLRisk acepta los dos nombres. "
     "Versión 1.3.",
     "(1 - p) / p",
     "Cuántos intentos fallan antes del primer éxito.",
     "=RiskGeometric(0.25)"),
    ("RiskNegBinomial", "RiskNegBinomial(éxitos, p)",
     "Número de éxitos y probabilidad de éxito en cada intento. En @RISK se llama RiskNegbin, y XLRisk "
     "acepta los dos nombres. Versión 1.3.",
     "éxitos x (1 - p) / p",
     "Un conteo con más dispersión que un Poisson de la misma media: reclamos, accidentes, defectos.",
     "=RiskNegBinomial(5, 0.4)"),
    ("RiskHistogrm", "RiskHistogrm(min, max, pesos)",
     "Rango o lista con el peso de cada barra. El rango min-max se reparte en tantas barras iguales como pesos. "
     "Versión 1.3.",
     "centro de cada barra, ponderado",
     "Cuando del dato solo tienes un histograma o una tabla de frecuencias.",
     "=RiskHistogrm(0, 100, {1, 2, 3, 2, 1})"),
    ("RiskNormal", "RiskNormal(media, desv)",
     "Media y desviación estándar de la variable.",
     "media",
     "Variables simétricas alrededor de un valor. Puede dar negativos.",
     "=RiskNormal(10000, 1500)"),
    ("RiskLogNorm", "RiskLogNorm(media, desv)",
     "OJO: desde la versión 1.4 depende del ajuste Lognormal parameters de la hoja XLRisk. Con @RISK (hojas "
     "nuevas) son la media y la desviación de la variable, igual que RiskLognorm en @RISK. Con LN (y en hojas "
     "XLRisk hechas antes de la 1.4) son la media y la desviación de LN(X), como en el XLRisk original.",
     "media (ajuste @RISK) o EXP(mu + sigma^2 / 2) (ajuste LN)",
     "Variables positivas con cola a la derecha: precios, tipo de cambio, ventas.",
     "=RiskLogNorm(3.75, 0.1)"),
    ("RiskUniform", "RiskUniform(min, max)",
     "Mínimo y máximo. Todos los valores igual de probables.",
     "(min + max) / 2",
     "Solo conoces el rango, sin un valor más probable.",
     "=RiskUniform(0.08, 0.12)"),
    ("RiskDiscrete", "RiskDiscrete(valores, probabilidades)",
     "Dos rangos del mismo tamaño. Valores en cualquier orden (desde la versión 1.2); probabilidades que suman 1.",
     "SUMAPRODUCTO(valores, probabilidades)",
     "Escenarios con su probabilidad: bajo, base, alto.",
     "=RiskDiscrete(A2:A4, B2:B4)"),
    ("RiskDUniform", "RiskDUniform(valores)",
     "Un rango de valores, todos con la misma probabilidad.",
     "promedio de los valores",
     "Elegir al azar entre opciones igual de probables.",
     "=RiskDUniform(A2:A6)"),
    ("RiskBernoulli", "RiskBernoulli(p)",
     "Probabilidad de que ocurra el evento (entre 0 y 1).",
     "p",
     "Evento que ocurre (1) o no (0): perder un cliente, aprobar un crédito.",
     "=RiskBernoulli(0.15)"),
    ("RiskBinomial", "RiskBinomial(n, p)",
     "Número de ensayos y probabilidad de éxito de cada uno.",
     "n x p",
     "Cuántos de n eventos independientes ocurren: clientes en mora de una cartera.",
     "=RiskBinomial(200, 0.04)"),
    ("RiskExpon", "RiskExpon(media)",
     "Media de la variable.",
     "media",
     "Tiempo entre eventos: llegadas, fallas.",
     "=RiskExpon(12)"),
    ("RiskGamma", "RiskGamma(alfa, beta)",
     "alfa = forma, beta = escala.",
     "alfa x beta",
     "Montos positivos asimétricos: siniestros, tiempos de servicio.",
     "=RiskGamma(2, 500)"),
    ("RiskErlang", "RiskErlang(k, lambda)",
     "k = forma (entero), lambda = escala. Es una Gamma con forma entera.",
     "k x lambda",
     "Tiempo hasta que ocurren k eventos.",
     "=RiskErlang(3, 10)"),
    ("RiskWeibull", "RiskWeibull(alfa, beta)",
     "alfa = forma, beta = escala.",
     "beta x GAMMA(1 + 1/alfa)",
     "Vida útil y tiempo hasta falla de activos.",
     "=RiskWeibull(1.5, 1000)"),
    ("RiskBeta", "RiskBeta(alfa, beta, [A], [B])",
     "alfa y beta = forma; A y B = mínimo y máximo (por defecto 0 y 1).",
     "A + alfa / (alfa + beta) x (B - A)",
     "Proporciones y tasas acotadas: tasa de conversión, porcentaje de recupero.",
     "=RiskBeta(2, 8)"),
    ("RiskCumul", "RiskCumul(min, max, valoresX, probAcum)",
     "Curva acumulada por tramos. valoresX crecientes y dentro de (min, max); probAcum crecientes y con la "
     "misma cantidad de valores (si no, #VALOR! desde la versión 1.3). Rangos o listas.",
     "media de la curva definida",
     "Cuando el experto da percentiles: \"10% de que sea menos de X\".",
     "=RiskCumul(0, 100, B2:B4, C2:C4)"),
    ("RiskPoisson", "RiskPoisson(lambda)",
     "Promedio de eventos en el periodo. Desde la versión 1.2.",
     "lambda",
     "Cantidad de eventos en un periodo: reclamos, fallas, pedidos urgentes.",
     "=RiskPoisson(4)"),
    ("RiskLognorm2", "RiskLognorm2(mu, sigma)",
     "Media y desviación de LN(X), siempre, como RiskLognorm2 en @RISK. No depende del ajuste de la hoja "
     "XLRisk. Desde la versión 1.2.",
     "EXP(mu + sigma^2 / 2)",
     "Modelos traídos de @RISK que usan RiskLognorm2.",
     "=RiskLognorm2(1.321, 0.040)"),
    ("RiskTruncate", "RiskTruncate([min], [max])",
     "Argumento extra de cualquier distribución. Limita sus valores; deja vacío un límite para no ponerlo. "
     "Respeta Latin Hypercube y RiskCorrmat, como en @RISK. Versión 1.4.",
     "media de la distribución truncada",
     "Variables que no pueden salir de un rango: una tasa que no baja de 0, una demanda con tope de capacidad.",
     "=RiskNormal(100, 30, RiskTruncate(0, ))"),
    ("RiskShift", "RiskShift(monto)",
     "Argumento extra de cualquier distribución. Suma el monto a cada valor. RiskTruncate se aplica después "
     "del desplazamiento, como en @RISK. Versión 1.4.",
     "media + monto",
     "Distribuciones que empiezan en un piso distinto de 0: un plazo de al menos 5 días.",
     "=RiskExpon(10, RiskShift(5))"),
    ("RiskName", "RiskName(\"nombre\")",
     "Argumento extra de cualquier distribución. Nombre del input en las tablas y los tornados; tiene "
     "prioridad sobre el rótulo de la fila. Versión 1.4.",
     "no cambia el valor",
     "Modelos traídos de @RISK, o inputs sin rótulo a su izquierda.",
     "=RiskNormal(10000, 1500, RiskName(\"Ventas\"))"),
    ("RiskStatic", "RiskStatic(valor)",
     "Argumento extra de cualquier distribución. Valor que muestra la celda fuera de la simulación, en lugar "
     "de la media. Versión 1.4.",
     "el valor indicado",
     "Que el modelo muestre el caso base del plan y no la media de la distribución.",
     "=RiskTriang(80, 100, 150, RiskStatic(100))"),
    ("RiskOutput", "RiskOutput([nombre])",
     "Nombre opcional del output. Devuelve 0. Desde la versión 1.2.",
     "0 (no cambia la fórmula)",
     "Marcar un output desde su fórmula, como en @RISK, sin usar Add Output.",
     "=RiskOutput(\"Utilidad\") + (B2-B4)*B3-B5"),
    ("RiskMean", "RiskMean(celda)",
     "Celda output o input. Desde la versión 1.2.",
     "media de la última simulación (#N/A si no hay)",
     "Traer el resultado esperado a un reporte o dashboard.",
     "=RiskMean(B6)"),
    ("RiskStdDev / RiskMin / RiskMax", "RiskStdDev(celda), RiskMin(celda), RiskMax(celda)",
     "Celda output o input. Desde la versión 1.2.",
     "desviación, mínimo y máximo de la última simulación",
     "Mostrar la dispersión y el rango completo.",
     "=RiskMin(B6)"),
    ("RiskPercentile", "RiskPercentile(celda, p)  (alias RiskPtoX)",
     "p entre 0 y 1. Desde la versión 1.2.",
     "valor en el percentil p",
     "P5, P50, P95 para presentar el rango con cierta confianza.",
     "=RiskPercentile(B6, 0.05)"),
    ("RiskTarget", "RiskTarget(celda, valor)  (alias RiskXtoP)",
     "Valor objetivo. Desde la versión 1.2.",
     "probabilidad de quedar en el valor o por debajo",
     "Probabilidad de pérdida (valor 0) o de no llegar a la meta.",
     "=RiskTarget(B6, 0)"),
    ("RiskMedian / RiskMode", "RiskMedian(celda), RiskMode(celda)",
     "Celda output o input. Versión 1.3.",
     "mediana; y la moda (el valor más frecuente o, si ninguno se repite, el centro del 5% de valores más juntos)",
     "La mediana para presentar el resultado típico; la moda para ver dónde se concentra.",
     "=RiskMedian(B6)"),
    ("RiskVariance / RiskSkewness / RiskKurtosis", "RiskVariance(celda), RiskSkewness(celda), RiskKurtosis(celda)",
     "Celda output o input. Versión 1.3.",
     "varianza, asimetría y curtosis de la última simulación. La curtosis es la de Excel (CURTOSIS): 0 para una "
     "normal; @RISK muestra 3",
     "Medir la dispersión y la forma de la distribución en un dashboard.",
     "=RiskVariance(B6)"),
    ("RiskStdErrOfMean", "RiskStdErrOfMean(celda)",
     "Celda output o input. Versión 1.3.",
     "error estándar de la media: desviación / RAIZ(iteraciones)",
     "Saber con qué precisión la simulación estimó la media.",
     "=RiskStdErrOfMean(B6)"),
    ("RiskTrials / RiskSample", "RiskTrials(celda), RiskSample(celda, iteración)",
     "La iteración que quieres, de 1 a RiskTrials. Versión 1.3.",
     "número de iteraciones con resultado; y el valor de esa iteración",
     "Traer una iteración concreta a una celda, o contar cuántas terminaron bien.",
     "=RiskSample(B6, 1)"),
    ("RiskSimtable", "RiskSimtable(valores, [posición])",
     "Rango o lista con un valor por escenario. Se escribe como argumento de una función de riesgo. "
     "Versión 1.3.",
     "el valor del escenario en uso (el primero si están todos)",
     "Simular varios escenarios con una sola corrida: precio -10%, base, +10%.",
     "=RiskDiscrete(B2:B4, C2:C4) * RiskSimtable({0.9, 1, 1.1})"),
    ("RiskCorrmat", "RiskCorrmat(matriz, posición)",
     "Se pone como ÚLTIMO argumento de otra función. matriz = rango de correlaciones; posición = fila de "
     "esa variable en la matriz.",
     "no aplica",
     "Hacer que dos o más supuestos se muevan juntos (precio y cantidad, ventas de dos productos).",
     "=RiskNormal(100, 15, RiskCorrmat($H$2:$I$3, 1))"),
    ("RiskIsValidCorrmat", "RiskIsValidCorrmat(matriz)",
     "Rango de correlaciones.",
     "VERDADERO o FALSO",
     "Verificar que la matriz sea válida (simétrica, diagonal 1, semidefinida positiva).",
     "=RiskIsValidCorrmat(H2:I3)"),
    ("RiskCorrectCorrmat", "RiskCorrectCorrmat(matriz)",
     "Rango de correlaciones. Se ingresa como fórmula matricial del mismo tamaño.",
     "matriz corregida",
     "Corregir una matriz que no es válida, con el menor cambio posible.",
     "=RiskCorrectCorrmat(H2:I3)"),
    ("RiskSCorrel", "RiskSCorrel(rango1, rango2)",
     "Dos rangos del mismo tamaño.",
     "correlación de Spearman",
     "Medir la correlación de rangos entre dos series.",
     "=RiskSCorrel(A2:A101, B2:B101)"),
    ("XLRiskVersion", "XLRiskVersion()",
     "Sin argumentos.",
     f"\"{VERSION}\"",
     "Confirmar qué versión del complemento está cargada.",
     "=XLRiskVersion()"),
]

SETTINGS = [
    ("Seed", "0", "Semilla. Con 0 cada corrida usa números distintos. Con cualquier otro número la simulación "
                  "se reproduce exacta."),
    ("Update Screen", "FALSO", "Actualizar la pantalla en cada iteración. Apagado es mucho más rápido."),
    ("Iterations", "1000", "Iteraciones. También se cambia desde la cinta."),
    ("Latin Hypercube", "VERDADERO", "Muestreo estratificado. Converge más rápido que el muestreo simple; "
                  "conviene dejarlo activo."),
    ("Calculate data tables", "FALSO", "Recalcular las tablas de datos de Excel en cada iteración. Apagado desde la "
                  "versión 1.2: las tablas de datos hacen la simulación mucho más lenta."),
    ("Macro before / after", "(vacío)", "Nombre de una macro a correr antes o después de cada iteración, "
                  "o al terminar la simulación."),
    ("Overwrite previous results", "FALSO", "Con VERDADERO, la corrida reemplaza la última hoja de resultados en "
                  "lugar de crear una nueva. La hoja conserva su nombre, así que las fórmulas de otras hojas que "
                  "apuntan a ella siguen funcionando. Versión 1.3."),
    ("Scenario to run (RiskSimtable)", "All", "Con RiskSimtable en el modelo: All simula todos los escenarios, uno "
                  "por uno; un número simula solo ese. Versión 1.3."),
    ("Lognormal parameters", "@RISK", "Qué significan los parámetros de RiskLogNorm. @RISK: media y desviación "
                  "de la variable, como RiskLognorm en @RISK. LN: media y desviación de LN(X), como el XLRisk "
                  "original. Las hojas XLRisk hechas antes de la versión 1.4 no tienen este ajuste y siguen con LN, "
                  "así sus resultados no cambian. Versión 1.4."),
    ("RecalcOtherWorkbooks (opcional, desde 1.2)", "no existe", "Desde la versión 1.2, durante la simulación "
                  "los demás libros abiertos dejan de recalcularse, lo que acelera mucho la corrida. Una celda con "
                  "nombre RecalcOtherWorkbooks = VERDADERO vuelve al comportamiento anterior."),
    ("LegacyRnd (opcional)", "no existe", "Si agregas una celda con nombre LegacyRnd = VERDADERO, se usa el "
                  "generador Rnd() de VBA del XLRisk original, para reproducir resultados antiguos."),
]

RESULTS = [
    ("Risk Outputs", "Los valores de cada output en cada iteración, junto con los inputs que los generaron."),
    ("Simulation Statistics", "Media, mediana, moda, desviación estándar, varianza, curtosis, asimetría, mínimo, "
                              "máximo, rango y conteo de iteraciones con error. Desde la versión 1.3 la moda es un "
                              "número aunque ningún valor se repita."),
    ("Risk Output Percentiles", "Tabla de percentiles de cada output (P5, P50, P95, etc.)."),
    ("Calculate Percent Rank", "Escribes un valor y te dice qué porcentaje de iteraciones quedó por debajo. "
                               "Sirve para probabilidad de pérdida o de no llegar a la meta."),
    ("Correlations", "Correlación de cada input con cada output."),
    ("Output Cumulative Distributions", "Curva acumulada de cada output."),
    ("Output Distributions", "Histograma de cada output. En Excel 2013 sale como gráfico de columnas."),
    ("Risk Tornado Diagram", "Qué inputs mueven más cada output, ordenados por correlación. En la celda Select "
                             "Output eliges el output."),
    ("Output Mean Tornado", "Tornado en las unidades del output (soles, dólares): para cada input, cuánto cambia "
                            "la media del output entre su decil más bajo y su decil más alto, y qué parte "
                            "aproximada de la varianza explica. Es el gráfico que se lleva a comité. Desde la "
                            "versión 1.2. Desde la 1.3 los dos tornados nombran cada input por el rótulo de su "
                            "fila (el texto a su izquierda) o por el nombre definido de la celda; pon un rótulo "
                            "a cada supuesto para que el gráfico se lea solo."),
    ("Scenario N of M", "Con RiskSimtable, cada hoja de resultados dice qué escenario simuló, bajo los enlaces de "
                        "navegación. Versión 1.3."),
    ("Results Summary", "Enlace a la hoja Risk Summary de la corrida: una página por output con media, "
                        "desviación, P5, P50, P95, probabilidad de quedar bajo 0 y la decisión GO o NO-GO "
                        "contra la meta que escribas. Versión 1.4."),
]

SUMMARY = [
    ("Required probability for GO", "La probabilidad mínima de llegar a la meta para decir GO. Empieza en 90%; "
                                    "cámbiala en la celda B5."),
    ("Mean, Std. Deviation", "Media y desviación estándar del output, las mismas de Simulation Statistics."),
    ("P5, P50, P95", "Percentiles 5, 50 y 95: el rango donde cae el 90% de las iteraciones y la mediana."),
    ("P(< 0)", "Probabilidad de quedar bajo cero: la probabilidad de pérdida si el output es una utilidad o un VAN."),
    ("Goal", ">= si la meta es llegar a un mínimo (utilidad, VAN, ventas); <= si es no pasar de un máximo "
             "(costo, plazo, deuda)."),
    ("Target", "La meta que escribes. Sin meta, la decisión queda vacía."),
    ("P(reach target)", "Probabilidad de cumplir la meta según Goal, contada sobre las iteraciones."),
    ("Decision", "GO (verde) si P(reach target) llega a la probabilidad requerida; NO-GO (rojo) si no."),
]

SUMMARY_NOTES = [
    "Cada Run crea, junto a su hoja Risk Results N, la hoja Risk Summary N: una página horizontal lista para "
    "imprimir o pegar en una presentación, con una fila por output.",
    "Las cifras son fórmulas sobre la hoja de resultados, así que al cambiar la meta o la probabilidad requerida "
    "la decisión se recalcula al instante, sin correr de nuevo.",
    "Las metas, el Goal de cada output y la probabilidad requerida pasan solos a la corrida siguiente.",
]

PRACTICES = [
    ("RiskLogNorm: revisa el ajuste Lognormal parameters",
     "Desde la versión 1.4 una hoja XLRisk nueva usa la convención de @RISK: =RiskLogNorm(3.75, 0.1) simula una "
     "variable de media 3.75 y desviación 0.1. Un libro hecho antes conserva LN: ahí los parámetros son los de "
     "LN(X) (sigma = RAIZ(LN(1 + (s/m)^2)), mu = LN(m) - sigma^2/2). Si pasas un libro antiguo a la convención "
     "de @RISK, cambia el ajuste a @RISK y sus fórmulas a media y desviación de la variable."),
    ("RiskTruncate en lugar de MAX y MIN",
     "=MAX(0, RiskNormal(100, 30)) acumula probabilidad en 0 y cambia la media. =RiskNormal(100, 30, "
     "RiskTruncate(0, )) reparte esa probabilidad en el resto del rango, como @RISK."),
    ("Triangular y PERT admiten la moda en un extremo",
     "Desde la versión 1.3, RiskTriang(5, 5, 10) y RiskPert(5, 10, 10) funcionan: la moda puede ser el mínimo o "
     "el máximo. Solo se exige min < max."),
    ("RiskSimtable: el mismo número de valores en todas",
     "Si el modelo tiene varias RiskSimtable, todas deben tener la misma cantidad de valores para correr todos los "
     "escenarios. Con la misma semilla, los escenarios se diferencian solo por el valor de RiskSimtable: las "
     "diferencias entre sus hojas de resultados son puramente del escenario."),
    ("Sobrescribir resultados y escenarios no se llevan bien",
     "Con Overwrite previous results en VERDADERO, correr todos los escenarios reemplaza solo la hoja anterior y "
     "guarda una hoja por escenario. Si quieres comparar varias corridas con Compare Runs, deja la opción en FALSO."),
    ("RiskDiscrete: probabilidades que suman 1",
     "Los valores pueden ir en cualquier orden desde la versión 1.2; las probabilidades deben sumar exactamente 1."),
    ("Una función de riesgo por celda",
     "XLRisk detecta los inputs buscando las funciones en las fórmulas. Pon cada distribución en su propia "
     "celda y referencia esa celda en el resto del modelo."),
    ("Cuántas iteraciones",
     "1,000 para explorar; 5,000 a 10,000 para presentar. Si la media cambia mucho entre dos corridas con "
     "semillas distintas, faltan iteraciones."),
    ("Fija la semilla para presentar",
     "Con una semilla fija, quien revise el modelo obtiene exactamente los mismos números."),
    ("Matrices de correlación",
     "Deben ser simétricas, con 1 en la diagonal y coherentes entre sí. Verifica con RiskIsValidCorrmat y "
     "corrige con RiskCorrectCorrmat."),
    ("Show Samples apagado para revisar el modelo",
     "Así cada función muestra su valor esperado y el modelo se ve como el caso base."),
]

TESTS = [
    f"El complemento trae {SELFTESTS} pruebas automáticas que verifican el generador aleatorio, el muestreo, una "
    "simulación completa, las distribuciones (incluidas las 8 de la versión 1.3), RiskLogNorm con los dos ajustes, "
    "RiskTruncate, RiskShift, RiskName y RiskStatic, las estadísticas en celda, el "
    "tornado en soles, los escenarios con RiskSimtable, Compare Runs, Swap Functions, la sobrescritura de "
    "resultados y la hoja Risk Summary contra valores exactos.",
    "Para correrlas: Alt+F8, escribe XLRisk.xlam!XLRiskSelfTests en Nombre de la macro y pulsa Ejecutar. "
    "Desde una consola, build\\selftest.ps1 las corre sin abrir Excel a mano y guarda un reporte CSV.",
    "Tarda unos minutos. Abre un libro con cada prueba en PASS (verde) o FAIL (rojo). No guarda nada.",
    "Conviene correrlas después de instalar una versión nueva.",
]

COMPARE = [
    ("Distribuciones", "Más de 90", "26 (ver hoja Funciones)"),
    ("Latin Hypercube y correlaciones (Iman-Conover)", "Sí", "Sí"),
    ("Semilla reproducible", "Sí", f"Sí, desde la versión 1.1"),
    ("Histogramas, percentiles, tornado", "Sí", "Sí"),
    ("Tornado en unidades del output (cambio en la media)", "Sí", "Sí, desde la versión 1.2"),
    ("Comparar corridas con curvas superpuestas", "Sí", "Sí, desde la versión 1.2 (Compare Runs)"),
    ("Reemplazar funciones por valores para compartir (Swap)", "Sí", "Sí, desde la versión 1.2"),
    ("RiskTrigen (triangular por percentiles)", "Sí", "Sí, desde la versión 1.2"),
    ("RiskOutput dentro de la fórmula", "Sí", "Sí, desde la versión 1.2"),
    ("RiskMean, RiskStdDev, RiskPercentile, RiskTarget en celda", "Sí", "Sí, desde la versión 1.2"),
    ("RiskMedian, RiskMode, RiskVariance, RiskSkewness, RiskKurtosis, RiskStdErrOfMean, RiskTrials, RiskSample",
     "Sí", "Sí, desde la versión 1.3"),
    ("Escenarios en una corrida (RiskSimtable)", "Sí", "Sí, desde la versión 1.3"),
    ("Sobrescribir los resultados de la corrida anterior", "Sí", "Sí, desde la versión 1.3"),
    ("RiskLognorm2 (parámetros de LN(X))", "Sí", "Sí, desde la versión 1.2"),
    ("RiskLognorm(media, desv) de la variable", "Sí", "Sí, desde la versión 1.4 (hojas XLRisk nuevas; ajuste "
     "Lognormal parameters)"),
    ("RiskTruncate, RiskShift, RiskName, RiskStatic", "Sí", "Sí, desde la versión 1.4"),
    ("Resumen de una página con la decisión GO o NO-GO contra una meta", "Parcial (Quick Reports, sin decisión)",
     "Sí, desde la versión 1.4 (hoja Risk Summary)"),
    ("Simulación sin recalcular otros libros abiertos", "Sí", "Sí, desde la versión 1.2"),
    ("Ajuste de distribuciones a datos", "Sí", "No (próxima fase, ver ROADMAP.md)"),
    ("Precio", "US$ 2,900 a 3,500 por licencia", "Gratis, código abierto (licencia MIT)"),
]

EXAMPLE_STEPS = [
    "1. Asegúrate de que XLRisk esté cargado (pestaña XLRisk en la cinta).",
    "2. XLRisk > Setup. Se crea la hoja XLRisk.",
    "3. Selecciona la celda Utilidad (C16) y pulsa Add Output. Nombre: Utilidad.",
    "4. Opcional: selecciona C17 (Pérdida) y pulsa Add Output. Su media es la probabilidad de pérdida.",
    "5. Iteraciones: 5000. En la hoja XLRisk pon una semilla, por ejemplo 2026.",
    "6. Run. Compara la media de la hoja de resultados con el Chequeo exacto (columna F).",
]

# ---------------------------------------------------------------------------
# Workbook
# ---------------------------------------------------------------------------

ARIAL = "Arial"
NAVY = "1F3864"
F_TITLE = Font(name=ARIAL, size=16, bold=True, color=NAVY)
F_SUB = Font(name=ARIAL, size=11, bold=True, color=NAVY)
F_HDR = Font(name=ARIAL, size=10, bold=True, color="FFFFFF")
F_BODY = Font(name=ARIAL, size=10)
F_BOLD = Font(name=ARIAL, size=10, bold=True)
F_CODE = Font(name="Consolas", size=10, color="000000")
F_INPUT = Font(name=ARIAL, size=10, color="0000FF")
F_LINK = Font(name=ARIAL, size=10, color="0000FF", underline="single")
F_WARN = Font(name=ARIAL, size=10, bold=True, color="C00000")
FILL_HDR = PatternFill("solid", fgColor=NAVY)
FILL_INPUT = PatternFill("solid", fgColor="FFFF00")
FILL_OUT = PatternFill("solid", fgColor="008C00")
THIN = Side(style="thin", color="808080")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")

SHEETS = [
    ("Inicio", "Qué es XLRisk y cómo usar este manual"),
    ("Instalación", "Descargar, desbloquear y activar el complemento"),
    ("Paso a paso", "El flujo de una simulación y los botones de la cinta"),
    ("Ejemplos ilustrados", "Cómo se ven las celdas en cada caso, paso a paso"),
    ("Funciones", "Todas las funciones, con sintaxis y ejemplos"),
    ("Configuración", "La hoja XLRisk"),
    ("Resultados", "Cómo leer la hoja de resultados"),
    ("Ejemplo", "Modelo precio x cantidad listo para simular"),
    ("Buenas prácticas", "Errores comunes y cómo evitarlos"),
    ("Pruebas", "Verificar la instalación con las autopruebas"),
    ("XLRisk vs @RISK", "Qué tiene y qué le falta frente a @RISK"),
]

DESC = dict(SHEETS)


def title(ws, text, subtitle=None):
    ws["A1"] = text
    ws["A1"].font = F_TITLE
    if subtitle:
        ws["A2"] = subtitle
        ws["A2"].font = Font(name=ARIAL, size=10, italic=True, color="404040")
    ws["A3"] = "Volver al índice"
    ws["A3"].hyperlink = "#'Inicio'!A1"
    ws["A3"].font = F_LINK
    ws.sheet_view.showGridLines = False


def table(ws, row, headers, rows, widths=None, code_cols=()):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=j, value=h)
        c.font, c.fill, c.border, c.alignment = F_HDR, FILL_HDR, BOX, WRAP
    for i, r in enumerate(rows, 1):
        for j, v in enumerate(r, 1):
            c = ws.cell(row=row + i, column=j)
            c.value = v
            if isinstance(v, str) and v.startswith("="):
                c.data_type = "s"          # show the formula as text
            c.font = F_CODE if j in code_cols else (F_BOLD if j == 1 else F_BODY)
            c.border, c.alignment = BOX, WRAP
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[chr(64 + j)].width = w
    return row + len(rows) + 2


def paragraphs(ws, row, items, width=110):
    ws.column_dimensions["A"].width = width
    for t in items:
        c = ws.cell(row=row, column=1, value=t)
        c.font, c.alignment = F_BODY, WRAP
        row += 1
    return row + 1


def build_workbook(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Inicio"

    # Inicio
    title(ws, f"XLRisk {VERSION}: manual en español", "Simulación Monte Carlo en Excel, gratis y open source")
    ws["A3"] = None
    r = paragraphs(ws, 5, INTRO)
    ws.cell(row=r, column=1, value="Índice").font = F_SUB
    r += 1
    for name, desc in SHEETS[1:]:
        c = ws.cell(row=r, column=1, value=f"{name}: {desc}")
        c.hyperlink = f"#'{name}'!A1"
        c.font = F_LINK
        r += 1
    r += 1
    ws.cell(row=r, column=1, value=f"Repositorio, descargas y código fuente: {REPO}").font = F_BODY
    ws.cell(row=r + 1, column=1, value="Licencia MIT. Basado en XLRisk de pyscripter "
                                       "(github.com/pyscripter/XLRisk).").font = F_BODY

    # Instalación
    ws = wb.create_sheet("Instalación")
    title(ws, "Instalación", DESC["Instalación"])
    r = table(ws, 5, ["Paso", "Qué hacer"], INSTALL, widths=[30, 100])
    ws.cell(row=r, column=1, value="Si algo falla").font = F_SUB
    table(ws, r + 1, ["Síntoma", "Solución"], [
        ("\"Este tipo de archivo no es compatible con la Vista protegida\"",
         "Falta el paso Desbloquear, o el archivo está fuera de una ubicación de confianza."),
        ("=XLRiskVersion() da #¿NOMBRE?",
         "Está cargada una versión anterior o ninguna. Revisa Complementos de Excel."),
        ("No aparece la pestaña XLRisk",
         "El complemento no está marcado en Complementos de Excel, o las macros están deshabilitadas "
         "sin notificación."),
    ], widths=[30, 100])

    # Paso a paso
    ws = wb.create_sheet("Paso a paso")
    title(ws, "Paso a paso", DESC["Paso a paso"])
    r = table(ws, 5, ["Paso", "Qué hacer"], WORKFLOW, widths=[26, 100])
    ws.cell(row=r, column=1, value="Botones de la pestaña XLRisk").font = F_SUB
    table(ws, r + 1, ["Botón", "Qué hace"], RIBBON, widths=[26, 100])

    # Ejemplos ilustrados
    ws = wb.create_sheet("Ejemplos ilustrados")
    title(ws, "Ejemplos ilustrados", DESC["Ejemplos ilustrados"])
    ws.column_dimensions["A"].width = 120
    r = 5
    for spec, png in zip(illustrations.SPECS, IMAGES):
        ws.cell(row=r, column=1, value=spec["title"]).font = F_SUB
        pic = XLImage(str(png))
        pic.width, pic.height = pic.width // illustrations.SCALE, pic.height // illustrations.SCALE
        ws.add_image(pic, f"A{r + 1}")
        r += 4 + int(pic.height / 20)

    # Funciones
    ws = wb.create_sheet("Funciones")
    title(ws, "Funciones", DESC["Funciones"])
    ws["A4"] = ("Todas las funciones de distribución aceptan hasta cinco argumentos extra, en cualquier orden: "
                "RiskCorrmat, RiskTruncate, RiskShift, RiskName y RiskStatic. "
                "Fuera de la simulación devuelven el valor de la columna D.")
    ws["A4"].font = F_BODY
    rows = [f[1:] for f in FUNCTIONS]
    table(ws, 6, ["Sintaxis", "Parámetros", "Valor fuera de la simulación", "Cuándo usarla", "Ejemplo"],
          rows, widths=[34, 48, 26, 46, 44], code_cols=(1, 5))
    ws.freeze_panes = "A7"
    # highlight the RiskLogNorm warning
    for row in ws.iter_rows(min_row=7, max_row=6 + len(rows)):
        if row[0].value.startswith("RiskLogNorm"):
            row[1].font = F_WARN

    # Configuración
    ws = wb.create_sheet("Configuración")
    title(ws, "Configuración: la hoja XLRisk", DESC["Configuración"])
    ws["A4"] = ("Setup crea la hoja XLRisk. Los valores se editan ahí o desde el formulario de Setup. "
                "La hoja también lista los inputs detectados y los outputs registrados. Los dos ajustes de la "
                "versión 1.3 y el de la 1.4 (Lognormal parameters) se editan solo en la hoja.")
    ws["A4"].font = F_BODY
    table(ws, 6, ["Ajuste", "Valor inicial", "Qué controla"], SETTINGS, widths=[26, 14, 100])

    # Resultados
    ws = wb.create_sheet("Resultados")
    title(ws, "Cómo leer los resultados", DESC["Resultados"])
    ws["A4"] = ("Cada Run crea una hoja de resultados nueva, con un bloque de navegación arriba a la "
                "izquierda que lleva a cada sección, y a su lado la hoja Risk Summary.")
    ws["A4"].font = F_BODY
    table(ws, 6, ["Sección", "Qué muestra"], RESULTS, widths=[32, 100])
    row = 6 + len(RESULTS) + 3
    ws.cell(row=row, column=1, value="La hoja Risk Summary").font = F_BODY
    for k, note in enumerate(SUMMARY_NOTES, 1):
        ws.cell(row=row + k, column=1, value=note).font = F_BODY
    table(ws, row + 2 + len(SUMMARY_NOTES), ["Columna", "Qué muestra"], SUMMARY, widths=[32, 100])

    # Ejemplo
    build_example(wb.create_sheet("Ejemplo"))

    # Buenas prácticas
    ws = wb.create_sheet("Buenas prácticas")
    title(ws, "Buenas prácticas y errores comunes", DESC["Buenas prácticas"])
    table(ws, 5, ["Tema", "Qué hacer"], PRACTICES, widths=[40, 100])

    # Pruebas
    ws = wb.create_sheet("Pruebas")
    title(ws, "Autopruebas", DESC["Pruebas"])
    paragraphs(ws, 5, TESTS)

    # Comparación
    ws = wb.create_sheet("XLRisk vs @RISK")
    title(ws, "XLRisk frente a @RISK", DESC["XLRisk vs @RISK"])
    r = table(ws, 5, ["Capacidad", "@RISK", f"XLRisk {VERSION}"], COMPARE, widths=[46, 30, 56])
    ws.cell(row=r, column=1, value="@RISK es marca comercial de Lumivero. XLRisk es un proyecto independiente.").font = F_BODY

    for sheet in wb.worksheets:
        sheet.sheet_properties.tabColor = NAVY if sheet.title != "Ejemplo" else "008C00"
    wb.calculation.fullCalcOnLoad = True
    wb.save(path)


def build_example(ws):
    title(ws, "Ejemplo: utilidad = (precio - costo variable) x cantidad - costo fijo", DESC["Ejemplo"])
    ws.column_dimensions["A"].width = 28
    for col, w in zip("BCDEF", (14, 14, 4, 30, 16)):
        ws.column_dimensions[col].width = w

    def hdr(row, labels, col=1):
        for j, h in enumerate(labels):
            c = ws.cell(row=row, column=col + j, value=h)
            c.font, c.fill, c.border, c.alignment = F_HDR, FILL_HDR, BOX, WRAP

    def inp(cell, value, fmt):
        c = ws[cell]
        c.value, c.font, c.fill, c.border, c.number_format = value, F_INPUT, FILL_INPUT, BOX, fmt

    hdr(5, ["Precio: escenario", "Precio (S/)", "Probabilidad"])
    for i, (n, v, p) in enumerate([("Bajo", 45, 0.25), ("Base", 50, 0.50), ("Alto", 56, 0.25)]):
        r = 6 + i
        ws.cell(row=r, column=1, value=n).font = F_BODY
        inp(f"B{r}", v, '"S/ "#,##0.00')
        inp(f"C{r}", p, "0%")
    hdr(9, ["Cantidad: escenario", "Unidades", "Probabilidad"])
    for i, (n, v, p) in enumerate([("Baja", 8000, 0.30), ("Base", 10000, 0.50), ("Alta", 12000, 0.20)]):
        r = 10 + i
        ws.cell(row=r, column=1, value=n).font = F_BODY
        inp(f"B{r}", v, "#,##0")
        inp(f"C{r}", p, "0%")

    ws["A14"], ws["A15"] = "Costo variable unitario (S/)", "Costo fijo (S/)"
    inp("B14", 32, '"S/ "#,##0.00')
    inp("B15", 150000, '"S/ "#,##0')
    for c in ("A14", "A15"):
        ws[c].font = F_BODY

    # Simulation model
    ws["A16"], ws["A17"] = "Utilidad (S/)", "Pérdida (1 = sí)"
    ws["A18"], ws["A19"] = "Precio simulado", "Cantidad simulada"
    for c in ("A16", "A17", "A18", "A19"):
        ws[c].font = F_BOLD
    ws["C18"] = "=RiskDiscrete(B6:B8,C6:C8)"
    ws["C19"] = "=RiskDiscrete(B10:B12,C10:C12)"
    ws["C16"] = "=(C18-B14)*C19-B15"
    ws["C17"] = "=IF(C16<0,1,0)"
    for c, fmt in (("C16", '"S/ "#,##0;("S/ "#,##0);-'), ("C17", "0"), ("C18", '"S/ "#,##0.00'), ("C19", "#,##0")):
        ws[c].number_format, ws[c].font, ws[c].border = fmt, F_BOLD, BOX
    ws["C16"].fill, ws["C16"].font = FILL_OUT, Font(name=ARIAL, size=10, bold=True, color="FFFFFF")
    ws["B16"], ws["B17"] = "OUTPUT", "OUTPUT"
    ws["B18"], ws["B19"] = "INPUT", "INPUT"
    for c in ("B16", "B17", "B18", "B19"):
        ws[c].font = Font(name=ARIAL, size=9, bold=True, color="404040")
        ws[c].alignment = Alignment(horizontal="right")

    # Exact check (independent of XLRisk)
    hdr(5, ["Chequeo exacto", "Valor"], col=5)
    checks = [
        ("Precio esperado (S/)", "=SUMPRODUCT(B6:B8,C6:C8)", '"S/ "#,##0.00'),
        ("Cantidad esperada", "=SUMPRODUCT(B10:B12,C10:C12)", "#,##0"),
        ("Utilidad esperada (S/)", "=(F6-B14)*F7-B15", '"S/ "#,##0'),
        ("Probabilidad de pérdida",
         "=SUMPRODUCT(((B6:B8-B14)*B10-B15<0)*C6:C8)*C10+SUMPRODUCT(((B6:B8-B14)*B11-B15<0)*C6:C8)*C11"
         "+SUMPRODUCT(((B6:B8-B14)*B12-B15<0)*C6:C8)*C12", "0.0%"),
    ]
    for i, (lab, f, fmt) in enumerate(checks):
        r = 6 + i
        ws.cell(row=r, column=5, value=lab).font = F_BODY
        c = ws.cell(row=r, column=6, value=f)
        c.number_format, c.font, c.border = fmt, F_BOLD, BOX
    ws["E11"] = "Suma de probabilidades: precio"
    ws["F11"] = "=SUM(C6:C8)"
    ws["E12"] = "Suma de probabilidades: cantidad"
    ws["F12"] = "=SUM(C10:C12)"
    for c in ("E11", "E12"):
        ws[c].font = F_BODY
    for c in ("F11", "F12"):
        ws[c].number_format, ws[c].font = "0%", F_BODY

    ws["A22"] = "Cómo correr el ejemplo"
    ws["A22"].font = F_SUB
    for i, t in enumerate(EXAMPLE_STEPS):
        c = ws.cell(row=23 + i, column=1, value=t)
        c.font = F_BODY
    ws["A30"] = ("Celdas con fondo amarillo y texto azul: supuestos que puedes cambiar. Con 5,000 iteraciones la "
                 "media simulada queda a unos S/ 2,000 del valor exacto y la probabilidad de pérdida a unos 2 puntos.")
    ws["A30"].font = Font(name=ARIAL, size=9, italic=True, color="404040")


# ---------------------------------------------------------------------------
# Markdown
# ---------------------------------------------------------------------------

def md_table(headers, rows):
    out = ["| " + " | ".join(headers) + " |", "| " + " | ".join("---" for _ in headers) + " |"]
    for r in rows:
        cells = []
        for v in r:
            s = str(v).replace("|", "\\|")
            cells.append(f"`{s}`" if s.startswith("=") or s.startswith("Risk") or s.startswith("XLRisk") else s)
        out.append("| " + " | ".join(cells) + " |")
    return "\n".join(out)


def build_markdown(path):
    lines = [f"# XLRisk {VERSION}: manual en español", ""]
    lines += [p + "\n" for p in INTRO]
    lines += ["También está como libro de Excel, con el ejemplo listo para simular: "
              "[XLRisk_Manual_ES.xlsx](XLRisk_Manual_ES.xlsx).", ""]
    lines += ["## Instalación", "", md_table(["Paso", "Qué hacer"], INSTALL), ""]
    lines += ["## Paso a paso", "", md_table(["Paso", "Qué hacer"], WORKFLOW), ""]
    lines += ["### Botones de la pestaña XLRisk", "", md_table(["Botón", "Qué hace"], RIBBON), ""]
    lines += ["## Ejemplos ilustrados", ""]
    for spec in illustrations.SPECS:
        lines += [f"### {spec['title']}", "", f"![{spec['title']}](img/{spec['file']})", ""]
    lines += ["## Funciones", "",
              "Todas las funciones de distribución aceptan hasta cinco argumentos extra, en cualquier orden: "
              "`RiskCorrmat`, `RiskTruncate`, `RiskShift`, `RiskName` y `RiskStatic`. "
              "Fuera de la simulación devuelven el valor de la columna \"Fuera de la simulación\".", "",
              md_table(["Sintaxis", "Parámetros", "Fuera de la simulación", "Cuándo usarla", "Ejemplo"],
                       [f[1:] for f in FUNCTIONS]), ""]
    lines += ["## Configuración: la hoja XLRisk", "",
              md_table(["Ajuste", "Valor inicial", "Qué controla"], SETTINGS), ""]
    lines += ["## Cómo leer los resultados", "", md_table(["Sección", "Qué muestra"], RESULTS), ""]
    lines += ["### La hoja Risk Summary", ""] + [s for n in SUMMARY_NOTES for s in (n, "")]
    lines += [md_table(["Columna", "Qué muestra"], SUMMARY), ""]
    lines += ["## Ejemplo: precio x cantidad", "",
              "Precio 45 / 50 / 56 con probabilidades 25% / 50% / 25%; cantidad 8,000 / 10,000 / 12,000 con "
              "30% / 50% / 20%; costo variable S/ 32; costo fijo S/ 150,000. Utilidad esperada exacta "
              "S/ 28,850 y probabilidad de pérdida exacta 35%. El libro de Excel trae el modelo armado.", ""]
    lines += [s for s in EXAMPLE_STEPS] + [""]
    lines += ["## Buenas prácticas y errores comunes", "", md_table(["Tema", "Qué hacer"], PRACTICES), ""]
    lines += ["## Autopruebas", ""] + [t + "\n" for t in TESTS]
    lines += ["## XLRisk frente a @RISK", "", md_table(["Capacidad", "@RISK", f"XLRisk {VERSION}"], COMPARE), "",
              "@RISK es marca comercial de Lumivero. XLRisk es un proyecto independiente.", ""]
    path.write_text("\n".join(lines), encoding="utf-8")


IMAGES = illustrations.build_all()

if __name__ == "__main__":
    build_workbook(HERE / "XLRisk_Manual_ES.xlsx")
    build_markdown(HERE / "manual-es.md")
    print("ok")
