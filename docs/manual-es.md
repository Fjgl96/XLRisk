# XLRisk 1.4.0: manual en español

XLRisk es un complemento gratuito y de código abierto para hacer simulación Monte Carlo en Excel.

Convierte un modelo determinístico (un solo escenario) en uno probabilístico: los supuestos inciertos pasan a ser distribuciones, Excel recalcula el modelo miles de veces y el resultado deja de ser un número para convertirse en un rango con su probabilidad.

Ejemplo: en vez de "la utilidad será S/ 30,000", el modelo dice "la utilidad esperada es S/ 28,850 y hay 35% de probabilidad de pérdida".

Este manual corresponde a la versión 1.4.0 del fork https://github.com/Fjgl96/XLRisk, compatible con los libros hechos con el XLRisk original.

También está como libro de Excel, con el ejemplo listo para simular: [XLRisk_Manual_ES.xlsx](XLRisk_Manual_ES.xlsx).

## Instalación

| Paso | Qué hacer |
| --- | --- |
| Descargar | Baja XLRisk.xlam desde https://github.com/Fjgl96/XLRisk/raw/master/XLRisk.xlam. |
| Desbloquear | Clic derecho en el archivo > Propiedades > marca Desbloquear > Aceptar. Sin esto Excel lo abre en Vista protegida y no carga. |
| Copiar a la carpeta de complementos | Cópialo a %APPDATA%\Microsoft\AddIns. Es una ubicación de confianza de Excel, así que no vuelve a bloquearse. |
| Activar en Excel | Desarrollador > Complementos de Excel > Examinar > elige XLRisk.xlam > Aceptar. Si tenías una versión anterior, desmárcala primero. Aparece la pestaña XLRisk en la cinta. |
| Verificar | En cualquier celda escribe =XLRiskVersion(). Devuelve la versión instalada, por ejemplo 1.4.0. |

## Paso a paso

| Paso | Qué hacer |
| --- | --- |
| 1. Setup | Crea la hoja XLRisk en el libro, con la configuración y la lista de inputs y outputs. También abre el formulario de opciones. |
| 2. Definir inputs | Reemplaza cada supuesto incierto por una función de riesgo. Ejemplo: el precio 50 pasa a =RiskTriang(45, 50, 56). |
| 3. Definir outputs | Selecciona la celda resultado (utilidad, VAN, caja) y pulsa Add Output. Le pones un nombre. Desde la versión 1.2 también puedes escribirlo en la fórmula, como en @RISK: =RiskOutput("Utilidad") + ... Puedes tener varios outputs. |
| 4. Iteraciones y semilla | Elige las iteraciones en la cinta (1,000 a 10,000). Con una semilla distinta de 0 en la hoja XLRisk, la simulación se puede reproducir exacta. |
| 5. Run | Corre la simulación. Stop la detiene. Al terminar crea una hoja de resultados nueva y, a su lado, la hoja Risk Summary con el resumen para decidir (versión 1.4). Si el modelo usa RiskSimtable y en la hoja XLRisk Scenario to run dice All, una sola pulsación simula todos los escenarios, uno por uno (versión 1.3). |

### Botones de la pestaña XLRisk

| Botón | Qué hace |
| --- | --- |
| Setup | Crea la hoja XLRisk y abre las opciones de simulación. |
| Show Samples | Si está activo, las funciones de riesgo muestran valores aleatorios y cambian con F9. Si está apagado, muestran su valor esperado (el caso base). |
| Iterations | Número de iteraciones de la simulación. |
| Add Output | Registra la celda o rango seleccionado como output. |
| Run / Stop | Corre o detiene la simulación. Con RiskSimtable y Scenario to run = All, Run simula todos los escenarios (versión 1.3). |
| Compare Runs | Superpone en una hoja nueva (Risk Compare) las curvas acumuladas de un output en todas las hojas Risk Results, con una tabla de media, desviación, P5, mediana, P95 y probabilidad de quedar bajo 0 de cada corrida. Desde la versión 1.2. |
| Swap Functions | Cambia cada función Risk del libro por su valor: el esperado de las distribuciones, 0 para RiskOutput y el último resultado de las estadísticas. Así el modelo funciona en una Excel sin XLRisk. Al pulsarlo otra vez, devuelve las funciones. Desde la versión 1.2. |
| Help / About | Ayuda en línea y versión. |

## Ejemplos ilustrados

### Convertir un supuesto en una distribución

![Convertir un supuesto en una distribución](img/01_supuesto.png)

### Escenarios con su probabilidad: RiskDiscrete

![Escenarios con su probabilidad: RiskDiscrete](img/02_escenarios.png)

### Hacer que dos supuestos se muevan juntos: RiskCorrmat

![Hacer que dos supuestos se muevan juntos: RiskCorrmat](img/03_correlacion.png)

### Marcar el resultado con Add Output

![Marcar el resultado con Add Output](img/04_output_boton.png)

### Marcar el resultado desde la fórmula: RiskOutput (versión 1.2)

![Marcar el resultado desde la fórmula: RiskOutput (versión 1.2)](img/05_riskoutput.png)

### Traer los resultados a las celdas (versión 1.2)

![Traer los resultados a las celdas (versión 1.2)](img/06_estadisticas.png)

### La hoja XLRisk

![La hoja XLRisk](img/07_hoja_xlrisk.png)

### Leer la hoja de resultados

![Leer la hoja de resultados](img/08_resultados.png)

### Varios escenarios en una sola corrida: RiskSimtable (versión 1.3)

![Varios escenarios en una sola corrida: RiskSimtable (versión 1.3)](img/09_simtable.png)

## Funciones

Todas las funciones de distribución aceptan hasta cinco argumentos extra, en cualquier orden: `RiskCorrmat`, `RiskTruncate`, `RiskShift`, `RiskName` y `RiskStatic`. Fuera de la simulación devuelven el valor de la columna "Fuera de la simulación".

| Sintaxis | Parámetros | Fuera de la simulación | Cuándo usarla | Ejemplo |
| --- | --- | --- | --- | --- |
| `RiskTriang(min, moda, max)` | Mínimo, valor más probable y máximo. Exige min < max; la moda puede ser igual al mínimo o al máximo (versión 1.3). | (min + moda + max) / 3 | Juicio experto en tres puntos: pesimista, más probable, optimista. | `=RiskTriang(45, 50, 56)` |
| `RiskTriGen(P10, moda, P90, [p_inf], [p_sup])` | Valor en el percentil bajo, valor más probable y valor en el percentil alto. Los percentiles son 10% y 90% si no se indican. Desde la versión 1.2. | Media de la triangular que cumple esos percentiles | Juicio experto cuando el experto prefiere decir P10 y P90 en lugar de mínimo y máximo absolutos. | `=RiskTriGen(80, 100, 130)` |
| `RiskPert(min, moda, max)` | Igual que RiskTriang. Exige min < max; la moda puede ser igual al mínimo o al máximo (versión 1.3). | (min + 4 x moda + max) / 6 | Como la triangular, pero con menos peso en los extremos. Plazos y costos de proyectos. | `=RiskPert(80, 100, 150)` |
| `RiskStudentT(grados, [media], [escala])` | Grados de libertad (1 o más; se usa la parte entera, como en Excel). Media y escala opcionales (0 y 1): el valor es media + escala x t(grados). En @RISK se llama RiskStudent, y XLRisk acepta los dos nombres. Versión 1.3. | media (no existe con 1 grado de libertad: #N/A) | Como una normal, pero con colas más gruesas: rendimientos y errores de pronóstico con más extremos. | `=RiskStudentT(5)` |
| `RiskLogistic(media, escala)` | Media y parámetro de escala, como en @RISK. La desviación estándar es escala x PI / RAIZ(3). Versión 1.3. | media | Simétrica como la normal, con colas algo más gruesas. | `=RiskLogistic(100, 10)` |
| `RiskExtValue(alfa, beta)` | Ubicación (la moda) y escala de una Gumbel (valor extremo), como en @RISK. La desviación estándar es beta x PI / RAIZ(6). Versión 1.3. | alfa + 0.5772 x beta | El mayor de muchas observaciones: caudales máximos, carga pico, pérdida máxima. | `=RiskExtValue(100, 10)` |
| `RiskChiSq(grados)` | Grados de libertad. Versión 1.3. | grados | Suma de cuadrados de normales: positiva y asimétrica. Varianza 2 x grados. | `=RiskChiSq(8)` |
| `RiskIntUniform(min, max)` | Enteros mínimo y máximo, ambos incluidos. Versión 1.3. | (min + max) / 2 | Un entero al azar: número de equipos, personas o eventos. | `=RiskIntUniform(1, 6)` |
| `RiskGeometric(p)` | Probabilidad de éxito en cada intento. En @RISK se llama RiskGeomet, y XLRisk acepta los dos nombres. Versión 1.3. | (1 - p) / p | Cuántos intentos fallan antes del primer éxito. | `=RiskGeometric(0.25)` |
| `RiskNegBinomial(éxitos, p)` | Número de éxitos y probabilidad de éxito en cada intento. En @RISK se llama RiskNegbin, y XLRisk acepta los dos nombres. Versión 1.3. | éxitos x (1 - p) / p | Un conteo con más dispersión que un Poisson de la misma media: reclamos, accidentes, defectos. | `=RiskNegBinomial(5, 0.4)` |
| `RiskHistogrm(min, max, pesos)` | Rango o lista con el peso de cada barra. El rango min-max se reparte en tantas barras iguales como pesos. Versión 1.3. | centro de cada barra, ponderado | Cuando del dato solo tienes un histograma o una tabla de frecuencias. | `=RiskHistogrm(0, 100, {1, 2, 3, 2, 1})` |
| `RiskNormal(media, desv)` | Media y desviación estándar de la variable. | media | Variables simétricas alrededor de un valor. Puede dar negativos. | `=RiskNormal(10000, 1500)` |
| `RiskLogNorm(media, desv)` | OJO: desde la versión 1.4 depende del ajuste Lognormal parameters de la hoja XLRisk. Con @RISK (hojas nuevas) son la media y la desviación de la variable, igual que RiskLognorm en @RISK. Con LN (y en hojas XLRisk hechas antes de la 1.4) son la media y la desviación de LN(X), como en el XLRisk original. | media (ajuste @RISK) o EXP(mu + sigma^2 / 2) (ajuste LN) | Variables positivas con cola a la derecha: precios, tipo de cambio, ventas. | `=RiskLogNorm(3.75, 0.1)` |
| `RiskUniform(min, max)` | Mínimo y máximo. Todos los valores igual de probables. | (min + max) / 2 | Solo conoces el rango, sin un valor más probable. | `=RiskUniform(0.08, 0.12)` |
| `RiskDiscrete(valores, probabilidades)` | Dos rangos del mismo tamaño. Valores en cualquier orden (desde la versión 1.2); probabilidades que suman 1. | SUMAPRODUCTO(valores, probabilidades) | Escenarios con su probabilidad: bajo, base, alto. | `=RiskDiscrete(A2:A4, B2:B4)` |
| `RiskDUniform(valores)` | Un rango de valores, todos con la misma probabilidad. | promedio de los valores | Elegir al azar entre opciones igual de probables. | `=RiskDUniform(A2:A6)` |
| `RiskBernoulli(p)` | Probabilidad de que ocurra el evento (entre 0 y 1). | p | Evento que ocurre (1) o no (0): perder un cliente, aprobar un crédito. | `=RiskBernoulli(0.15)` |
| `RiskBinomial(n, p)` | Número de ensayos y probabilidad de éxito de cada uno. | n x p | Cuántos de n eventos independientes ocurren: clientes en mora de una cartera. | `=RiskBinomial(200, 0.04)` |
| `RiskExpon(media)` | Media de la variable. | media | Tiempo entre eventos: llegadas, fallas. | `=RiskExpon(12)` |
| `RiskGamma(alfa, beta)` | alfa = forma, beta = escala. | alfa x beta | Montos positivos asimétricos: siniestros, tiempos de servicio. | `=RiskGamma(2, 500)` |
| `RiskErlang(k, lambda)` | k = forma (entero), lambda = escala. Es una Gamma con forma entera. | k x lambda | Tiempo hasta que ocurren k eventos. | `=RiskErlang(3, 10)` |
| `RiskWeibull(alfa, beta)` | alfa = forma, beta = escala. | beta x GAMMA(1 + 1/alfa) | Vida útil y tiempo hasta falla de activos. | `=RiskWeibull(1.5, 1000)` |
| `RiskBeta(alfa, beta, [A], [B])` | alfa y beta = forma; A y B = mínimo y máximo (por defecto 0 y 1). | A + alfa / (alfa + beta) x (B - A) | Proporciones y tasas acotadas: tasa de conversión, porcentaje de recupero. | `=RiskBeta(2, 8)` |
| `RiskCumul(min, max, valoresX, probAcum)` | Curva acumulada por tramos. valoresX crecientes y dentro de (min, max); probAcum crecientes y con la misma cantidad de valores (si no, #VALOR! desde la versión 1.3). Rangos o listas. | media de la curva definida | Cuando el experto da percentiles: "10% de que sea menos de X". | `=RiskCumul(0, 100, B2:B4, C2:C4)` |
| `RiskPoisson(lambda)` | Promedio de eventos en el periodo. Desde la versión 1.2. | lambda | Cantidad de eventos en un periodo: reclamos, fallas, pedidos urgentes. | `=RiskPoisson(4)` |
| `RiskLognorm2(mu, sigma)` | Media y desviación de LN(X), siempre, como RiskLognorm2 en @RISK. No depende del ajuste de la hoja XLRisk. Desde la versión 1.2. | EXP(mu + sigma^2 / 2) | Modelos traídos de @RISK que usan RiskLognorm2. | `=RiskLognorm2(1.321, 0.040)` |
| `RiskTruncate([min], [max])` | Argumento extra de cualquier distribución. Limita sus valores; deja vacío un límite para no ponerlo. Respeta Latin Hypercube y RiskCorrmat, como en @RISK. Versión 1.4. | media de la distribución truncada | Variables que no pueden salir de un rango: una tasa que no baja de 0, una demanda con tope de capacidad. | `=RiskNormal(100, 30, RiskTruncate(0, ))` |
| `RiskShift(monto)` | Argumento extra de cualquier distribución. Suma el monto a cada valor. RiskTruncate se aplica después del desplazamiento, como en @RISK. Versión 1.4. | media + monto | Distribuciones que empiezan en un piso distinto de 0: un plazo de al menos 5 días. | `=RiskExpon(10, RiskShift(5))` |
| `RiskName("nombre")` | Argumento extra de cualquier distribución. Nombre del input en las tablas y los tornados; tiene prioridad sobre el rótulo de la fila. Versión 1.4. | no cambia el valor | Modelos traídos de @RISK, o inputs sin rótulo a su izquierda. | `=RiskNormal(10000, 1500, RiskName("Ventas"))` |
| `RiskStatic(valor)` | Argumento extra de cualquier distribución. Valor que muestra la celda fuera de la simulación, en lugar de la media. Versión 1.4. | el valor indicado | Que el modelo muestre el caso base del plan y no la media de la distribución. | `=RiskTriang(80, 100, 150, RiskStatic(100))` |
| `RiskOutput([nombre])` | Nombre opcional del output. Devuelve 0. Desde la versión 1.2. | 0 (no cambia la fórmula) | Marcar un output desde su fórmula, como en @RISK, sin usar Add Output. | `=RiskOutput("Utilidad") + (B2-B4)*B3-B5` |
| `RiskMean(celda)` | Celda output o input. Desde la versión 1.2. | media de la última simulación (#N/A si no hay) | Traer el resultado esperado a un reporte o dashboard. | `=RiskMean(B6)` |
| `RiskStdDev(celda), RiskMin(celda), RiskMax(celda)` | Celda output o input. Desde la versión 1.2. | desviación, mínimo y máximo de la última simulación | Mostrar la dispersión y el rango completo. | `=RiskMin(B6)` |
| `RiskPercentile(celda, p)  (alias RiskPtoX)` | p entre 0 y 1. Desde la versión 1.2. | valor en el percentil p | P5, P50, P95 para presentar el rango con cierta confianza. | `=RiskPercentile(B6, 0.05)` |
| `RiskTarget(celda, valor)  (alias RiskXtoP)` | Valor objetivo. Desde la versión 1.2. | probabilidad de quedar en el valor o por debajo | Probabilidad de pérdida (valor 0) o de no llegar a la meta. | `=RiskTarget(B6, 0)` |
| `RiskMedian(celda), RiskMode(celda)` | Celda output o input. Versión 1.3. | mediana; y la moda (el valor más frecuente o, si ninguno se repite, el centro del 5% de valores más juntos) | La mediana para presentar el resultado típico; la moda para ver dónde se concentra. | `=RiskMedian(B6)` |
| `RiskVariance(celda), RiskSkewness(celda), RiskKurtosis(celda)` | Celda output o input. Versión 1.3. | varianza, asimetría y curtosis de la última simulación. La curtosis es la de Excel (CURTOSIS): 0 para una normal; @RISK muestra 3 | Medir la dispersión y la forma de la distribución en un dashboard. | `=RiskVariance(B6)` |
| `RiskStdErrOfMean(celda)` | Celda output o input. Versión 1.3. | error estándar de la media: desviación / RAIZ(iteraciones) | Saber con qué precisión la simulación estimó la media. | `=RiskStdErrOfMean(B6)` |
| `RiskTrials(celda), RiskSample(celda, iteración)` | La iteración que quieres, de 1 a RiskTrials. Versión 1.3. | número de iteraciones con resultado; y el valor de esa iteración | Traer una iteración concreta a una celda, o contar cuántas terminaron bien. | `=RiskSample(B6, 1)` |
| `RiskSimtable(valores, [posición])` | Rango o lista con un valor por escenario. Se escribe como argumento de una función de riesgo. Versión 1.3. | el valor del escenario en uso (el primero si están todos) | Simular varios escenarios con una sola corrida: precio -10%, base, +10%. | `=RiskDiscrete(B2:B4, C2:C4) * RiskSimtable({0.9, 1, 1.1})` |
| `RiskCorrmat(matriz, posición)` | Se pone como ÚLTIMO argumento de otra función. matriz = rango de correlaciones; posición = fila de esa variable en la matriz. | no aplica | Hacer que dos o más supuestos se muevan juntos (precio y cantidad, ventas de dos productos). | `=RiskNormal(100, 15, RiskCorrmat($H$2:$I$3, 1))` |
| `RiskIsValidCorrmat(matriz)` | Rango de correlaciones. | VERDADERO o FALSO | Verificar que la matriz sea válida (simétrica, diagonal 1, semidefinida positiva). | `=RiskIsValidCorrmat(H2:I3)` |
| `RiskCorrectCorrmat(matriz)` | Rango de correlaciones. Se ingresa como fórmula matricial del mismo tamaño. | matriz corregida | Corregir una matriz que no es válida, con el menor cambio posible. | `=RiskCorrectCorrmat(H2:I3)` |
| `RiskSCorrel(rango1, rango2)` | Dos rangos del mismo tamaño. | correlación de Spearman | Medir la correlación de rangos entre dos series. | `=RiskSCorrel(A2:A101, B2:B101)` |
| `XLRiskVersion()` | Sin argumentos. | "1.4.0" | Confirmar qué versión del complemento está cargada. | `=XLRiskVersion()` |

## Configuración: la hoja XLRisk

| Ajuste | Valor inicial | Qué controla |
| --- | --- | --- |
| Seed | 0 | Semilla. Con 0 cada corrida usa números distintos. Con cualquier otro número la simulación se reproduce exacta. |
| Update Screen | FALSO | Actualizar la pantalla en cada iteración. Apagado es mucho más rápido. |
| Iterations | 1000 | Iteraciones. También se cambia desde la cinta. |
| Latin Hypercube | VERDADERO | Muestreo estratificado. Converge más rápido que el muestreo simple; conviene dejarlo activo. |
| Calculate data tables | FALSO | Recalcular las tablas de datos de Excel en cada iteración. Apagado desde la versión 1.2: las tablas de datos hacen la simulación mucho más lenta. |
| Macro before / after | (vacío) | Nombre de una macro a correr antes o después de cada iteración, o al terminar la simulación. |
| Overwrite previous results | FALSO | Con VERDADERO, la corrida reemplaza la última hoja de resultados en lugar de crear una nueva. La hoja conserva su nombre, así que las fórmulas de otras hojas que apuntan a ella siguen funcionando. Versión 1.3. |
| Scenario to run (RiskSimtable) | All | Con RiskSimtable en el modelo: All simula todos los escenarios, uno por uno; un número simula solo ese. Versión 1.3. |
| Lognormal parameters | @RISK | Qué significan los parámetros de RiskLogNorm. @RISK: media y desviación de la variable, como RiskLognorm en @RISK. LN: media y desviación de LN(X), como el XLRisk original. Las hojas XLRisk hechas antes de la versión 1.4 no tienen este ajuste y siguen con LN, así sus resultados no cambian. Versión 1.4. |
| RecalcOtherWorkbooks (opcional, desde 1.2) | no existe | Desde la versión 1.2, durante la simulación los demás libros abiertos dejan de recalcularse, lo que acelera mucho la corrida. Una celda con nombre RecalcOtherWorkbooks = VERDADERO vuelve al comportamiento anterior. |
| LegacyRnd (opcional) | no existe | Si agregas una celda con nombre LegacyRnd = VERDADERO, se usa el generador Rnd() de VBA del XLRisk original, para reproducir resultados antiguos. |

## Cómo leer los resultados

| Sección | Qué muestra |
| --- | --- |
| `Risk Outputs` | Los valores de cada output en cada iteración, junto con los inputs que los generaron. |
| Simulation Statistics | Media, mediana, moda, desviación estándar, varianza, curtosis, asimetría, mínimo, máximo, rango y conteo de iteraciones con error. Desde la versión 1.3 la moda es un número aunque ningún valor se repita. |
| `Risk Output Percentiles` | Tabla de percentiles de cada output (P5, P50, P95, etc.). |
| Calculate Percent Rank | Escribes un valor y te dice qué porcentaje de iteraciones quedó por debajo. Sirve para probabilidad de pérdida o de no llegar a la meta. |
| Correlations | Correlación de cada input con cada output. |
| Output Cumulative Distributions | Curva acumulada de cada output. |
| Output Distributions | Histograma de cada output. En Excel 2013 sale como gráfico de columnas. |
| `Risk Tornado Diagram` | Qué inputs mueven más cada output, ordenados por correlación. En la celda Select Output eliges el output. |
| Output Mean Tornado | Tornado en las unidades del output (soles, dólares): para cada input, cuánto cambia la media del output entre su decil más bajo y su decil más alto, y qué parte aproximada de la varianza explica. Es el gráfico que se lleva a comité. Desde la versión 1.2. Desde la 1.3 los dos tornados nombran cada input por el rótulo de su fila (el texto a su izquierda) o por el nombre definido de la celda; pon un rótulo a cada supuesto para que el gráfico se lea solo. |
| Scenario N of M | Con RiskSimtable, cada hoja de resultados dice qué escenario simuló, bajo los enlaces de navegación. Versión 1.3. |
| Results Summary | Enlace a la hoja Risk Summary de la corrida: una página por output con media, desviación, P5, P50, P95, probabilidad de quedar bajo 0 y la decisión GO o NO-GO contra la meta que escribas. Versión 1.4. |

### La hoja Risk Summary

Cada Run crea, junto a su hoja Risk Results N, la hoja Risk Summary N: una página horizontal lista para imprimir o pegar en una presentación, con una fila por output.

Las cifras son fórmulas sobre la hoja de resultados, así que al cambiar la meta o la probabilidad requerida la decisión se recalcula al instante, sin correr de nuevo.

Las metas, el Goal de cada output y la probabilidad requerida pasan solos a la corrida siguiente.

| Columna | Qué muestra |
| --- | --- |
| Required probability for GO | La probabilidad mínima de llegar a la meta para decir GO. Empieza en 90%; cámbiala en la celda B5. |
| Mean, Std. Deviation | Media y desviación estándar del output, las mismas de Simulation Statistics. |
| P5, P50, P95 | Percentiles 5, 50 y 95: el rango donde cae el 90% de las iteraciones y la mediana. |
| P(< 0) | Probabilidad de quedar bajo cero: la probabilidad de pérdida si el output es una utilidad o un VAN. |
| Goal | >= si la meta es llegar a un mínimo (utilidad, VAN, ventas); <= si es no pasar de un máximo (costo, plazo, deuda). |
| Target | La meta que escribes. Sin meta, la decisión queda vacía. |
| P(reach target) | Probabilidad de cumplir la meta según Goal, contada sobre las iteraciones. |
| Decision | GO (verde) si P(reach target) llega a la probabilidad requerida; NO-GO (rojo) si no. |

## Ejemplo: precio x cantidad

Precio 45 / 50 / 56 con probabilidades 25% / 50% / 25%; cantidad 8,000 / 10,000 / 12,000 con 30% / 50% / 20%; costo variable S/ 32; costo fijo S/ 150,000. Utilidad esperada exacta S/ 28,850 y probabilidad de pérdida exacta 35%. El libro de Excel trae el modelo armado.

1. Asegúrate de que XLRisk esté cargado (pestaña XLRisk en la cinta).
2. XLRisk > Setup. Se crea la hoja XLRisk.
3. Selecciona la celda Utilidad (C16) y pulsa Add Output. Nombre: Utilidad.
4. Opcional: selecciona C17 (Pérdida) y pulsa Add Output. Su media es la probabilidad de pérdida.
5. Iteraciones: 5000. En la hoja XLRisk pon una semilla, por ejemplo 2026.
6. Run. Compara la media de la hoja de resultados con el Chequeo exacto (columna F).

## Buenas prácticas y errores comunes

| Tema | Qué hacer |
| --- | --- |
| `RiskLogNorm: revisa el ajuste Lognormal parameters` | Desde la versión 1.4 una hoja XLRisk nueva usa la convención de @RISK: =RiskLogNorm(3.75, 0.1) simula una variable de media 3.75 y desviación 0.1. Un libro hecho antes conserva LN: ahí los parámetros son los de LN(X) (sigma = RAIZ(LN(1 + (s/m)^2)), mu = LN(m) - sigma^2/2). Si pasas un libro antiguo a la convención de @RISK, cambia el ajuste a @RISK y sus fórmulas a media y desviación de la variable. |
| `RiskTruncate en lugar de MAX y MIN` | `=MAX(0, RiskNormal(100, 30)) acumula probabilidad en 0 y cambia la media. =RiskNormal(100, 30, RiskTruncate(0, )) reparte esa probabilidad en el resto del rango, como @RISK.` |
| Triangular y PERT admiten la moda en un extremo | Desde la versión 1.3, RiskTriang(5, 5, 10) y RiskPert(5, 10, 10) funcionan: la moda puede ser el mínimo o el máximo. Solo se exige min < max. |
| `RiskSimtable: el mismo número de valores en todas` | Si el modelo tiene varias RiskSimtable, todas deben tener la misma cantidad de valores para correr todos los escenarios. Con la misma semilla, los escenarios se diferencian solo por el valor de RiskSimtable: las diferencias entre sus hojas de resultados son puramente del escenario. |
| Sobrescribir resultados y escenarios no se llevan bien | Con Overwrite previous results en VERDADERO, correr todos los escenarios reemplaza solo la hoja anterior y guarda una hoja por escenario. Si quieres comparar varias corridas con Compare Runs, deja la opción en FALSO. |
| `RiskDiscrete: probabilidades que suman 1` | Los valores pueden ir en cualquier orden desde la versión 1.2; las probabilidades deben sumar exactamente 1. |
| Una función de riesgo por celda | `XLRisk detecta los inputs buscando las funciones en las fórmulas. Pon cada distribución en su propia celda y referencia esa celda en el resto del modelo.` |
| Cuántas iteraciones | 1,000 para explorar; 5,000 a 10,000 para presentar. Si la media cambia mucho entre dos corridas con semillas distintas, faltan iteraciones. |
| Fija la semilla para presentar | Con una semilla fija, quien revise el modelo obtiene exactamente los mismos números. |
| Matrices de correlación | Deben ser simétricas, con 1 en la diagonal y coherentes entre sí. Verifica con RiskIsValidCorrmat y corrige con RiskCorrectCorrmat. |
| Show Samples apagado para revisar el modelo | Así cada función muestra su valor esperado y el modelo se ve como el caso base. |

## Autopruebas

El complemento trae 247 pruebas automáticas que verifican el generador aleatorio, el muestreo, una simulación completa, las distribuciones (incluidas las 8 de la versión 1.3), RiskLogNorm con los dos ajustes, RiskTruncate, RiskShift, RiskName y RiskStatic, las estadísticas en celda, el tornado en soles, los escenarios con RiskSimtable, Compare Runs, Swap Functions, la sobrescritura de resultados y la hoja Risk Summary contra valores exactos.

Para correrlas: Alt+F8, escribe XLRisk.xlam!XLRiskSelfTests en Nombre de la macro y pulsa Ejecutar. Desde una consola, build\selftest.ps1 las corre sin abrir Excel a mano y guarda un reporte CSV.

Tarda unos minutos. Abre un libro con cada prueba en PASS (verde) o FAIL (rojo). No guarda nada.

Conviene correrlas después de instalar una versión nueva.

## XLRisk frente a @RISK

| Capacidad | @RISK | XLRisk 1.4.0 |
| --- | --- | --- |
| Distribuciones | Más de 90 | 26 (ver hoja Funciones) |
| Latin Hypercube y correlaciones (Iman-Conover) | Sí | Sí |
| Semilla reproducible | Sí | Sí, desde la versión 1.1 |
| Histogramas, percentiles, tornado | Sí | Sí |
| Tornado en unidades del output (cambio en la media) | Sí | Sí, desde la versión 1.2 |
| Comparar corridas con curvas superpuestas | Sí | Sí, desde la versión 1.2 (Compare Runs) |
| Reemplazar funciones por valores para compartir (Swap) | Sí | Sí, desde la versión 1.2 |
| `RiskTrigen (triangular por percentiles)` | Sí | Sí, desde la versión 1.2 |
| `RiskOutput dentro de la fórmula` | Sí | Sí, desde la versión 1.2 |
| `RiskMean, RiskStdDev, RiskPercentile, RiskTarget en celda` | Sí | Sí, desde la versión 1.2 |
| `RiskMedian, RiskMode, RiskVariance, RiskSkewness, RiskKurtosis, RiskStdErrOfMean, RiskTrials, RiskSample` | Sí | Sí, desde la versión 1.3 |
| Escenarios en una corrida (RiskSimtable) | Sí | Sí, desde la versión 1.3 |
| Sobrescribir los resultados de la corrida anterior | Sí | Sí, desde la versión 1.3 |
| `RiskLognorm2 (parámetros de LN(X))` | Sí | Sí, desde la versión 1.2 |
| `RiskLognorm(media, desv) de la variable` | Sí | Sí, desde la versión 1.4 (hojas XLRisk nuevas; ajuste Lognormal parameters) |
| `RiskTruncate, RiskShift, RiskName, RiskStatic` | Sí | Sí, desde la versión 1.4 |
| Resumen de una página con la decisión GO o NO-GO contra una meta | Parcial (Quick Reports, sin decisión) | Sí, desde la versión 1.4 (hoja Risk Summary) |
| Simulación sin recalcular otros libros abiertos | Sí | Sí, desde la versión 1.2 |
| Ajuste de distribuciones a datos | Sí | No (próxima fase, ver ROADMAP.md) |
| Precio | US$ 2,900 a 3,500 por licencia | Gratis, código abierto (licencia MIT) |

@RISK es marca comercial de Lumivero. XLRisk es un proyecto independiente.
