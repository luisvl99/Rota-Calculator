# Generador de guardias — documentación técnica

> Para quien solo va a *usarlo*, está **`EMPEZAR AQUI.txt`**. Este documento es el de mantenimiento.

## Ficheros

| Fichero | Qué es |
|---|---|
| `GENERAR GUARDIAS.bat` | Lo que ejecuta el usuario. Busca Python, lo instala si hace falta, instala openpyxl y lanza el cálculo |
| `Opciones.txt` | Todos los ajustes, en texto plano y comentados. Sustituye a la línea de órdenes |
| `guardias.py` | El programa |
| `comprobar.py` | Auditor **independiente**: relee un Excel ya hecho, con código escrito aparte, y verifica las restricciones. Para auditar un cuadrante retocado a mano |

> **`comprobar.py` no comparte código con `guardias.py` a propósito.** Todo su valor está en haberse escrito aparte: si importara las funciones del generador heredaría sus mismas suposiciones y dejaría de ser una segunda opinión. Vuelve a resolver los colores, a localizar la rejilla y a contar las guardias por su cuenta, aunque se parezca. Si hay que tocar los dos, tóquense por separado y a propósito.
| `EMPEZAR AQUI.txt` | Guía de tres pasos para quien no toca código |

Todo tiene que estar en la misma carpeta que el Excel.

### Desde la línea de órdenes (opcional)

`Opciones.txt` cubre el uso normal. Si hace falta, todo se puede forzar por argumentos, que tienen prioridad sobre el fichero (`--partir-de-cero` no la tenía: `aplicar_opciones` lo pisaba sin mirar, al revés que el resto de opciones. Corregido):

```bash
python guardias.py --hoja "Septiembre" --dry-run
python guardias.py --verdes 1.2 --iter 1000000 --reinicios 8
python guardias.py --sobrescribir          # escribir sobre el original, con copia
python guardias.py --partir-de-cero        # ignorar los 1 que ya haya
python guardias.py --separacion 2          # fijar la separación (desactiva el relajado)
python comprobar.py "Provisional.xlsx" Agosto
python comprobar.py "Provisional - AGOSTO.xlsx" Agosto 2   # auditar un mes relajado
python comprobar.py --help
```

### El nombre del fichero de salida

`nombre_salida()` le pega al Excel de entrada el sufijo ` - <MES>`: `Provisional.xlsx` → `Provisional - AGOSTO.xlsx`. Si el Excel de entrada **ya trae ese sufijo** —que es justo lo que pasa al retocar, porque al usuario se le dice que ponga el cuadrante generado en `FICHERO EXCEL`— no se encadena otro: se quita el que trae y se vuelve a poner. Sin eso, el segundo retoque salía como `Provisional - AGOSTO - AGOSTO.xlsx` y el tercero peor.

La consecuencia es que al retocar la salida coincide con la entrada, y entonces entra la rama de `main()` que hace **copia de seguridad con fecha y hora** antes de escribir. El informe del retoque anterior también se conserva (`Informe Agosto (anterior AAAAMMDD-HHMMSS).txt`): la lista de cambios es lo único que hay que comunicar a la gente, así que aplastarla dejaba sin rastro de lo ya avisado.

---

## 1. El .bat

Busca Python en cuatro sitios, por orden: `py -3`, `python`, `python3`, y las rutas típicas de instalación «solo para mí» (`%LOCALAPPDATA%\Programs\Python\Python3*`).

La detección **no** se hace con `where python` ni mirando el código de salida, sino ejecutando `python -c "print(42)"` y comprobando que la salida sea exactamente `42`. Es a propósito: Windows 10/11 trae un *App Execution Alias* llamado `python.exe` que no es Python — al invocarlo abre la Microsoft Store. Con la comprobación de salida ese señuelo se descarta solo.

Si no hay Python, pide confirmación y prueba primero `winget install --scope user`, y si winget no existe o falla, descarga el instalador oficial de python.org y lo lanza con `/quiet InstallAllUsers=0 PrependPath=1`. Ninguna de las dos vías necesita administrador. Tras instalar no releva la sesión de `cmd` —el PATH nuevo no estaría visible— sino que vuelve a buscar, incluidas las rutas de instalación directas.

El fichero está en **CRLF y UTF-8 sin BOM**: un BOM al principio de un `.bat` hace que `cmd` falle en la primera línea. Lleva unas pocas tildes (`Ábrelo`, `automáticamente`, `informática`), todas en líneas posteriores al `chcp 65001` de la línea 3, que es lo que hace que se vean bien. Si algún día se añade texto acentuado **antes** de esa línea, saldrá como `Ã`.

### Codificaciones

Es el detalle aburrido que rompe las cosas en Windows, así que está cubierto por los cuatro lados:

- El `.bat` hace `chcp 65001`, y además `guardias.py` llama a `SetConsoleOutputCP(65001)` por si alguien lo lanza desde un `cmd` suelto. Sin eso, un apellido con tilde revienta la salida.
- `Opciones.txt` se lee probando **UTF-8, luego cp1252 y luego latin-1**. El Bloc de notas moderno guarda en UTF-8, pero el de versiones antiguas guarda en ANSI, y no se puede dar por hecho cuál usarán.
- Da igual que escriban `MÁXIMA` o `MAXIMA`, `SÍ` o `SI`: las claves y los valores se normalizan quitando tildes antes de compararlos. Por eso las claves internas del código (`"MAXIMA"`, `"AUTOMATICO"`, `"deberia"`…) **van sin tilde a propósito** — si se acentúan, dejan de coincidir.
- `Opciones.txt`, `EMPEZAR AQUI.txt` y los informes se escriben en UTF-8 **con BOM** y saltos CRLF, que es lo que el Bloc de notas detecta sin ambigüedad.

---

## 2. Cómo lee el Excel

Nada está escrito a mano en el código: la estructura se detecta sola, para que sirva igual en septiembre, octubre y los que vengan.

| Qué | Cómo lo encuentra |
|---|---|
| Rejilla de días | Busca la fila con `1, 2, 3, …` consecutivos (28 o más) |
| Nombres | Columna inmediatamente a la izquierda del día 1 |
| Cupo mensual | Columna a la izquierda de los nombres |
| Días de la semana | Fila de letras `L M X J V S D` encima de los números. Si no existe (como en Junio), lo deduce de la fecha real |
| Médicos | Filas hacia abajo hasta la primera que **empiece** por `TOTAL`, `DEBER`, `SUMA` o `SUGERENC` (tolera 3 filas en blanco) |
| Columnas de bloques | Lee las cabeceras. El primer grupo es *ESTE MES*, el segundo *HASTA AHORA* |

Comparar por `startswith` y no por igualdad es intencionado: con igualdad, una fila rotulada `TOTAL GUARDIAS MES` no cerraba la lista y se colaba como si fuera un médico más, con su cupo y todo.

**Los nombres son la clave de unión** entre meses, así que dos filas con el mismo nombre en una hoja son un error duro: se fusionarían sin avisar y el arrastre del mes anterior se perdería. Y si alguien de la hoja actual no aparece en ningún mes anterior, sale un aviso — suele ser gente nueva, pero también es lo que pasa cuando un nombre está escrito distinto en otra hoja (una tilde, un espacio de más).

Si la rejilla empieza en la **columna A** no hay dónde leer los nombres, y sin comprobarlo openpyxl reventaba con un `Row or column values must be at least 1` que no le dice nada a nadie. Ahora se detecta y se explica.

### Los colores

Excel guarda un relleno de tres formas distintas —RGB directo, color de tema con un *tinte*, o color indexado—. El script resuelve las tres a un RGB real y luego lo clasifica **por tono (matiz HSV)**, no comparando códigos concretos:

- **Verde** (matiz 80°–175°) → preferencia, *sí* puede trabajar.
- **Blanco o gris muy claro** (saturación < 12%) → sin color, libre.
- **Cualquier otro color** → bloqueado.

Esto es deliberado: en las hojas hay **cuatro verdes distintos** (`00FF00`, `00B050`, `70AD47`, `00843B`, algunos con tinte) y **siete rosas/magentas distintos**. Comparar códigos exactos habría fallado; el tono no.

Cada ejecución imprime **la lista completa de colores encontrados y qué ha decidido con cada uno**. Es la red de seguridad: si algún día alguien usa un color raro y se clasifica mal, se ve ahí.

### Festivos

Un **festivo** es un día cuya celda en la **fila de las letras** está pintada de **rojo**. El **prefestivo** se deduce solo: la víspera. También se pueden escribir a mano en `Opciones.txt`, y entonces mandan sobre lo pintado.

Las hojas que no sigan esa convención —normalmente meses viejos rellenados a mano— se declaran en `Opciones.txt`, no en el código:

```
FESTIVOS DE ESTE MES    = 15, 25
FESTIVOS DE OTROS MESES = Enero 26: 1, 6; Mayo 26: 1
```

La segunda importa para el **histórico**: el reparto equilibrado cuenta por bloques, y una guardia en festivo no cuenta igual que una en jueves, así que si un mes anterior tenía un festivo sin marcar, el acumulado sale torcido. El nombre de la hoja se busca sin distinguir mayúsculas ni espacios de más, porque en el libro real hay una pestaña llamada `Julio 26 ` con un espacio final que nadie ve.

`FESTIVOS_MANUALES` y `FECHA_HOJA_MANUAL` siguen existiendo en el código pero **arrancan vacíos**: son datos de un hospital concreto, no del programa, y tenerlos ahí dentro era lo que impedía que esto se pudiera publicar tal cual.

Si el día 1 del mes siguiente es festivo, el último día de este mes es prefestivo → `ULTIMO_DIA_ES_PREFESTIVO`.

Para una hoja llamada solo `Agosto` —sin año— y **sin** fila de letras, el programa no puede deducir los días de la semana. Se arregla con `AÑO = 2026` en `Opciones.txt`.

Festivo y prefestivo son **bloques propios**: un festivo en jueves no cuenta como jueves.

### El histórico

El acumulado «hasta ahora» **no se lee de las fórmulas del Excel**: se recalcula desde cero recorriendo todas las hojas anteriores. Es a posta — las fórmulas de `Julio 26` están cruzadas: `AH25` suma la fila 26, `AP25` suma `AH29` en vez de `AH25`, y las filas 25 a 29 están todas mal encadenadas. Recalcular lo evita, y además hace que el encadenado de meses funcione solo.

Las hojas anteriores que **no son un mes** (portadas, plantillas, resúmenes anuales) se saltan con un aviso en vez de reventar. El mes anterior con el que se enlaza la separación es la última hoja anterior que *sí* se haya podido leer, no la inmediatamente anterior: con una pestaña de por medio, ese enlace se perdía sin avisar.

---

## 3. Las restricciones duras

Se garantizan por construcción y luego se **vuelven a comprobar una a una** sobre el resultado. Si alguna fallara, no se escribe nada.

1. **Colores** — ninguna guardia en celda coloreada (los verdes valen).
2. **Cobertura** — entre 2 y 3 médicos cada día.
3. **Cupo** — cada médico hace exactamente el número de su columna.
4. **Unos escritos a mano** — se respetan. Si un `1` está sobre celda coloreada, manda el `1` y avisa. Los marcados con **letra verde** son guardias pactadas y no se mueven ni recalculando el mes entero (ver 3a).
5. **Separación de 3 días** — un `1` el día 7 impide el 8 y el 9, **enlazando con el mes anterior**. Es la única que cede: si el mes no tiene solución con 3, baja sola a 2 y luego a 1, avisando (ver más abajo).

#### La excepción de la regla 5, y por qué hay que verla

Un `1` escrito a mano que choque con el final del mes anterior **se respeta**: manda el usuario. El problema era *cómo* se implementaba. La colisión se borraba de `arrastre` (lo que está prohibido de verdad) y **también** de `arrastre_ideal` (lo que se considera apretado), así que a partir de ahí el día era invisible: `verificar()` no lo veía, `pares_apretados()` tampoco, y el programa acababa imprimiendo

```
OK  5. nadie repite antes de 3 días (ni enlazando con el mes anterior)
```

con dos guardias en días consecutivos. Un «OK» falso en la regla que el programa promete comprobar una por una es peor que una excepción; `comprobar.py`, que no sabe nada de excepciones, lo cazaba y los dos programas se contradecían.

Ahora la excepción vive en un tercer conjunto, `arrastre_perdonado`: sale de `arrastre` (por eso se permite) pero **sigue en `arrastre_ideal`** (por eso se reporta). El día aparece en la lista de apretadas, en pantalla y en el informe, y la línea de comprobación se convierte en `OK* 5 … SALVO n guardias que escribiste a mano`.

Como los días perdonados son fijos, siempre están colocados, así que el `PENAL_APRETADO` que ahora suman es un desplazamiento constante y no distorsiona la búsqueda.

Antes de buscar comprueba que el problema *tenga* solución (con una programación dinámica que calcula, para cada médico, el máximo de guardias que le caben respetando colores y separación). Si alguien necesita 4 pero solo le caben 3, lo dice y para.

### Los días que se desbordan

Las comprobaciones anteriores miran a cada médico por su cuenta y a cada día por el suyo, así que se les escapaba el caso que más da la lata: **varios médicos obligados el mismo día**.

`Problema.dias_forzados(i)` calcula los días que aparecen en *todos* los repartos válidos de un médico. Un `1` escrito a mano lo es por definición; y además, si al quitarle un día ya no le caben sus guardias, ese día también es obligatorio aunque no esté escrito — no hay ningún reparto suyo que lo esquive. Se comprueba quitando cada día y volviendo a llamar a `max_guardias`: O(días²) por médico, unos 8 ms para el mes entero.

Si en un día coinciden más obligados que `MAX_POR_DIA`, **no hay solución**, y da igual la `VARIANTE` y la `CALIDAD`. Es justo lo que pasaba en Agosto: tres `1` a mano el día 3 y un cuarto médico que, con sus colores y la separación de 3 días, solo tenía tres repartos posibles y los tres pasaban por el día 3. El programa se limitaba a buscar en vano y luego sugería cambiar `CALIDAD` o `VARIANTE`, que es lo único que no lo arregla. Ahora lo dice en tres décimas de segundo, con los nombres y con qué tocar.

También se comprueba lo evidente que faltaba: **más `1` escritos a mano en un día que el máximo de ese día**.

### Bajar la separación como último recurso

Cuando el mes no sale, la separación de 3 días suele ser el cuello de botella, así que el programa la baja **sola**: prueba con 3, luego con 2, luego con 1, y para en cuanto encuentra solución. Cada bajada sale por pantalla en letras grandes, y al final se listan una a una las guardias que han quedado juntas — también en el `Informe <Mes>.txt`, que es lo que sobrevive a cerrar la ventana.

El nivel *k* prohíbe los *k−1* días siguientes: 3 es lo de siempre (el 7 impide el 8 y el 9), 2 impide solo el día siguiente, y 1 no impide nada.

**Relajar no es barra libre.** Si al bajar a 2 se dejara al optimizador a su aire, repartiría pares apretados por todo el mes: le salen gratis y le ayudan a cuadrar la equidad. Por eso la separación baja como restricción **dura** pero cada pareja por debajo de 3 días cuesta `PENAL_APRETADO` (200, muy por encima de la equidad, que se mueve entre 25 y 60, y muy por debajo de la penalización de cobertura, 5000). Resultado: se aprietan las mínimas, y solo donde de verdad hacen falta. En Agosto, **una**.

El término va en `Estado.blando()`, no solo en `coste()`, para que al comparar soluciones que ya son válidas también gane la que menos parejas apretadas tenga.

El contador es incremental, como el resto: `Estado` guarda `vec_ideal` (la máscara de ±1, ±2) además de `vec` (la de la separación en uso), y al poner o quitar un día cuenta los bits que se solapan con lo que el médico ya tiene. Se cuentan **todas** las parejas, no solo las consecutivas: con separación 1, los días 5, 6 y 7 son tres parejas apretadas, no dos.

Si el motivo de que no haya solución **no** depende de la separación —cuatro unos a mano el mismo día, un cupo que no cuadra con la cobertura, demasiado color— no se reintenta nada: bajarla no lo arreglaría. `revisar()` devuelve `ErrorRevision(texto, por_separacion)` justo para poder distinguirlo.

`comprobar.py` acepta el nivel como tercer argumento (`python comprobar.py "Provisional - AGOSTO.xlsx" Agosto 2`). Sin él exige 3 y marcará como fallo lo que el generador relajó a propósito, que es justo lo que se quiere para auditar de verdad; cuando eso pasa, imprime la orden exacta con la que repetir la auditoría al nivel bueno. **No** se autodetecta el nivel leyendo la salida del generador: eso sería fiarse de lo que hay que auditar.

Además imprime el **hueco más pequeño** que trae el cuadrante, que es la forma rápida de ver a qué nivel se generó sin tener que acordarse.

### Cuando aun así no sale

Si las comprobaciones previas pasan pero la búsqueda no encuentra nada, `diagnostico_fallo()` coge el intento que **menos** incumplió la cobertura (`recocido` y `resolver` lo devuelven ahora como tercer valor, `casi`) y dice qué días quedaron mal, cuánta gente había y cuáles eran a mano. Si fallan muchos días a la vez, lo que se ha quedado corta es la búsqueda, y ahí sí toca subir `CALIDAD`.

### El caso de la hoja ya rellena

Si se ejecuta sobre una hoja que **ya tiene los 1 puestos** —por ejemplo el Excel generado el mes pasado— esos 1 se leen como escritos a mano, y por la regla 4 son intocables. El resultado sale idéntico y cambiar `VARIANTE` no hace nada.

Es una trampa fácil de pisar, así que está detectada: si los 1 existentes cubren ≥90% del cupo, sale un aviso en grande explicándolo y diciendo que se ponga `RESPETAR LOS UNOS YA ESCRITOS = NO`.

---

## 3a. El color de letra de los `1`

Un `1` en la hoja no dice de dónde viene, y eso importa: una guardia pactada con una persona no es lo mismo que una que ha colocado el programa. El **color de la letra** lo distingue, y se lee igual en todos los modos:

| Letra del `1` | Qué significa | Qué hace el programa |
|---|---|---|
| **Verde** | pactada a mano | **intocable siempre** (`fijo`) |
| **Rojo** | veto: al final no puede | la quita, y bloquea ese día |
| Negra (o sin tocar) | la puso el programa | recolocable |

La regla importante: **`RESPETAR LOS UNOS YA ESCRITOS` manda solo sobre los `1` sin marcar.** Las verdes se respetan aunque se ponga `NO`. Eso es lo que hace utilizable el recálculo completo de una hoja ya resuelta: antes, `NO` se llevaba por delante también los acuerdos, así que había que elegir entre no poder recalcular nada o perderlos.

El rojo y el verde de la letra se resuelven con `color_de_fuente`, hermana de `color_de_celda`: RGB directo, color de tema con tinte o indexado, y luego `es_rojo` / `es_verde` por matiz. Resolver el tema no es opcional: la letra normal de estas hojas no es `FF000000` sino **tema 1**, y sin resolverlo no habría forma de distinguirla de una marca.

Ojo con no confundir los dos verdes: el verde de **relleno** es una preferencia (esa persona *querría* trabajar ese día) y lo clasifica `clasificar()`; el verde de **letra** sobre un `1` es un acuerdo cerrado. Son cosas distintas y conviven sin problema en la misma celda.

Al escribir, el verde se conserva tal cual, así que los acuerdos siguen marcados en la hoja de salida y valen para la siguiente pasada. El rojo del `1` vetado se borra junto con su valor, para que una segunda ejecución no lo lea otra vez como veto.

---

## 3b. Modo retoque: arreglar un cuadrante ya hecho

Situación: el mes ya está resuelto y repartido, y entonces alguien dice que el día 17 no puede — un día que nadie había tachado en el Excel. Rehacer el mes entero movería decenas de guardias que ya se habían comunicado, así que lo que hace falta es cambiar **lo mínimo**.

**Cómo se marca:** se escribe ese `1` con **letra roja**. Nada más. Si la hoja tiene algún `1` en rojo, el programa entra solo en modo retoque y lo dice en grande.

El rojo de la letra se resuelve igual que los rellenos (`color_de_fuente`, hermana de `color_de_celda`): RGB directo, color de tema con tinte o indexado, y luego `es_rojo` por matiz. Hace falta porque la letra normal de estas hojas no es `FF000000` sino **tema 1**, que también hay que resolver para no confundirla con el rojo.

### Qué cambia respecto a una ejecución normal

| | Normal | Retoque |
|---|---|---|
| Los `1` en verde | intocables | **intocables** |
| Los `1` sin marcar | intocables (dura 4) | movibles, pero **pegajosos** |
| Día vetado | — | fuera de `avail`: esa persona ya no puede |
| Punto de partida | reparto aleatorio | **el cuadrante que ya hay** |
| Qué se minimiza | equidad | **celdas tocadas**, y luego equidad |

Salvo las verdes, ningún `1` puede quedarse clavado: si lo estuvieran todos, no habría margen para recolocar y el retoque fallaría en cuanto hiciera falta una cadena. En vez de eso, apartarse del cuadrante de partida cuesta `PENAL_CAMBIO` (150) por celda — por encima de cualquier mejora de equidad posible (que se mueve entre 25 y 60) y por debajo de `PENAL_APRETADO` (200), para que nunca compense apretar a alguien con tal de ahorrarse un cambio.

`Estado.cambios` lleva la cuenta incremental: `previo_mask[i]` es el reparto de partida en bits, y poner o quitar un día suma o resta 1 según estuviera o no. Empieza valiendo «todas las guardias previas» porque aún no hay nada colocado, y baja a medida que cada una vuelve a su sitio.

**El truco del arranque:** `solucion_inicial` pasa `previo[i]` como *forzados* a `dias_aleatorios`. A quien no le afecta el veto le salen exactamente sus días de siempre; al vetado, los suyos más uno nuevo. O sea que la solución inicial ya está a una celda por veto de la de partida, y el recocido solo tiene que cuadrar la cobertura.

### La separación se hereda

Si el mes se generó relajando la separación a 2, retocarlo exigiendo 3 obligaría a deshacer guardias que ya se habían dado por buenas. En Agosto eso era la diferencia entre **8 celdas y 2**. Por eso `separacion_del_cuadrante()` mide el hueco más pequeño que ya trae la hoja —medido sobre lo escrito, antes de filtrar por colores— y el retoque arranca ahí.

### Lo que sale

Por pantalla y en el informe, la lista de qué se mueve y de quién: es lo único que hay que comunicar. En el Excel, las guardias nuevas salen en **azul y negrita**, y al `1` vetado se le quita el valor y el rojo, para que una segunda pasada no vuelva a leerlo como veto.

Con los dos vetos de Agosto el resultado fueron 2 celdas —un día nuevo para cada uno, 25 médicos sin tocar—, que es **el mínimo demostrable**: por fuerza bruta, con 0 y con 1 celda no hay ninguna solución válida, y de 2 celdas hay exactamente tres, de las que el programa eligió la de mejor equidad.

Cuando no hay un arreglo tan directo, encadena: un veto difícil salió con «Surname17 coge el 6, Surname11 se va del 6 al 7, Surname27 del 2 al 5, Surname10 coge el 2». Esa cadena es justo lo que cuesta encontrar a mano.

---

## 4. Los objetivos blandos

### Equidad porcentual

Para cada médico *i* y cada bloque *b*:

```
objetivo_ib = T_i × p_b
```

`T_i` es su total acumulado (incluido este mes) y `p_b` la fracción global del bloque *b*. Se minimiza la suma de `(real − objetivo)²`.

Traducido: quien hace 4 guardias al mes acumula más findes que quien hace 2, pero **el mismo porcentaje**. El informe muestra, entre paréntesis, la desviación de cada uno.

### Preferencias verdes

Cada guardia en verde resta `BONUS_VERDE` del coste. `Opciones.txt` lo expone como NINGUNA/BAJA/NORMAL/ALTA/MÁXIMA → 0 / 0,15 / 0,35 / 0,80 / 1,50.

Con los datos de agosto: 24-27 de las 83 guardias caen en verde según la variante. El máximo teórico, ignorando el resto de restricciones, son 46.

---

## 5. Ojo con esto: la cobertura de los findes

Si se deja que el optimizador reparta libremente los días de 2 y de 3, **pone 2 médicos en todos los findes y 3 entre semana**, sin excepción.

No es un fallo. Como se minimiza una *varianza*, y cuantas menos guardias haya en un bloque menos se pueden desviar, al optimizador le sale rentable **encoger el bloque más difícil de repartir** — que es justo el finde, porque es cuando menos gente está libre. Es un sesgo estructural del objetivo, no del código.

Como en un hospital suele quererse lo contrario, viene fijado a 3 en `Opciones.txt`. Cuesta unos 6 puntos de equidad y obliga a que 10 días entre semana se queden con 2.

**Alternativa más fina:** si se añade una fila `Debería` a la hoja (como la de Junio), sus números mandan sobre todo lo demás y se controla día a día.

Esa precedencia es útil pero **invisible**, y era una trampa de verdad: una hoja hecha duplicando Junio o Julio hereda la fila sin que nadie se dé cuenta, y entonces el programa anunciaba por pantalla `findes y festivos: 3 médicos`, usaba otra cosa, y al no salir el mes culpaba a `Opciones.txt` de una cobertura que el usuario no había pedido. Ahora, cuando la fila existe:

- sale un aviso diciendo cuántos días fija,
- se listan los días concretos en los que **contradice** a `Opciones.txt`,
- y si el mes no tiene solución, el diagnóstico apunta a la fila en vez de al fichero de opciones.

`comprobar.py` también la comprueba por su cuenta: si la hoja la trae, exige que cada día tenga exactamente lo que pide (recortado a `[MIN_POR_DIA, MAX_POR_DIA]`, porque pedir 4 cuando el máximo son 3 no es alcanzable).

---

## 6. Cómo funciona la búsqueda

Python puro, sin dependencias de optimización, para poder probarlo entero antes de entregarlo.

**La idea clave:** las restricciones de cada médico por separado (cupo exacto, colores, unos fijos, separación) se mantienen **siempre** como invariante — ninguna jugada puede romperlas. Lo único que puede estar mal durante la búsqueda es el número de médicos por día, penalizado fortísimo.

1. **Solución inicial.** A cada médico se le reparten sus días con una programación dinámica que garantiza que salen *exactamente* los que le tocan. Aleatoria, con sesgo hacia los verdes.
2. **Recocido simulado.** Dos jugadas: *mover* una guardia de día, o *intercambiar* dos médicos sus días (esto último no altera la cobertura; sirve para afinar al final). Se aceptan empeoramientos con probabilidad decreciente.
3. **Pulido final** aceptando solo mejoras.

Cuatro intentos desde puntos de partida distintos, se queda el mejor. Unos 10 segundos.

**El truco de rendimiento:** evaluar la equidad debería costar 27 × 6 operaciones por jugada. Desarrollando el cuadrado,

```
Σᵢ (C_ib − T_i·p_b)²  =  A_b − 2·p_b·B_b + p_b²·K
```

con `A_b = Σᵢ C_ib²`, `B_b = Σᵢ C_ib·T_i` y `K = Σᵢ T_i²` (constante, porque `T_i` no depende del reparto). Los tres acumuladores se actualizan en tiempo constante al mover una guardia, así que cada jugada cuesta 6 operaciones en vez de 162. Eso es lo que permite 1.600.000 jugadas en Python puro en 10 segundos.

---

## 7. Parámetros

Los de uso corriente están en `Opciones.txt`. Los demás, arriba de `guardias.py` en la sección `1. CONFIGURACIÓN`:

| Parámetro | Qué hace |
|---|---|
| `MIN_POR_DIA`, `MAX_POR_DIA` | 2 y 3 |
| `PESO_BLOQUE` | Sube el de un bloque para que se reparta más estricto |
| `NORMALIZACION_EQUIDAD` | `"none"` (actual) o `"per_doctor"`, que divide por `T_i` y favorece a quien hace pocas guardias |
| `FESTIVOS_MANUALES`, `FECHA_HOJA_MANUAL` | Vacíos; los rellena `Opciones.txt` |
| `NIVEL_VERDES`, `NIVEL_CALIDAD` | Qué significa cada palabra de `Opciones.txt` |
| `SEMILLA` | Base a la que `VARIANTE` suma 7919 × n |
| `SEPARACION_IDEAL` | La separación normal: 3 días |
| `RELAJAR_SEPARACION` | Bajarla sola a 2 y a 1 si el mes no sale |
| `PENAL_APRETADO` | Lo que cuesta cada pareja por debajo de la normal (200) |
| `PENAL_CAMBIO` | Lo que cuesta, al retocar, cada celda que se aparta del cuadrante previo (150) |

---

## 8. Para el mes que viene

1. Duplica la hoja, pon las letras `L M X J V S D` y los números de día.
2. Pinta los colores y los cupos de la columna A.
3. Pinta de rojo, en la fila de las letras, los días festivos.
4. **Si la hoja de la que has copiado tenía una fila `Debería`, decide qué haces con ella**: o la ajustas a este mes, o la borras. Si la dejas como estaba, manda ella y no `Opciones.txt` (el programa avisa, pero más vale no tener que leerlo).
5. Comprueba que el número de columnas de día cuadra con los días que tiene el mes. Si no hay fila de letras, el mes se deduce del nombre de la hoja y un desajuste se detecta y se explica; con fila de letras, no hay forma de saberlo.
6. Cambia `MES` en `Opciones.txt`.
7. Doble clic en `GENERAR GUARDIAS.bat`.

El histórico se encadena solo: coge todas las hojas anteriores a la que se le pida, saltándose las que no sean un mes. Las columnas *HASTA AHORA* de PREFESTIVOS y FESTIVOS ya están en la hoja de Agosto y se rellenan solas.

Y para quedarse tranquilo, el auditor independiente sobre lo que haya salido:

```bash
python comprobar.py "Provisional - SEPTIEMBRE.xlsx" Septiembre
```
