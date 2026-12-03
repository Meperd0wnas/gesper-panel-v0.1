# Decisiones técnicas — Panel GESPER (Office Add-in)

Registro de las decisiones tomadas al preparar el repositorio para desarrollo incremental del Add-in. No repite lo obvio ni lo ya evidente en el código; solo lo que hubiera sido razonable resolver de otra forma.

## 1. Framework: ninguno (se mantiene la decisión previa)

El proyecto ya traía la decisión, documentada en `INSTRUCCIONES.md`, de no usar React/Vue/webpack ni paso de compilación: HTML + CSS + JavaScript nativo, servido tal cual por un servidor HTTPS propio (`server.js`). Se mantiene esa decisión — no se encontró un problema técnico real que la justifique cambiar, y el propio motivo original ("que lo pueda mantener una sola persona sin herramientas adicionales") sigue vigente para un equipo de ~5 usuarios internos.

Lo que sí cambia es **cómo se organiza** ese JavaScript: antes vivía entero dentro de un único `<script>` en `taskpane.html` (~640 líneas mezclando UI, mapeo de celdas y llamadas a Office.js). Ahora se reparte en módulos ES nativos del navegador (`<script type="module">`), sin ningún bundler. Excel de escritorio (WebView2 en Windows, Safari en Mac) soporta módulos ES nativos, así que esto no reintroduce un paso de compilación.

## 2. Estructura de carpetas

Se adaptó la referencia conceptual del enunciado (components/services/hooks/...) a un proyecto sin framework y sin componentes reutilizables tipo React:

```
src/
  taskpane.html        # shell: HTML + CSS + <script type="module">
  config/cellMap.js     # mapeo de negocio: direcciones de celdas del libro
  services/excelService.js  # única capa que llama a Office.js
  app/
    state.js            # estado de la sesión del panel (en memoria)
    render.js           # construcción del HTML de cada pantalla
    main.js             # arranque, eventos, orquestación
  utils/format.js        # funciones puras (formato, parseo, validación)
```

No se crearon `hooks/`, `pages/` ni `components/` porque no hay un framework de componentes: cada "pantalla" es una función de `render.js` que escribe HTML en un `<div>` fijo del shell. Si en el futuro el panel crece lo suficiente como para justificar React u otro framework, esta carpeta `app/` es el punto natural de reemplazo — `services/` y `config/` no deberían necesitar cambios.

## 3. Capa de integración con Excel

Toda llamada a `Excel.run` vive en `src/services/excelService.js`. La UI (`app/render.js`, `app/main.js`) nunca llama a Office.js directamente: pide una lectura, una escritura o una navegación, y esa capa es la única que sabe que existe `Excel.run`, `ctx.sync()`, `Range.load()`, etc.

Motivo concreto, no solo estilístico: la lógica de negocio de más riesgo — "nunca escribir sobre una celda con fórmula" — es una función pura (`hasFormula` en `utils/format.js`) que se puede probar con Node normal, sin un Excel real. Si esa comprobación hubiera quedado inline dentro de la llamada a `Excel.run`, no habría forma de probarla sin abrir Excel.

## 4. Manejo de errores

Cada pantalla se pinta dentro de su propio `try/catch` (`pintaTodo()` en `render.js`): si una pantalla falla al pintarse (por ejemplo, porque el libro no tiene una hoja que esa pantalla espera), las demás pantallas se siguen pintando con normalidad. Esto ya existía en el mockup original y se conservó tal cual al modularizar.

Los errores de comunicación con Excel (lectura, escritura, navegación) se capturan en `app/main.js` y se muestran en el pie de página (`foot()`), nunca como una excepción no controlada.

## 5. Manejo de estado

Un objeto mutable simple (`app/state.js`), sin librería de estado. Es proporcional al tamaño real del proyecto (un panel de tareas, ~5 usuarios internos, sin necesidad de sincronizar estado entre pestañas o componentes independientes). La fuente de verdad sigue siendo el libro de Excel; el estado en memoria es una caché de la última lectura.

## 6. Mapeo de datos (business mapping)

`src/config/cellMap.js` es la única fuente de verdad de direcciones del libro (`H`, `LECTURAS`, `BLOQUES`, `ANCLAS`). Cambiar de versión de plantilla — algo que ya ocurrió una vez según el propio código (comentario "verificadas contra la v2.5") — implica editar un solo archivo, no buscar direcciones dispersas por el código de la UI.

## 7. Estrategia de testing

Se usa el ejecutor de pruebas incorporado en Node (`node:test`, disponible sin dependencias adicionales desde Node 18+) en vez de introducir Jest/Vitest: evita añadir una dependencia nueva a un proyecto que deliberadamente tiene muy pocas, y alcanza para el tamaño actual del código.

La cobertura inicial (`/test`) se limitó a lo que aporta valor real ahora mismo:

- **Funciones puras** (`format.js`): formato de números, escape de HTML, parseo de entrada del usuario, y la guarda `hasFormula`.
- **Mapeo de celdas** (`cellMap.js`): que cada entrada de `LECTURAS`/`ANCLAS`/`BLOQUES` tenga la forma esperada y que las claves no se dupliquen — para detectar un error de copia/pegado al agregar una celda nueva.
- **Capa de Excel** (`excelService.js`): usando un doble de prueba (fake) mínimo de `Excel.run`, sin Office.js real, para verificar que la protección contra escribir sobre fórmulas efectivamente bloquea la escritura, y que la lectura por lotes respeta qué hojas existen.

Lo que **no** se probó con este runner, porque requiere Excel real y es más rápido de verificar a mano durante el desarrollo: la navegación entre hojas (`irA`), la búsqueda de fila por etiqueta, y el diagnóstico de conexión — ver punto 8.

## 8. Prueba mínima de integración Add-in → Office.js → Excel

Se agregó una pestaña **Diagnóstico** al panel (`ejecutarDiagnostico` en `excelService.js`) que:

1. cuenta las hojas del libro (prueba de lectura);
2. crea una hoja propia y oculta, `GESPER_DIAG_TEMP`, ajena al modelo;
3. escribe un valor con marca de tiempo en `A1` y lo vuelve a leer para confirmar la ida y vuelta;
4. borra esa hoja al terminar.

Es deliberadamente independiente del resto del panel (no lee ni escribe ninguna hoja del modelo GESPER) para poder usarse como prueba de humo del entorno de desarrollo sin arriesgar datos reales, tal como pide la preparación del repositorio. El botón está en la propia UI ("Ejecutar prueba de conexión"), no es un script aparte, porque la forma más simple de probar "el Add-in puede hablar con Excel" es hacerlo desde dentro del propio Add-in.

## 9. ES Modules nativos también en `server.js`

Al introducir `import`/`export` en el código del panel, se unificó todo el proyecto (incluido `server.js`, antes en CommonJS) a `"type": "module"` en `package.json`. Alternativa descartada: dejar `server.js` en CommonJS y solo modularizar el panel — se prefirió un único sistema de módulos en todo el repositorio para no obligar a quien lo mantenga a recordar cuál archivo usa `require` y cuál `import`.

## 10. Pendiente de decisión del usuario, no resuelto aquí

- El repositorio tiene commiteado un caso real (`CASO_Bucaramanga_plantilla_v2.5.xlsm`, ~2.4 MB) en la raíz. No se tocó ni se movió — no es parte de esta preparación de infraestructura — pero conviene que el usuario decida si un caso de un cliente real debe vivir en el control de versiones o si debería tratarse como dato de prueba/ejemplo y excluirse.

## 11. Carga de anexos: lectura del archivo sin librería

La pantalla **Anexos** lee un archivo que el usuario elige (hoy los anexos 1 a 4 y 7, hoja `SALIDA_GESPER`, contrato v1.0 en `Especificacion_SALIDA_GESPER_v1` y `Especificacion_SALIDA_GESPER_A02_v1`, y v1.1 en `Especificacion_SALIDA_GESPER_A03_v1`, `Especificacion_SALIDA_GESPER_A04_v1` y `Especificacion_SALIDA_GESPER_A07_v1`) y escribe sus valores en GESPER. Office.js solo da acceso al libro abierto: `Excel.createWorkbook` abre otra ventana fuera del alcance del panel, y `insertWorksheetsFromBase64` metería hojas del anexo dentro de GESPER (y sus fórmulas, que apuntan a otras hojas del anexo, se romperían). Por eso el archivo se lee en el navegador.

Alternativa descartada: SheetJS u otra librería. El proyecto no tiene ninguna dependencia de ejecución y no tiene bundler (§1); habría que versionar un archivo de ~1 MB o cargarlo de un CDN. Lo que se necesita es poco: los valores guardados de una hoja y los nombres definidos. `src/utils/xlsx.js` (~250 líneas) lee el ZIP con el `DecompressionStream` nativo (WebView2, Safari 16.4+, Node 18+) y el XML con expresiones acotadas al formato que escribe Excel. Límites aceptados: no evalúa fórmulas (lee el último resultado guardado, por eso el panel pide "Actualizar todo" y guardar el anexo antes), no soporta `.xls` binario, archivos con contraseña ni ZIP64, y no funciona en Excel 2019 perpetuo con EdgeHTML (no tiene `DecompressionStream`); en esos casos el panel muestra un mensaje claro.

Capas, igual que la lectura del modelo: `utils/xlsx.js` (archivo → celdas) → `domain/anexos/salidaGesper.js` (contrato: estructura, estados, validación de destinos; puro y probado) → `domain/repositories/anexosRepository.js` (compone con `excelService.leerCeldas` para validar y `escribirCampos` para escribir: un lote, un recálculo, guarda anti-fórmula). Lo propio de cada anexo (hoja destino, filas de banderas) vive en `ANEXOS` de `config/cellMap.js`; agregar el A02 debería ser agregar una entrada ahí.

**Anexo 2 (2026-11-09).** Entró con una entrada nueva en `ANEXOS` y tres opciones genéricas, sin código propio del A02: `alcanceControles` (en el A01 un control en REVISAR invalida su concepto; en el A02, todo su grupo), `celdasProtegidas` (`D447`/`D478`, horizontes que nunca se cargan) y `filaAniosCalendario` (solo para mostrar el año en la vista previa). También se agregaron dos reglas para todos los anexos:

- **Confirmar los valores que cambian.** Si un valor nuevo difiere del que hoy tiene GESPER, la carga exige confirmación, aunque el anexo no traiga advertencias. Motivo: un 0 del anexo borra en silencio lo que había (caso `L465`: 10 → 0, hallazgo H-03 del A02, pendiente de validar). No es una excepción por celda.
- **Confirmación atada a lo que se vio.** `ejecutarCarga` recibe el plan confirmado y lo compara con una nueva validación justo antes de escribir. Si GESPER cambió entre la vista previa y el clic, no escribe nada y devuelve la vista previa actualizada. Así la regla "sin confirmación no se escribe" queda en el dominio y tiene pruebas, no solo en la interfaz.

Con el A01 de referencia no cambia nada visible: ya pedía confirmación (1 advertencia) y no tiene diferencias con GESPER.

**Anexo 3 (2026-11-11).** P3, P5 y P6 en un solo archivo de 79 MB (535 MB sin comprimir), contrato 1.1 (`Especificacion_SALIDA_GESPER_A03_v1`). Entró con su entrada en `ANEXOS` y estos cambios, todos genéricos:

- **REVISAR parcial (contrato 1.1).** Con `SPEC_VERSION` 1.1 o mayor, un `ESTADO_GLOBAL` en REVISAR ya no bloquea todo: se omiten las filas en REVISAR y lo que invalidan sus controles, y se avisa qué grupos quedan incompletos (`GRUPOS_REVISAR` más los que se ven en las filas). Con 1.0, o si no se puede saber qué grupos están en REVISAR, sigue bloqueando todo, como en el A01 y el A02.
- **Carga por grupo (`cargaPorGrupo`, A03, A04 y A07).** Los diez grupos (segundo segmento del ID) son independientes, y varios traen diferencias pendientes de validar (H-03, H-04, H-05, H-07). Una sola casilla obligaría a aceptarlas todas o a no cargar nada. Por eso cada grupo tiene su casilla. Vienen marcados los grupos sin observaciones y sin marcar los que traen cambios, advertencias, controles con observaciones o datos que no se cargan; marcar uno es confirmarlo. La confirmación sigue atada a la vista previa: si GESPER cambió, no se escribe nada. El A01 y el A02 conservan su casilla única ("si se cancela, no se escribe nada").
- **Controles por serie.** `alcanceControles: "concepto"` ahora reconoce también los controles de cobertura (`COBERT_`), además de los `CTRL_`. En el A03, `DAN.CTRL_TAD` en REVISAR invalida la serie `DAN.TAD.*`, pero no `DAN.CAPAC.*`.
- **Referencias.** Un CONTROL con destino en GESPER (`A03.ROT.CAJAS_FALT` → `D548`, `A02.AIS.VERIF` → `L479:Q479`) solo se lee: se muestra lo que calcula GESPER junto a lo que trae el anexo, y se vuelve a leer después de la carga. Nunca se escribe.
- **Decimales.** El ruido de coma flotante (92653,6 contra 92653,59999999999) no cuenta como cambio. Una diferencia menor que 0,005 se escribe sin pedir confirmación y se muestra como "ajuste de decimales": GESPER guarda varias celdas con 2 decimales y el anexo no redondea. Con ese umbral, la vista previa da las mismas 6 diferencias que la spec A03 §6; por ejemplo, la longitud de redes (0,0056 m, H-07) sí cuenta como cambio.
- **Bandera de horizonte en medio del bloque.** En P3, P5 y P6 los volúmenes recuperados van debajo de la fila «¿contemplado?». Por eso los bloques de `banderasHorizonte` del A03 abarcan el subprograma completo.
- **Cadenas compartidas bajo demanda.** `xlsx.js` solo lee `sharedStrings.xml` si la hoja pedida lo usa. `SALIDA_GESPER` no lo usa, así que el A03 se lee en ~60 ms en lugar de ~570 ms.

**Anexo 4 (2026-11-11).** P4 y P6.3 (control de nivel y reemplazo de sensor en tanques), mismo contrato 1.1 que el A03 (`Especificacion_SALIDA_GESPER_A04_v1`). Usa la misma carga por grupo: `IMP`, `REB`, `SEN` y `GEN`. Entró con su entrada en `ANEXOS` y dos ajustes genéricos:

- **Filas de varios programas.** `A04.GEN.TANQUES_TOT` (`D638`) trae `PROGRAMA` «P4, P6». Antes se omitía porque el panel comparaba el texto entero con un solo programa. Ahora una fila se acepta si todos los programas que nombra son del anexo; si nombra uno ajeno («P4, P5»), se sigue omitiendo.
- **Referencias que no coinciden.** `A04.REB.TANQ_CON_CONTROL` → `D730` (fórmula `D729 − D731`, con `D729 = TQTOTAL = D638`) da 32 en GESPER y 31 en el anexo (H-03). Que una referencia no coincida no obliga a confirmar su grupo, porque el grupo no la escribe ni la cambia: la diferencia viene del total de tanques del grupo `GEN`. La tarjeta lo dice y muestra la `NOTA` del anexo. Si se carga `GEN` (44 → 43), Excel recalcula `D730` y la relectura posterior muestra si ya coincide.

Las filas 641 y 642 tienen el mismo rótulo en la columna B. La 642 es una fórmula, así que la guarda anti-fórmula la protege (spec A04 §3). Celdas protegidas: la frecuencia `D637` y los horizontes `D732` y `D778`. Con V8, Bucaramanga v2.5 y PRUEBA_anexos, la vista previa da las 7 diferencias de la spec A04 §6: `P648:U648`, entre ellas cuatro ceros que reemplazan 2.000 m³ (H-01), y `D638` 44 → 43 (H-03). Vienen marcados `REB` y `SEN`; `IMP` y `GEN` se marcan a mano.

**Anexo 7 (2026-11-13).** P7 (reposición de redes y acometidas), mismo contrato 1.1 (`Especificacion_SALIDA_GESPER_A07_v1`). Carga por grupo con `RED` (filas 795, 798 a 800 y 807 a 809) y `ACO` (816 y 822). Las banderas son 802 (redes) y 817 (acometidas), y cada una gobierna su bloque: los costos 803 a 806 y el beneficio 810 dependen de la 802, y los 818 a 823 de la 817. Celdas protegidas: los horizontes `D796`, `K796`, `D815` y `K815`. Las `D` son fórmulas, así que la guarda anti-fórmula ya las cubre; se listan por la spec A07 §8. El archivo pesa 32 MB, pero la hoja `SALIDA_GESPER` se lee sola, en menos de 300 ms.

- **Referencias de un grupo sin datos.** `A07.GEN.LONG_RED_SIST` → `D792` es la única fila de `GEN` con destino; el resto del grupo son `NO_DISPONIBLE`. Los grupos se arman con las filas `DATO`, así que `GEN` no tiene tarjeta. Antes su referencia solo aparecía en el resumen posterior a la carga; ahora la vista por grupos lista aparte las referencias que no son de ningún grupo visible.
- **Controles que no son de una serie.** `CTRL_BLOQUE_LONG`, `CTRL_BLOQUE_VOL`, `COBERT_LONG` y `COBERT_VOL` no nombran una serie de datos, así que con el alcance "concepto" el panel no bloquea ninguna serie por ellos. Según la spec A07 §6, el anexo pasa a `REVISAR` las filas de la serie afectada, y el panel marca el grupo para revisión de todas formas. Los de serie (`CTRL_D6`, `CTRL_V6`, `CTRL_CANT`…) sí invalidan su serie aunque el anexo la deje en `OK`.

Con V8, Bucaramanga v2.5 y PRUEBA_anexos, la vista previa da las 2 diferencias de la spec A07 §6: `N800` 0,766194 → 766,194 y `Q800` 0,260384 → 260,384 (km en una fila en m, H-01). Las dos referencias no coinciden: `D794` da 22.080 contra 22.084,35 (H-06) y `D792` difiere en 0,0056 m (H-07). Viene marcado `ACO`; `RED` se marca a mano.

**Cómo llega el archivo al panel (2026-11-10).** Desde la actualización automática de WebView2 Runtime a la 157.0.4341.42 (2026-11-08), Excel (Office 2021, build 16.0.14334) dejó de abrir el explorador de archivos desde el panel. Pasa tanto con `input.click()` por código como con un clic directo sobre el `<input type="file">`, aunque el mismo código sí lo abre en Edge. Arrastrar el archivo desde el Explorador de Windows sí funciona. Por eso la vía principal es una zona de arrastre (eventos `dragover`/`drop` en `main.js`; `preventDefault` en todo el documento para que el panel no navegue al archivo soltado), y el selector queda como alternativa secundaria, transparente sobre su botón, por si en otro equipo o versión vuelve a funcionar.

## 12. Informe de resultados en HTML (2026-11-24)

La pantalla **Alternativas** tiene un botón que genera un informe para descargar: resumen ejecutivo, estado del modelo, comparación de las tres alternativas, seis figuras explicadas, los 19 programas, el plan de gestión de pérdidas, los resultados financieros del consolidado, notas metodológicas y, en un anexo, el balance hídrico año a año de cada alternativa.

- **Un solo archivo, sin dependencias.** `src/app/informe.js` arma el documento como texto: CSS, gráficas en SVG y un script corto de tooltips, todo en línea. El logo va como data URI. Así se abre sin conexión, se comparte como un archivo y se imprime o guarda como PDF desde el navegador (hay estilos de impresión: A4, el anexo en horizontal). Alternativa descartada: una librería de gráficas (Chart.js, ECharts). Sería la primera dependencia de ejecución, y para seis tipos de figura no hace falta.
- **Función pura.** `generarInformeHtml(modelo, opciones)` recibe el `ModeloGesper` y devuelve el HTML; no toca el DOM, ni `state`, ni Excel, así que tiene pruebas en `test/informe.test.js`. `main.js` relee el libro antes de generarlo, para que el informe muestre lo que tiene Excel en ese momento.
- **No recalcula.** Las cifras se leen tal cual. El informe solo pasa unidades (pesos → millones, m³ → millones de m³) y describe las series (primer y último año, máximos, quién cumple la meta). El IPUF promedio sale del mapper, con el mismo tramo de años que usa la hoja para su veredicto (T22/T63/T105: `AVERAGE(M:V)`).
- **Datos nuevos en `LECTURAS`.** Los bloques de balance hídrico de cada alternativa (`H10:V20`, `H52:V62`, `H94:V104`), los números de programa de las columnas de banderas (`I6:AA6`), el plan de gestión (`A28:E35`), las combinaciones óptimas (`A37:E51`), la clasificación por criterio (`A55:D65`), la nota de la Alternativa 2 (`J45`) y los nombres de los controles (`X27:X29`). Verificados contra `CASO_Bucaramanga_plantilla_v2.5.xlsm`. `alternativasMapper.mapDetalleAlternativas` ubica cada fila del bloque por su rótulo (columna H), no por su posición, y `mapPlanGestion` hace lo mismo con el resumen del plan.
- **Gráficas separadas por unidad.** Las gráficas de la hoja («INDICADORES ALTERNATIVA No. 1, 2 y 3») ponen el IANC (%) en el mismo eje que ISUF, ICUF e IPUF (m³/usuario/mes). El informe no mezcla unidades en un eje: compara las tres alternativas en una figura por indicador y muestra ISUF e ICUF por alternativa con el IPUF como la franja entre ambas. Cada alternativa tiene el mismo color en todo el documento (azul, naranja y verde agua, validados para daltonismo sobre fondo blanco). El azul de la marca queda para títulos: es demasiado oscuro para distinguir series.
- **Solo modo claro**, igual que el panel (§ Fase 2G en `tokens.css`): es un documento para leer e imprimir.
- **Dos vías de salida.** La principal descarga el archivo (`<a download>` con un blob; `msSaveOrOpenBlob` en Excel con EdgeHTML). Como Excel ya bloqueó una vez el explorador de archivos dentro del panel (§11), hay una segunda vía: **Abrir en el navegador** envía el HTML a `server.js` (`POST /informe`, solo `text/html`, máximo 20 MB) y lo abre con `Office.context.ui.openBrowserWindow` en el navegador del sistema. El servidor guarda los últimos 10 informes solo en memoria, bajo un id aleatorio, y nunca los escribe a disco.

**Comprobado en Excel (2026-11-24):** la descarga directa funciona dentro del panel. El documento generado se probó además en Edge: render, tooltips, teclado e impresión. **Abrir en el navegador** queda como respaldo por si una actualización de WebView2 vuelve a bloquear las descargas.

## 13. Publicación para los usuarios finales (2026-11-27)

El panel se publica en GitHub Pages y cada usuario lo instala con un `.cmd`. Ya no hace falta Node.js, el certificado de desarrollo ni `node server.js` abierto en cada equipo.

- **GitHub Pages.** Excel solo carga un complemento desde una URL HTTPS, y el panel ya depende de internet: `office.js` viene del CDN de Microsoft. El repositorio ya es público, así que publicar `src/` no expone nada nuevo. El workflow (`.github/workflows/publicar-panel.yml`) publica solo `dist/sitio`: `src/`, `assets/`, el manifiesto de producción, el instalador y una página de descarga. Nunca `docs/` ni los `.xlsm`. Los datos del libro no salen del equipo: el panel corre dentro de Excel y los anexos se leen en el navegador (§11). Alternativas descartadas: un instalador por equipo con Node, `server.js`, el certificado y arranque automático (cada actualización obligaría a reinstalar en todos los equipos, y un ejecutable sin firma suele chocar con el antivirus); un servidor de la empresa (si aparece uno, basta con cambiar `publicacion.url` y subir `dist/sitio`).
- **Sin paso de build.** `scripts/empaquetar.js` copia `src/` y `assets/` tal cual (§1). El manifiesto de producción sale de `manifest.xml`: las URL de `https://localhost:3000` pasan a `publicacion.url` de `package.json`, y el `<Id>` a `publicacion.idManifiesto`. Ese Id es distinto del de desarrollo para que los dos paneles convivan en el mismo Excel. Para que no se vean dos botones iguales, los rótulos de `manifest.xml` dicen «Panel GESPER (desarrollo)», y el empaquetado quita el sufijo; si queda un «(desarrollo)» escrito de otra forma, falla. Las funciones puras están en `scripts/publicacion.js` y no en `src/utils/`, porque todo lo de `src/` se publica; las prueba `test/publicacion.test.js`. El ZIP se arma sin dependencias, con `zlib` de Node.
- **Instalación con la clave de `office-addin-debugging`.** `Instalar Panel GESPER.cmd` copia el manifiesto a `%LOCALAPPDATA%\GESPER` y escribe un valor en `HKCU\Software\Microsoft\Office\16.0\WEF\Developer` (Id → ruta del manifiesto). Es lo mismo que hace `npm run instalar-en-excel` (`registerAddIn` en `office-addin-dev-settings`), y es como el Excel de desarrollo ya carga el panel. No pide administrador. Es `.cmd` y no PowerShell porque la política de ejecución suele bloquear los `.ps1`. Solo lleva ASCII, porque `cmd.exe` lee el archivo con la página de códigos de la consola; el empaquetado falla si encuentra una tilde.
- **Libro de activación (corregido el 2026-12-03).** La clave del registro deja el panel disponible, pero Excel no muestra su botón hasta que abre un libro que lo trae incrustado (`store="developer" storeType="Registry"`). `npm run instalar-en-excel` hace eso mismo con un libro temporal. El empaquetado genera `Activar Panel GESPER.xlsx` (`libroActivacion` en `scripts/publicacion.js`); el instalador lo copia junto al manifiesto, lo abre y crea el acceso directo «Panel GESPER» en el escritorio. **El botón dura mientras ese libro siga abierto**, así que el usuario lo abre cada día y lo deja minimizado. El usuario aceptó este procedimiento como temporal para unas 5 personas. En ese libro, la pantalla Estado dice «Este libro no es un modelo GESPER» en vez de mostrar alertas falsas.
- **Lo que no sirvió para evitarlo.** La marca `Office.AutoShowTaskpaneWithDocument` quedó bien guardada en un `.xlsm`, pero Excel la ignoró con el panel instalado por el registro; se quitó. Poner el libro en la carpeta `XLSTART` no se probó: abriría un libro en cada arranque de Excel.
- **Para que quede fijo hace falta un catálogo.** Opciones: una carpeta compartida de red registrada como catálogo de confianza, que sirve para Office 2021 pero no se ha probado aquí; o el centro de administración de Microsoft 365, que en Excel exige suscripción (el equipo donde se probó tiene Office LTSC 2021). En ambas se usa el mismo `manifest.xml` del sitio. AppSource se descartó por ser una herramienta interna.
- **Vista protegida.** El ZIP viene de internet y Windows conserva esa marca en los archivos extraídos y en la copia que hace el instalador. Por eso Excel puede abrir el libro de activación en Vista protegida, donde los complementos no cargan hasta pulsar «Habilitar edición». El instalador no quita la marca: es una protección de Windows, y el manual explica el paso.
- **Manual.** `instalador/manual.html` es un solo archivo, sin recursos externos, porque viaja dentro del ZIP; se publica también como `manual.html`.
- **Actualizaciones.** Un push a `main` publica la versión nueva, y los usuarios la ven al volver a abrir el panel. GitHub Pages sirve los archivos con 10 minutos de caché: en ese lapso un usuario puede seguir viendo la versión anterior. Solo hay que repartir un instalador nuevo si cambia el manifiesto (cinta, permisos, URL). En ese caso se sube `version` en `package.json`, que pasa al `<Version>` del manifiesto.
- **Se pierde «Abrir en el navegador».** Esa vía del informe (§12) necesita el `POST /informe` de `server.js`, que GitHub Pages no tiene. El panel solo muestra el botón cuando lo sirve `localhost` (`state.servidorLocal`). La descarga directa sí funciona (comprobada en Excel el 2026-11-24), pero si una actualización de WebView2 vuelve a bloquear las descargas, la versión publicada no tiene otra vía.
- **El workflow verifica la URL.** `--verificar-url` compara la URL que da `actions/configure-pages` con `publicacion.url`. Si alguien renombra el repositorio o pone un dominio propio, la publicación falla antes de repartir un manifiesto que apunte a otro sitio.

**Comprobado (2026-12-03, Windows 11, Excel LTSC 2021):** el panel publicado carga en Excel con el libro de activación abierto, y su botón desaparece al cerrarlo. Con la versión 0.1.2, en un entorno aislado y sin abrir Excel: el ZIP se extrae, los `.cmd` quedan con CRLF, el instalador registra el valor, copia los archivos y crea el acceso directo, se puede instalar encima, sin el libro de activación falla sin tocar el registro, y el desinstalador no deja restos. La instalación 0.1.2 completa, descargada desde la página y siguiendo el manual, la hizo el usuario en su equipo: todo salió como dice el manual y el panel funciona. El libro de activación instalado conserva la marca de internet, igual que en el equipo de un usuario final. **Falta comprobar** la instalación en el equipo de otra persona (otra versión de Excel, políticas de la empresa) y las opciones de catálogo para que el botón quede fijo.
