# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Propósito del repositorio

Elaborar los **apuntes de la asignatura "Redes de Suministro" (Supply Chain Management)** a partir del
material docente disperso (presentaciones, casos, hojas de cálculo, vídeos) que vive fuera del repositorio.

**Destinatario**: estudiantes de 1.º de máster **sin formación previa** en redes de suministro. Hay que
introducir cada concepto desde cero, con ejemplos, y sin dar por sabida la jerga del área; lo único que
sí se presupone es la base cuantitativa (programación lineal y entera mixta).

**La presentación de cada tema (`RS_T<n>_*.pptx`) es el guion del documento**: fija el alcance, el orden y
la profundidad de cada capítulo. Los apuntes desarrollan ese esqueleto; no añaden temas que la
presentación no trata ni reordenan sus contenidos. El resto de fuentes (Chopra, casos, papers) sirve
para dar cuerpo y ejemplos, no para redefinir el alcance.

El resultado es un documento LaTeX (ver más abajo). Todo lo que se escriba aquí es contenido nuevo
derivado de esas fuentes; el material original no se copia ni se versiona en el repositorio.

## Fuente de la información (fuera del repo)

Carpeta raíz del material docente (OneDrive, solo lectura — **no modificar ni mover nada ahí**):

```
C:\Users\alvaro\OneDrive - Universidad Politécnica de Madrid\docencia\rs_teams\General
```

Estructura relevante:

- `tema1_concepto_rs` … `tema9_sostenibilidad_y_riesgos` — una carpeta por tema. Dentro:
  - `RS_T<n>_*.pptx` / `.pdf` — presentación vigente del tema (**fuente principal de contenido**).
  - `ejercicios/`, `caso_*/`, `tarea_*/` — casos y ejercicios, a menudo con enunciado, solución y xlsx de cálculos.
  - `metodologia_<tema>.txt` — notas del profesor sobre materiales, metodología y evaluación del tema.
    Son pocas líneas pero explican la intención docente; **leerlas antes de redactar el tema**.
  - `antiguo/`, `old/`, `Curso_20XX-20XX/`, `VideosOP/` — versiones históricas. Consultar solo para
    rellenar huecos; el material vigente manda.
- `rs_2627/` — curso actual (2026-27): `guia_aprendizaje_rs_2627.pdf` (guía oficial) y `planificacion_rs_2627.xlsx`.
- `rs_2526/` — curso anterior: presentación T0, planificación, exámenes, calificaciones.
- `rs_ingles/` — versión en inglés del curso, organizada por número (`01_scm_concept` … `09_disruptions`)
  más carpetas de exámenes de ejemplo (`10_examen1_PE`, `11_…`, `12_…`).
- `cursos_anteriores/` — archivo histórico por curso (1920 … rs_2425) y bancos de exámenes.

Ojo: la numeración de carpetas de `rs_ingles/` **no coincide** con la de los `tema<n>_` en español
(p. ej. distribución es tema 6 en español y `08_distribution` en inglés).

### Documentación de apoyo

Fondo documental propio (Google Drive, solo lectura):

```
H:\Mi unidad\recursos_io\supply_chain
```

- `libros/` — Chopra (`chopra/chopra_6ed.pdf`, más extractos por capítulo, manual y slides del editor),
  Simchi-Levi por capítulos, Ballou, Bowersox, Christopher, Slack, Heizer & Render.
- `papers/` — artículos de referencia que se citan en clase (Fisher 1997 sobre el tipo de cadena correcto,
  Lee 2002, el bullwhip de HBR, Chopra & Sodhi 2004 sobre riesgos, Fine 2002...).
- `casos/` — casos de empresa (Zara, Dell, Barilla, IKEA, Mercadona, Amazon, HP, Toyota, Nissan...).
- `areas/` — material por área (`scm_general`, `localizacion`, `distr_fisica`, `diseno_almacenes`,
  `procurement`, `logistica_inversa`).
- `cursos/`, `videos/`, `noticias/`, `beer_game/` — cursos externos (MIT, UC3M, UCLM), vídeos y
  ejemplos de actualidad.

Es **material de apoyo**: aporta ejemplos, datos y desarrollos que faltan en las transparencias, pero no
decide el contenido del tema.

## Datos oficiales de la asignatura (guía de aprendizaje 2026-27)

- Código 53001213, Máster en Ingeniería Industrial (ETSII-UPM), 3 ECTS, optativa, 2.º semestre.
- Coordinador: Álvaro García Sánchez. Clases y evaluación **en español** (aunque la guía esté en inglés).
- Se presupone Organización de la Producción: en particular, formular y resolver modelos de
  programación lineal y entera mixta para decisiones de negocio.
- Libro de referencia: **Chopra & Meindl, _Supply Chain Management: Strategy, Planning, and Operation_**
  (6.ª ed. global 2016; mejor la 8.ª de 2025 / trad. esp. 5.ª 2013 o 6.ª 2020). Varios temas
  (p. ej. previsión) siguen fielmente el capítulo correspondiente del Chopra.

### Temario

1. Concepto de red de suministro
2. Previsión de la demanda
3. Gestión de stocks
4. Sales & Operations Planning (S&OP)
5. Diseño: modelos de localización
6. Diseño: redes de distribución y transporte
7. Estrategia en la gestión de la red de suministro
8. Coordinación y sistemas de información
9. Nuevos retos: sostenibilidad y gestión de riesgos

### Evaluación (útil para calibrar la profundidad de cada tema)

Progresiva: PE1 temas 1-4 (37,5 %), PE2 temas 5-8 (37,5 %), tareas de previsión / S&OP / localización
(5 % cada una) y trabajo grupal presencial de disrupciones y sostenibilidad (10 %, no recuperable).
El examen global **no** incluye el tema 9.

## Estructura y convenciones de los apuntes

Los apuntes son un **documento LaTeX único con un `.tex` por tema**:

```
main.tex                     % documento maestro: elige estilo y hace los \include de los temas
estilos/_base.tex            % codificación, idioma y amsmath (antes de las fuentes)
estilos/clasico.tex          % un fichero por estilo visual: clase, fuentes, títulos, cajas
estilos/moderno.tex
estilos/margen.tex
preambulo.tex                % paquetes y macros independientes del estilo
temas/tema-01-concepto.tex   % un fichero por tema, numerado según el temario oficial
temas/tema-02-prevision.tex
...
figuras/tema-01/*.pdf        % figuras del tema, vectoriales, extraídas del pptx
herramientas/extraer-figuras.py  % extrae esas figuras del pptx
herramientas/capturar-xlsx.py    % captura rangos de los xlsx del material como PDF
compilar-estilos.sh          % compila un PDF por estilo en build/ para compararlos
```

- Cada `temas/tema-XX-*.tex` es un **fragmento**: empieza en `\chapter{...}` y no lleva preámbulo,
  `\begin{document}` ni `\end{document}`. Se carga con `\include` desde `main.tex` (no `\input`),
  para poder compilar un tema suelto con `\includeonly`.
- El orden y la numeración de los ficheros siguen el temario oficial (tema 1 … tema 9).
- **Separación estricta entre contenido y aspecto**: en `temas/*.tex` no va nada visual (ni colores, ni
  tamaños, ni cajas, ni `\vspace`), solo estructura y marcado semántico. Todo el aspecto vive en
  `estilos/<nombre>.tex`, de modo que cambiar de estilo no obliga a tocar ningún tema.
- Entornos semánticos disponibles, definidos por **todos** los estilos con la misma interfaz
  (si se añade uno nuevo, hay que darlo de alta en los tres): `definicion`, `ejemplo`, `caso` —cada uno
  con un argumento obligatorio, el título— y `guion` (ver flujo de trabajo).
- **Todo el contenido en español**, con la terminología de las transparencias y del Chopra (español cuando
  existe, inglés cuando es el término de uso: S&OP, bullwhip effect, etc.). `babel` con `spanish` ya
  traduce los títulos automáticos: no traducirlos a mano.
- Etiquetas con prefijo y tema para que no colisionen entre ficheros: `\label{sec:t02:suavizado}`,
  `\label{fig:t03:eoq}`, `\label{eq:t03:eoq}`. Referencias siempre con `\ref`/`\eqref`, nunca números a mano.
- Macros y notación compartida (símbolos de demanda, coste, nivel de servicio...) van en `preambulo.tex`
  para que la notación sea coherente entre temas; no redefinir comandos dentro de un `temas/*.tex`.
- Los apuntes son el texto que falta en las transparencias: desarrollan y enlazan lo que la presentación
  deja en esquema. No reproducir diapositivas una a una ni copiar enunciados de casos sin reelaborar.
- La cabecera de cada `temas/*.tex` lleva en comentario las fuentes concretas usadas (ruta del pptx, caso,
  capítulo del Chopra) y el estado del tema (guion / desarrollado).

### Figuras

Las figuras salen **del pptx del tema**, en vectorial, con
`python -I herramientas/extraer-figuras.py tema-01`. El proceso:

1. copia el pptx y deja en cada diapositiva solo las formas que componen la figura (así el PDF no
   arrastra el título ni el texto del cuerpo que se solapa con el dibujo), quitando también la marca
   de oculta y el bloque de animaciones, que si no corrompe el fichero;
2. vacía de adornos el patrón y los diseños de la copia (logos, bandas, filetes): no son formas de
   la diapositiva, así que podarla no los quita y se colarían dentro del recorte. Se respetan los
   marcadores de posición, de los que las formas conservadas heredan tamaño y posición;
3. exporta esa copia a PDF con PowerPoint vía COM (`SaveCopyAs`, formato 32), que es vectorial;
4. recorta cada página a la caja de sus formas y después ajusta el recorte al dibujo real.

Para añadir figuras, ampliar el diccionario `TEMAS` del script: por cada una, el número de
diapositiva y los índices (1..n, en el orden en que `python-pptx` las enumera) de las formas que la
forman. Opcionalmente, un tercer elemento `(arriba, derecha, abajo, izquierda)` en puntos recorta
un poco más, para quitar restos que la propia forma arrastra (p. ej. una banda de color cortada
dentro de una imagen). Los PDF resultantes **sí se versionan** (`figuras/` está exceptuada en
`.gitignore`): son el único rastro del pptx dentro del repositorio.

#### Figuras dibujadas en TikZ

Las figuras que son un esquema o una curva cualitativa —no una foto ni una captura— se dibujan en
TikZ en vez de traerlas del pptx: así salen vectoriales de verdad, con los rótulos en español y
legibles a cualquier tamaño. La fuente de cada una es un documento `standalone` en
`figuras/<tema>/tikz/<nombre>.tex` que empieza por `\input{figuras/_tikz-base}`. Ese preámbulo
común fija la tipografía (de palo seco, para que los rótulos se distingan del cuerpo del texto y
salgan iguales en los tres estilos) y define los estilos que usan todas las figuras: `eje`,
`curva`, `curvaalt`, `rotulo`, `guia` (línea de referencia punteada), `cota` (flecha de doble
punta) y `barra` para las gráficas; `proveedor`, `destino`, `centro`, `cliente`, `flujo`, `vacio`,
`info` y `cabecera` para los esquemas de red, y `bloque` para los diagramas de cajas. Se compilan
con

```bash
python -I herramientas/compilar-tikz.py tema-06            # todas las del tema
python -I herramientas/compilar-tikz.py tema-06 <nombre>   # solo una
```

y el PDF queda en `figuras/<tema>/<nombre>.pdf`, junto a las extraídas del pptx. Una figura está
en un sitio **o** en el otro: si se redibuja en TikZ, hay que darla de baja del diccionario `TEMAS`
de `extraer-figuras.py`, o la siguiente extracción la pisará.

Conviene que el tamaño natural del dibujo y el ancho con que se inserta coincidan, para que los
rótulos salgan al tamaño previsto: el ancho del texto es de unos 415 pt, así que un dibujo de
196 pt se inserta con `\figuraRS[0.47]{...}`.

Un aviso de `pgf`: su aritmética no pasa de 16\,384, de modo que una potencia alta (`pow(\x,6)`)
desborda con «Dimension too large» aunque el resultado final sea pequeño. Hay que reescribir la
expresión con exponenciales o con factores más pequeños.

#### Capturas de hojas de cálculo

Varios temas (localización, previsión, S&OP) traen libros de Excel que son el enunciado y la
solución de los ejercicios. Cuando los apuntes remiten a ellos conviene reproducir la hoja tal
como la ve el alumno, y para eso está `herramientas/capturar-xlsx.py`: fija el rango como área
de impresión y lo exporta a PDF con Excel vía COM, que es **vectorial** —nada de capturas de
pantalla en mapa de bits—, imprimiendo la cuadrícula y los encabezados de fila y columna para
que el texto pueda citar celdas concretas (`B35`, `H25`).

```bash
python -I herramientas/capturar-xlsx.py tema-05            # todas las del tema
python -I herramientas/capturar-xlsx.py tema-05 <nombre>   # solo una
```

Para añadir una captura, ampliar el diccionario `TEMAS`: por cada tema, los libros de origen con
un alias, y por cada captura el alias del libro, la hoja y el rango, más un recorte extra
opcional en puntos. El resultado va a `figuras/<tema>/<nombre>.pdf` junto a las demás figuras.
Se trabaja siempre sobre una copia en `build/_xlsx` (el material docente es de solo lectura, y
además Excel abre en vista protegida lo que viene de la carpeta temporal del sistema).

Por convenio, estas capturas se nombran con el prefijo `xls-`. Salen anchas —una hoja de ocho
columnas ronda los 800 pt—, así que se insertan a ancho completo y en el estilo `margen` quedan
apretadas.

#### Insertar figuras en el texto

En el texto se insertan con `\figuraRS[ancho]{tema-01/nombre}{pie}{etiqueta}`, nunca con un
`figure` a mano: cada estilo define su propia versión de la macro (tufte, por ejemplo, necesita
`figure*` para que la figura no se vaya al margen).

### Estilos visuales

El estilo se elige con una línea de `main.tex`:

```latex
\providecommand{\estilo}{clasico}   % clasico | moderno | margen
\input{estilos/\estilo}
```

- `clasico` — libro de texto sobrio: `book`, tipografía con serifa tipo Times (newtx), capítulos
  discretos, definiciones y ejemplos numerados como teoremas, sin color.
- `moderno` — manual universitario actual: `scrbook` (KOMA-Script), Libertinus, títulos en palo seco y
  cajas de color (`tcolorbox`) para definiciones, ejemplos y casos.
- `margen` — tipo Tufte (`tufte-book`): columna de texto estrecha y margen ancho para notas al margen
  (`\sidenote`) y figuras pequeñas. Muy legible, pero deja poco sitio a tablas anchas y por defecto
  no numera capítulos ni secciones. La clase suprime `\subsubsection` y da error si se usa, así que
  `estilos/margen.tex` la restituye: los temas pueden usar `\subsubsection*` como rótulo de
  apartado igual que en los otros dos estilos.

Añadir un estilo = añadir `estilos/<nombre>.tex` que empiece por `\documentclass`, haga
`\input{estilos/_base}` y defina `definicion`, `ejemplo` y `caso`. Los ficheros de `estilos/` que
empiezan por `_` no son estilos (son piezas compartidas).

## Compilación

MiKTeX con `latexmk` y `biber` ya instalados (`pdflatex`, `xelatex`, `lualatex` disponibles).

```bash
latexmk -pdf main.tex              # documento completo con el estilo activo
latexmk -c                         # limpiar auxiliares (-C borra también el pdf)
./compilar-estilos.sh              # un PDF por estilo en build/apuntes-<estilo>.pdf
./compilar-estilos.sh moderno      # solo uno
```

`compilar-estilos.sh` no toca `main.tex`: genera un envoltorio temporal que fija `\estilo` y compila
cada estilo en su propio `build/<estilo>/`.

Para trabajar en un solo tema, descomentar/ajustar el `\includeonly` de `main.tex` y compilar igual;
con `\include` se conservan la numeración y las referencias del resto del documento (quedan en
`main.aux`), cosa que no ocurre si se compila el fragmento por separado.

Ni los auxiliares de LaTeX ni `build/` ni el PDF generado se versionan (ver `.gitignore`).

## Flujo de trabajo por tema

El guion vive **dentro del propio `.tex` del capítulo** y se va sustituyendo por el texto definitivo;
no hay ficheros de guion aparte. Cada tema pasa por dos fases y **no se pasa a la segunda sin el visto
bueno de Álvaro**:

1. **Guion**: el `.tex` tiene ya su `\chapter` y su jerarquía de `\section`, y bajo cada una un entorno
   `guion` con una lista muy escueta de ideas (un par de palabras o una línea cada una), en el orden de
   la presentación. Nada de redacción, ni párrafos, ni desarrollo: es material para revisar el enfoque.
   El entorno `guion` se imprime marcado con `[guion]`, así que de un vistazo se ve qué queda pendiente.
2. **Desarrollo**: sección a sección, se sustituye el bloque `guion` por el texto redactado. Mientras
   queden entornos `guion` en el fichero, el tema está a medias.

Si se cambia el guion de un tema ya desarrollado, avisar de qué secciones quedan afectadas.

## Extraer contenido de las fuentes

Están disponibles en el entorno (Python 3.12): `pdftotext` (Poppler), `python-pptx`, `openpyxl`, `pymupdf`, `pypdf`.

```bash
# Texto de un PDF (rango de páginas opcional)
pdftotext -f 1 -l 10 "ruta/RS_T2_Prevision_2.pdf" -

# Texto de una presentación, diapositiva a diapositiva
python -c "from pptx import Presentation; [print(f'--- {i} ---', *[s.text_frame.text for s in d.shapes if s.has_text_frame], sep=chr(10)) for i,d in enumerate(Presentation('ruta.pptx').slides,1)]"
```

Las rutas del material contienen espacios, `&` y acentos (`tema4_s&op`, `caso_vehiculos_españa`):
entrecomillarlas siempre. Los `.lnk` que aparecen en algunas carpetas son accesos directos de Windows,
no material.
