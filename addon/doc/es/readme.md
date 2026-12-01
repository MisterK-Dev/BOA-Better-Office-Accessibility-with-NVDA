# BOA: Better Office Accessibility

BOA es un potente conjunto de mejoras de accesibilidad para Microsoft Office, fruto del desarrollo asistido por IA, diseñado para mejorar enormemente la experiencia de uso con lectores de pantalla para los usuarios de NVDA. Todo el código base se ha generado utilizando Anti Gravity 2.0. Corrige directamente los componentes inaccesibles de la interfaz de usuario e introduce herramientas de navegación rápida para Excel, Word y PowerPoint.

---

## ⌨️ Referencia de teclas de acceso rápido
* El prefijo hace referencia a NVDA más E de forma predeterminada; puede cambiarlo en Gestos de entrada.

| Función | Combinación de teclas | Contexto / Notas |
| :--- | :--- | :--- |
| **Entrar en el modo de comandos** | `[Prefix]` (Predeterminado: `NVDA+E`) | Activa el modo de prefijo de comandos (emite un pitido agudo) |
| **Cancelar el modo de comandos** | `Escape` | Sale del modo de prefijo de comandos |
| **MEJORAS DE EXCEL** | | |
| **Analizar diseño de la hoja** | `[Prefix]`, luego `L` | Ejecutar dentro de Excel antes de navegar por bloques de datos |
| **Saltar al bloque de datos más cercano** | `[Prefix]`, luego `J` | Requiere ejecutar primero el análisis de diseño |
| **Abrir organizador masivo de hojas** | `[Prefix]`, luego `X` | Abre el cuadro de diálogo accesible para reordenar hojas |
| **Anunciador de fórmula sin procesar** | `[Prefix]`, luego `F2` | Pulsación única para escuchar la cadena de fórmula sin procesar |
| **Editor avanzado de fórmulas** | `[Prefix]`, luego `F2` dos veces | Pulsación doble para abrir el editor de fórmulas multilínea accesible |
| **Rastrear precedentes** | `[Prefix]`, luego `Shift+P` | Función de rastrear precedentes de manera accesible. |
| **Rastrear dependientes** | `[Prefix]`, luego `Shift+D` | Función de rastrear dependientes de manera accesible; al pulsar Intro en una celda se desplazará directamente a ella. |
| **Formato condicional detallado**| `[Prefix]`, luego `F` | Anuncia los detalles completos de formato de la celda con el foco |
| **Mover hoja activa a la izquierda** | `NVDA+Shift+LeftArrow` | Desplaza la hoja activa una posición hacia arriba |
| **Mover hoja activa a la derecha** | `NVDA+Shift+RightArrow` | Desplaza la hoja de cálculo activa una posición hacia abajo |
| **Mover hoja al principio/final** | `NVDA+Shift+Home` / `End` | Envía la hoja de cálculo a los extremos absolutos |
| **Ocultar / Mostrar fila** | `Ctrl+9` / `Ctrl+Shift+9` | Atajo nativo; BOA anuncia explícitamente el cambio de visibilidad |
| **Ocultar / Mostrar columna** | `Ctrl+0` / `Ctrl+Shift+0` | Atajo nativo; BOA anuncia explícitamente el cambio de visibilidad |
| **Mostrar columna (alternativo)** | `NVDA+Ctrl+Shift+0` | Evita conflictos de teclas de acceso rápido del idioma de entrada de Windows |
| **Asignar celda a ranura de memoria** | `[Prefix]`, luego `Shift+1` a `Shift+9` | Asigna la celda actual a una ranura de supervisión en segundo plano |
| **Leer ranura de celda supervisada** | `[Prefix]`, luego `1` a `9` | Recupera y lee el valor de la ranura asignada |
| **Salto directo a ranura** | `Alt` + `1` a `9` | Salta instantáneamente el cursor a una ranura supervisada |
| **Volver a la celda anterior** | `[Prefix]`, luego `\` | Le devuelve instantáneamente tras comprobar una ranura |
| **Cuadro de diálogo Administrador de ranuras** | `[Prefix]`, luego `Alt+M` | Abre un cuadro de diálogo para ver y gestionar todas las supervisiones activas |
| **Activar/desactivar supervisión en segundo plano** | `[Prefix]`, luego `M` | Activa o desactiva manualmente el seguimiento de cálculos en segundo plano |
| **Borrar todas las ranuras de memoria** | `[Prefix]`, luego `Backspace` | Elimina todas las supervisiones de celdas guardadas en segundo plano |
| **MEJORAS DE POWERPOINT** | | |
| **Analizador de diseño de diapositiva** | `[Prefix]`, luego `L` | Analiza y anuncia el diseño espacial de la diapositiva actual |
| **Analizador de documentos** | `[Prefix]`, luego `D` | Genera una tabla de contenido completa y un informe de estado |
| **Organizador masivo de diapositivas** | `[Prefix]`, luego `X` | Abre el cuadro de diálogo accesible para reordenar varias diapositivas |
| **MEJORAS DE WORD** | | |
| **Auditor de formato** | `[Prefix]`, luego `F` | Audita el documento actual en busca de incoherencias de formato |
| **Analizador de documentos** | `[Prefix]`, luego `D` | Analiza el diseño y la estructura del documento actual de Word |
| **Analizador de elementos del documento** | `[Prefix]`, luego `E` | Abre el cuadro de diálogo Analizador de elementos para inspeccionar, navegar y editar 20 tipos de elementos de documentos de Word |
| **Leer nota al pie en el cursor** | `[Prefix]`, luego `N` | Una pulsación lee la nota al pie en el cursor con su formato y objetos incrustados |
| **Visor / Editor de notas al pie** | `[Prefix]`, luego `N` dos veces | Una pulsación doble rápida abre el Visor de notas enriquecidas con formato (para notas complejas) o el Editor de notas |
| **Leer nota al final en el cursor** | `[Prefix]`, luego `Shift+N` | Una pulsación lee la nota al final en el cursor con su formato y objetos incrustados |
| **Visor / Editor de notas al final** | `[Prefix]`, luego `Shift+N` dos veces | Una pulsación doble rápida abre el Visor de notas enriquecidas con formato (para notas complejas) o el Editor de notas |
| **Leer comentario y respuestas** | `[Prefix]`, luego `C` | Una pulsación verbaliza el comentario en el cursor, el autor, el estado de resolución, el número de respuestas y la última respuesta |
| **Editor de comentarios y respuestas** | `[Prefix]`, luego `C` dos veces | Una pulsación doble rápida abre el Editor de comentarios y el Visor de hilos de respuestas |
| **Volver desde el panel de notas** | `[Prefix]`, luego `\` | Restaura el cursor a la posición guardada en el documento principal después de editar en el panel de notas al pie o notas al final de Word |

*(A todos estos comandos también se les pueden asignar atajos directos independientes en el cuadro de diálogo Gestos de entrada de NVDA, dentro de `BOA (Better Office Accessibility)`).*

---

## 🚀 Funciones

### Mejoras de Excel

#### 1. Analizador de diseño de la hoja y almacenamiento en caché
Explore instantáneamente cualquier hoja de cálculo de Excel para comprender su estructura, elementos ocultos y bloques de datos.

* **Cómo funciona:** BOA explora rápidamente la hoja y anuncia los bloques de datos activos. También le advierte sobre **pestañas de hojas ocultas**, **filtros** activos, **modos protegidos** y **límites exteriores ocultos** (por ejemplo, si hay columnas ocultas cerca del borde derecho de la hoja, evitando que pase por alto datos fuera de la pantalla).
* **Navegación de datos:** Después de explorar, puede utilizar las teclas de acceso rápido de salto entre bloques de datos para desplazar el cursor instantáneamente entre los bloques descubiertos, omitiendo sin esfuerzo miles de celdas vacías.

#### 2. Organizador masivo de hojas
Reordene y organice varias hojas a la vez de forma instantánea mediante un cuadro de diálogo totalmente accesible.

* **Cómo funciona:** Abre un cuadro de diálogo donde puede seleccionar una hoja y asignarla a una nueva posición. Los movimientos programados se muestran en una tabla de datos (pulse `Del` para eliminar un error). Haga clic en `OK` y su libro se reorganizará al instante.

#### 3. Movimiento rápido de hojas
Mueva la hoja activa a la izquierda, a la derecha, al principio o al final de forma instantánea mediante sus atajos de teclado.

#### 4. Cambio de nombre de hoja accesible
* Al cambiar el nombre de una hoja, NVDA tiene dificultades de forma nativa para leer los caracteres que escribe.
* BOA inyecta una clase personalizada `ExcelSheetRenameEdit` que utiliza el motor `SafeRichEdit`, lo que significa que puede leer con precisión por carácter, palabra o línea mientras cambia el nombre. Esto sirve como una mejora del comportamiento predeterminado existente al cambiar el nombre.

#### 5. Rastreador de filas/columnas ocultas
* Rastrea de forma proactiva su movimiento por la cuadrícula para evitar que pase por alto datos ocultos o filtrados.
* **Celdas fragmentadas cruzadas:** Si salta por una sección muy fragmentada u oculta de la cuadrícula (por ejemplo, pasando de la fila 3 a la fila 10 porque las filas 4 a 9 están ocultas), BOA anuncia explícitamente «Filas 4 a 9 ocultas». Esto garantiza que siempre sepa cuándo se han omitido datos en la estructura.

#### 6. Anunciador de formato condicional
* Lee automáticamente el color, el estilo de fuente y el sombreado de fondo de las celdas que han sido modificadas dinámicamente por las reglas de formato condicional de Excel.
* Le ofrece el estado visual real de la celda en lugar de solo el valor subyacente sin procesar. Inicialmente, al enfocar la celda, anuncia «tiene formato condicional y algunos otros detalles menores». Para obtener información completa, utilice la combinación de teclas detallada NVDA E y F.

#### 7. Mejor anuncio de selección
Lee si una celda o rango está seleccionado o deseleccionado.

#### 8 Supervisor de celdas:
* **Supervisor de celdas:** Utilice rutas de comandos para asignar celdas específicas a ranuras de memoria. Puede volver atrás y leerlas en cualquier momento utilizando la ranura numérica asignada.
* **Supervisión continua:** Las celdas asignadas a ranuras se supervisan automáticamente en segundo plano. Si Excel activa un recálculo o una edición de celda, BOA anuncia instantáneamente el nuevo valor. Actívelo o desactívelo manualmente o bórrelo todo mediante las ranuras de comandos.
* **Excel: Mejoras del Supervisor de celdas Pro:** 
    - **Cuadro de diálogo Administrador de ranuras (`NVDA+E`, luego `Alt+M`):** Abre un cuadro de diálogo que enumera todas sus celdas supervisadas activamente. Pulse `Enter` para saltar instantáneamente a una de ellas.
    - **Volver atrás (`NVDA+E`, luego `\`):** Le devuelve instantáneamente a su celda de trabajo anterior tras comprobar una ranura.
    - **Salto directo a ranura (`Prefix + Alt` + `Número de ranura`):** Omite el flujo habitual y salta instantáneamente a una ranura de celda asignada.

#### 9 Editor avanzado
* **Excel: El Editor avanzado (Editor de fórmulas accesible):** Un cambio radical para modificar fórmulas extensas.
    - **Pulsación única `NVDA+E`, luego `F2`:** Anuncia instantáneamente la cadena de fórmula sin procesar de la celda activa (o anuncia «Sin fórmula»).
    - **Pulsación doble `NVDA+E`, luego `F2`:** Abre un editor multilínea totalmente accesible para modificar de forma segura fórmulas extensas y anidadas. La tecla nativa `Enter` añade saltos de línea para facilitar la lectura y `Ctrl+Enter` la guarda de nuevo en Excel.
    - *Comprobaciones de seguridad:* Atrapa de forma segura los errores de sintaxis antes de que dañen su hoja y detecta errores posteriores al cálculo (como `#NAME?` o `#DIV/0!`) para advertirle al instante si una fórmula falló.

#### 10 Mejoras de auditoría y evaluación de fórmulas:
* **Excel: Auditoría y evaluación de fórmulas:** Se han añadido atajos personalizados (`NVDA+E`, luego `Shift+P` y `NVDA+E`, luego `Shift+D`) para rastrear precedentes y dependientes de forma fiable. Además, el cuadro de diálogo nativo «Evaluar fórmula» de Excel ahora es totalmente accesible; ¡NVDA lee automáticamente los resultados evaluados a medida que avanza por el cálculo!

### Mejoras de PowerPoint

#### 1. Selectores de color accesibles
* Desbloquea el cuadro de diálogo Color personalizado en PowerPoint.
* Identifica y lee explícitamente de forma correcta los cuadros de edición «Rojo», «Verde» y «Azul» (mediante la anulación de `PowerPointRGBEdit`).
* Mapea el campo de entrada Hex anteriormente invisible para que NVDA pueda leer claramente el valor de color hexadecimal completo.

#### 2. Compatibilidad con la cuadrícula de colores estándar
* Al navegar por la cuadrícula hexagonal de colores «Estándar» de PowerPoint, normalmente se lee como «Gráfico» o queda en silencio.
* BOA rastrea las teclas de flecha a través del hexágono y obtiene silenciosamente el valor de color oculto, anunciándoselo en tiempo real (por ejemplo, «Color #FF0000»).

#### 3 Organizador masivo de diapositivas:
* **PowerPoint: Organizador masivo de diapositivas (Experimental) (`NVDA+E`, luego `X`):** De forma similar a la función de Excel, ahora puede reordenar, mover y organizar instantáneamente varias diapositivas de PowerPoint a la vez mediante un cuadro de diálogo totalmente accesible.

#### 4 Analizador de diseño de diapositiva
* **PowerPoint: Analizador de diseño de diapositiva (Experimental) (`NVDA+E`, luego `L`):** Explora instantáneamente la diapositiva activa actual para comprender su diseño espacial y sus restricciones de accesibilidad, garantizando una experiencia de lector de pantalla completamente fluida y receptiva. Esto significa que aquí obtendrá detalles sobre la diapositiva actual similares a los del analizador de diseño de hojas de Excel.


#### 5 Analizador completo de documentos [PPT]
* **PowerPoint: Analizador completo de documentos (Experimental) (`NVDA+E`, luego `D`):** Una herramienta de accesibilidad muy avanzada procesada en segundo plano que mapea toda una presentación sin congelar el motor de voz de NVDA. Proporciona una tabla de contenido virtual profundamente navegable, detecta discrepancias en el orden de lectura (orden visual frente a orden Z), marca diapositivas con «muro de texto» y mapea objetos complejos como SmartArt y tablas de datos.

#### 6 Mejoras de movimiento [ajuste] de formas:
* **PowerPoint: Modo de audio de movimiento de formas (Experimental):** Introduce señales de audio espacial 3D en el lienzo de PowerPoint. Proporciona información auditiva que indica la dirección y los límites de borde de un objeto mientras lo mueve, mejorando enormemente la percepción espacial.

### Mejoras de Word:
#### 1. Analizador de documentos inspirado y derivado del complemento Word Access de Paul:
* **Word: Analizador de documentos (`NVDA+E`, luego `D`):** Muestra instantáneamente una descripción general estructural de su documento de Word. *(Una nota especial de reconocimiento y agradecimiento a Paul: Esta función se inspiró directamente en su brillante complemento «Word Access». ¡Estamos profundamente agradecidos por su trabajo fundamental en este ámbito!)*

#### 2. Auditor de formato
* **Word: Auditor de formato (`NVDA+E`, luego `F`):** Explora su documento de Word en busca de incoherencias de formato para garantizar los estándares visuales.

#### 3. Motor de notas al pie, notas al final y comentarios
Un sistema unificado de lectura, navegación y edición para anotaciones de Word tanto en el moderno Microsoft 365 (UIA) como en el Word clásico.

* **Modo de navegación por carácter y palabra:** Configure **Notas al pie**, **Notas al final** y **Comentarios** de forma independiente en las opciones de BOA (`Comportamiento predeterminado de NVDA`, `Anunciar contenido (solo voz)` o `Anunciar contenido con señales acústicas (pitidos)`). Las notas al pie se leen en línea de forma predeterminada; unos tonos sutiles opcionales (**600 Hz** apertura / **400 Hz** cierre) separan el contenido de la anotación del texto principal, y moverse dentro de una frase comentada evita anuncios repetitivos.
* **Modo de lectura continua y Leer todo:** Anuncia opcionalmente notas al pie, notas al final y comentarios en línea durante **Leer todo**, y durante la lectura por línea, párrafo y fragmento (`Desactivado` de forma predeterminada, o cambie a `Solo voz` o `Voz con señales acústicas` con casillas de verificación independientes para notas al pie, notas al final, comentarios activos e ignorar comentarios resueltos). Las notas enriquecidas verbalizan listas anidadas, hipervínculos, tablas, imágenes, gráficos, objetos incrustados y ecuaciones de forma fluida y en orden.
* **Inspección bajo demanda y enrutamiento inteligente (`NVDA+E`, luego `N`, `Shift+N`, `C`):**
    - **Pulsación única:** Verbaliza la nota al pie (`N`), nota al final (`Shift+N`) o comentario (`C`) en la posición del cursor, incluyendo el autor, el estado de resolución, el recuento de respuestas y la última respuesta en el caso de los comentarios.
    - **Pulsación doble (`< 0,5 s`):**
        * **Notas de texto sin formato:** Abre el **Editor de notas** con una vista general de 4 columnas (`Marca / Índice`, `Contenido`, `Página`, `Vista previa`) o una **Vista de árbol de carpetas `Página X`** (`Alt+V`), lo que le permite editar y guardar texto sin formato (`Alt+S` / `Ctrl+S`).
        * **Notas complejas (Visor de notas enriquecidas):** Las notas que contienen tablas, imágenes, gráficos, ecuaciones, listas, enlaces o campos se abren en un **visor navegable en modo exploración** (en NVDA 2026.3+, recurriendo sin problemas al Editor de notas en versiones anteriores) conservando los enlaces clicables y las tablas estructuradas. Utilice **`Alt+W`** (*Editar en Word*), **`Alt+P` / `Alt+N`** (*Nota anterior / siguiente*, cuando existan 2 o más notas), **`Alt+L`** (*Lista de todas las notas*), **`Alt+E`** (*Editar texto sin formato*, solo notas sin formato), **`Alt+C`** (*Copiar*) o **`Escape`** (*Cerrar*).
        * **Comentarios:** Abre el **Editor de comentarios y visor de hilos** con una lista de 3 columnas (`Autor`, `Estado`, `Vista previa del comentario`) o una **Vista de árbol de comentarios y respuestas** (`Alt+V`), cuadro de comentario editable (`Alt+S` / `Ctrl+S`) y un panel de respuestas de solo lectura.
* **Informe de página y desbordamiento + Protección de seguridad:** Muestra tanto la página de referencia del texto principal como si una nota al pie se desborda a otra página o dónde aparece el cuerpo de una nota al final. La edición de texto sin formato está bloqueada de forma segura en notas enriquecidas para que las tablas, imágenes, enlaces o ecuaciones incrustados no puedan borrarse accidentalmente, guiándole en su lugar a **Editar en Word (`Alt+W`)**.
* **Editar en Word y anclaje de retorno (`NVDA+E`, luego `\`):** Al elegir **Editar en Word (`Alt+W`)** en el Visor de notas o en el Editor de notas, salta directamente al panel de notas al pie/notas al final de Word y verbaliza la línea con claridad. Cuando termine de editar, pulse **`NVDA+E`, luego `\`** para volver directamente al punto exacto guardado en el documento principal y escuchar la línea restaurada.
* **Atajos de teclado del cuadro de diálogo:** Dentro de los editores de notas y comentarios, pulse **`Alt+V`** para saltar a Vista de presentación (`Vista de lista` / `Vista de árbol`), **`Ctrl+Tab` o `F6`** para moverse entre la lista o árbol de notas/comentarios y el editor de texto, **`Alt+B`** para abrir Explorar con formato, **`Alt+S` o `Ctrl+S`** para guardar y **`Escape`** para cancelar/cerrar.
* **Gestos personalizables:** Todos los scripts bajo demanda también se pueden vincular directamente en el cuadro de diálogo Gestos de entrada de NVDA en `BOA (Better Office Accessibility)`.

#### 4. Analizador de elementos del documento (`NVDA+E`, luego `E`)
Una estación de trabajo de Word sin bloqueo para explorar, examinar, navegar y modificar elementos del documento sin congelar NVDA.

* **20 tipos de elementos (`Alt+E`):** Inspeccione **Comentarios**, **Revisiones (Control de cambios)**, **Notas al pie**, **Notas al final**, **Marcadores**, **Encabezados / Títulos**, **Tablas**, **Hipervínculos**, **Campos**, **Campos de formulario**, **Controles de contenido**, **Formas de dibujo (flotantes)**, **Formas en línea (capa de texto)**, **Marcos**, **Secciones**, **Errores ortográficos**, **Errores gramaticales**, **Ecuaciones matemáticas**, **Citas y referencias** y **Títulos (ilustraciones y tablas)**.
* **5 ámbitos de búsqueda (`Alt+S`) y carga incremental:** Explore **Selección / Área del cursor** (o párrafo contenedor), **Todo el documento**, **Página actual**, **Del cursor al final del documento** o **Del principio del documento al cursor**. Los documentos extensos se exploran en lotes receptivos con un botón **Cargar más (`Alt+L`)** para obtener elementos adicionales bajo demanda.
* **Vista de lista y Vista de árbol inteligente (`Alt+V`):** Cambie instantáneamente entre una **Vista de lista** plana y una **Vista de árbol** adaptada al tipo sin volver a explorar Word, incluyendo niveles de esquema anidados H1–H9 para Encabezados, carpetas de anclaje `Página X` con insignias de desbordamiento para Notas al pie/Notas al final, carpetas Activos frente a Resueltos con respuestas desplegables para Comentarios, estado bibliográfico Verificado frente a Sin resolver para Citas, Sin texto alternativo frente a Con texto alternativo / Cuadros de texto para Formas, estructura Uniforme frente a Irregular para Tablas y categorías agrupadas para Revisiones, Hipervínculos, Marcadores, Títulos, Campos, Controles de contenido y Ecuaciones.
* **Vista previa de metadatos enriquecidos (`Alt+P`):** Lea detalles específicos de cada elemento de un vistazo, como ecuaciones matemáticas lineales y contexto circundante, verificación de fuentes bibliográficas y contexto de oración para Citas, comprobaciones de ilustraciones/tablas adyacentes para Títulos, configuración de página de Sección (márgenes en cm, tamaño de papel, orientación, tipo de salto), estado/indicaciones de ayuda de Campos de formulario, tipos y estados marcados de Controles de contenido, dimensiones de Formas/Marcos, sugerencias ortográficas y guía de revisión del Editor de Microsoft para errores gramaticales.
* **Acciones directas y atajos:**
    - **Navegación y lectura:** **`Enter`** o **`Alt+G`** (*Ir a* elemento en Word, o alternar carpeta en Vista de árbol), **`Ctrl+Tab` / `F6`** (cambiar entre filtros y resultados), **`Space`** (verbalizar texto completo/estado de carpeta), **`Ctrl+Space`** (anunciar última respuesta del comentario), **`Alt+C`** (*Copiar todo* el resumen), **`Escape`** (*Cerrar*).
    - **Edición y acciones:** **`Alt+O` / `Ctrl+O`** (*Abrir enlace*), **`Alt+N` / `F2`** (*Cambiar nombre de marcador*), **`Alt+A`** (*Aplicar* corrección ortográfica o *Aceptar* revisión), **`Alt+J`** (*Rechazar* revisión), **`Alt+T` / `Ctrl+T`** (*Editar texto alternativo* en formas), **`Alt+R`** (*Responder* a comentario), **`Alt+M` / `Ctrl+M`** (*Modificar texto* en comentarios o notas al pie/notas al final sin formato), **`Alt+U` / `Ctrl+U`** (*Modificar autor* en comentarios) y **`Alt+D` / `Delete`** (*Eliminar* elementos compatibles, o confirmación de rechazo para revisiones).

### Infraestructura y mecanismos técnicos

#### El modo de prefijo de comandos
Para evitar conflictos de pulsaciones de teclas con otros complementos de NVDA, BOA utiliza un **Modo de prefijo de comandos**:

1. Pulse la tecla de acceso rápido de activación para entrar en el modo de comandos. Escuchará un pitido agudo. El valor predeterminado es NVDA más E.
2. Pulse una tecla secundaria para activar una función específica.
3. Si pulsa una tecla no válida, escuchará un pitido de error.

#### Personalización y panel de opciones
* Las funciones de BOA son totalmente modulares y se pueden activar o desactivar en cualquier momento. Vaya a `Menú NVDA -> Preferencias -> Opciones -> BOA Office Enhancements` para activar o desactivar funciones individuales.
* **Teclas aceleradoras inteligentes:** Cada opción individual cuenta con un atajo acelerador `Alt+Tecla` matemáticamente único dentro del panel. Por ejemplo, pulse `Alt+E` para saltar instantáneamente al grupo de Excel, `Alt+P` para PowerPoint y `Alt+W` para Word.
* Las opciones se guardan de forma segura en un archivo JSON independiente (`boa_settings.json`), lo que garantiza que su configuración principal de NVDA nunca se corrompa.
* Si Microsoft Office corrige oficialmente un error de accesibilidad en el futuro, puede desactivar de forma segura el enlace de anulación específico de BOA sin perder el resto de la funcionalidad del complemento.
* **Personalización de gestos de entrada:** Todas las funciones de todas las aplicaciones de Office se han expuesto explícitamente al cuadro de diálogo nativo Gestos de entrada de NVDA, otorgándole total libertad para personalizar cada atajo de teclado.

#### Seguridad y límites de integración
* Las inyecciones del portapapeles verifican estrictamente los ID de proceso de la ventana en primer plano para evitar la fuga de datos a otras aplicaciones.
* Las teclas de acceso rápido personalizadas en Excel, Word y PowerPoint se exponen en el cuadro de diálogo Gestos de entrada de NVDA bajo la categoría `"BOA (Better Office Accessibility)"`.

---

## 📋 Requisitos

* **NVDA:** Versión 2026.1.0 o posterior (probado hasta 2026.3.1).
* **Aplicaciones:** Microsoft Excel, Microsoft Word y Microsoft PowerPoint.

---

## 💾 Instalación

1. Descargue el archivo de versión `.nvda-addon` más reciente o búsquelo en la Tienda de complementos nativa de NVDA.
2. Si instala desde un archivo, abra el archivo o utilice `Tienda de complementos de NVDA -> Instalar desde archivo externo`.
3. Reinicie NVDA.

---

## 🛠️ Registro de cambios
### Versión 3.0.0
#### Nuevas funciones
* **Word: Analizador de elementos del documento (`NVDA+E`, luego `E`):** Una estación de trabajo rápida y receptiva para explorar, examinar y editar **20 tipos de elementos de documentos de Word**, incluidos Comentarios, Revisiones con control de cambios, Notas al pie, Notas al final, Marcadores, Encabezados, Tablas, Hipervínculos, Campos, Campos de formulario, Controles de contenido, Formas flotantes y en línea, Marcos, Secciones, Errores ortográficos, Errores gramaticales, Ecuaciones matemáticas, Citas y referencias, y Títulos. Incluye 5 ámbitos de búsqueda, carga por lotes (**Cargar más**, `Alt+L`), vistas previas enriquecidas y acciones directas (saltar al elemento, abrir enlaces, cambiar nombre de marcadores, aplicar correcciones ortográficas, editar texto alternativo, responder/editar comentarios y aceptar/rechazar revisiones).
* **Word: Motor de notas al pie, notas al final y comentarios (`NVDA+E`, luego `N`, `Shift+N`, `C`, `\`):**
    - **Lectura separada por carácter frente a lectura continua:** Elija si las notas al pie, las notas al final y los comentarios se leen durante la navegación por carácter/palabra, durante Leer todo / lectura por línea / párrafo, o en ambos casos, con tonos sutiles opcionales de encuadre (**600 Hz** inicio / **400 Hz** fin) y controles para ignorar comentarios resueltos.
    - **Lectura bajo demanda y visores inteligentes:** Pulse una vez `N` (nota al pie), `Shift+N` (nota al final) o `C` (comentario) para escuchar los detalles completos en el cursor; pulse dos veces para editar notas sin formato, gestionar hilos de comentarios o explorar notas enriquecidas (con tablas, imágenes, ecuaciones, listas y enlaces) en un visor accesible en **Modo exploración** en NVDA 2026.3+.
    - **Desbordamiento de página y edición segura:** Muestra dónde se ubican o desbordan las notas al pie y las notas al final a través de las páginas, protege las notas complejas contra sobrescrituras accidentales de texto sin formato y le permite saltar a Word (**Editar en Word**, `Alt+W`) y volver directamente a su punto exacto de lectura con `NVDA+E`, luego `\`.
    - **Gestos personalizables:** A todos los comandos se les pueden asignar atajos personalizados en el cuadro de diálogo Gestos de entrada de NVDA en `BOA (Better Office Accessibility)`.
* **Presentaciones de Vista de lista y Vista de árbol (`Alt+V`):** Se ha añadido un conmutador recordado de **Vista de lista / Vista de árbol** en el Analizador de elementos, el Editor de notas (carpetas `Página X`) y el Editor de comentarios (hilos de respuestas de comentarios), con cambio de panel mediante `Ctrl+Tab` / `F6` y sin saltos de foco cuando se actualizan las vistas.

#### Mejoras de UX/UI y compatibilidad
* **Pestaña ampliada de opciones de Word:** Se ha sustituido el antiguo menú desplegable único de notas al pie por opciones independientes para el Analizador de elementos, navegación por carácter/palabra por tipo, lectura continua de Leer todo, filtrado de comentarios y teclas de acceso rápido bajo demanda, conservando automáticamente su configuración anterior de BOA.
* **Fiabilidad mejorada en Word 365 y Word clásico:** Se ha reforzado el acceso a documentos de Word en el **Analizador de documentos** y en la lectura de anotaciones para que las funciones operen de manera uniforme tanto en el moderno Microsoft 365 como en el Word clásico.
* **Compatibilidad con NVDA 2026.3.1:** Compatibilidad probada y actualizada para NVDA 2026.3.1.

### Versión 2.0.1
#### Mejoras de UX/UI
* **Cuadro de diálogo de opciones con pestañas: [inspirado en Vision Assistant Pro]** Se ha reorganizado el panel de opciones de BOA en pestañas accesibles (&Excel, &Word y &PowerPoint) mediante `wx.Notebook`, mejorando enormemente la navegación con lector de pantalla y eliminando largas listas desplazables.
* **Compatibilidad con NVDA 2026.2:** Compatibilidad probada y garantizada para NVDA 2026.2.

### Versión 2.0.0
#### Nuevas funciones
* **PowerPoint: Analizador completo de documentos (Experimental) (`NVDA+E`, luego `D`):** Una herramienta de accesibilidad muy avanzada procesada en segundo plano que mapea toda una presentación sin congelar el motor de voz de NVDA. Proporciona una tabla de contenido virtual profundamente navegable, detecta discrepancias en el orden de lectura (orden visual frente a orden Z), marca diapositivas con «muro de texto» y mapea objetos complejos como SmartArt y tablas de datos.
* **PowerPoint: Analizador de diseño de diapositiva (Experimental) (`NVDA+E`, luego `L`):** Explora instantáneamente la diapositiva activa actual para comprender su diseño espacial y sus restricciones de accesibilidad, garantizando una experiencia de lector de pantalla completamente fluida y receptiva. Esto significa que aquí obtendrá detalles sobre la diapositiva actual similares a los del analizador de diseño de hojas de Excel.
* **PowerPoint: Organizador masivo de diapositivas (Experimental) (`NVDA+E`, luego `X`):** De forma similar a la función de Excel, ahora puede reordenar, mover y organizar instantáneamente varias diapositivas de PowerPoint a la vez mediante un cuadro de diálogo totalmente accesible.
* **PowerPoint: Modo de audio de movimiento de formas (Experimental):** Introduce señales de audio espacial 3D en el lienzo de PowerPoint. Proporciona información auditiva que indica la dirección y los límites de borde de un objeto mientras lo mueve, mejorando enormemente la percepción espacial. Como se mencionó, esto es experimental y esperamos comentarios para mejorarlo.
* **Word: Auditor de formato (`NVDA+E`, luego `F`):** Explora su documento de Word en busca de incoherencias de formato para garantizar los estándares visuales.
* **Word: Analizador de documentos (`NVDA+E`, luego `D`):** Muestra instantáneamente una descripción general estructural de su documento de Word. *(Una nota especial de reconocimiento y agradecimiento a Paul: Esta función se inspiró directamente en su brillante complemento «Word Access». ¡Estamos profundamente agradecidos por su trabajo fundamental en este ámbito!)*
* **Word: Anunciador automático de notas al pie:** Las notas al pie ahora se anunciarán automáticamente en línea mientras lee, según su configuración personalizada de BOA. *(Nota: La compatibilidad con notas al final y comentarios está prevista para una futura versión).*
* **Excel: El Editor avanzado (Editor de fórmulas accesible):** Un cambio radical para modificar fórmulas extensas.
    - **Pulsación única `NVDA+E`, luego `F2`:** Anuncia instantáneamente la cadena de fórmula sin procesar de la celda activa (o anuncia «Sin fórmula»).
    - **Pulsación doble `NVDA+E`, luego `F2`:** Abre un editor multilínea totalmente accesible para modificar de forma segura fórmulas extensas y anidadas. La tecla nativa `Enter` añade saltos de línea para facilitar la lectura y `Ctrl+Enter` la guarda de nuevo en Excel.
    - *Comprobaciones de seguridad:* Atrapa de forma segura los errores de sintaxis antes de que dañen su hoja y detecta errores posteriores al cálculo (como `#NAME?` o `#DIV/0!`) para advertirle al instante si una fórmula falló.
* **Excel: Auditoría y evaluación de fórmulas:** Se han añadido atajos personalizados (`NVDA+E`, luego `Shift+P` y `NVDA+E`, luego `Shift+D`) para rastrear precedentes y dependientes de forma fiable. Además, el cuadro de diálogo nativo «Evaluar fórmula» de Excel ahora es totalmente accesible; ¡NVDA lee automáticamente los resultados evaluados a medida que avanza por el cálculo!
* **Excel: Mejoras del Supervisor de celdas Pro:** 
    - **Cuadro de diálogo Administrador de ranuras (`NVDA+E`, luego `Alt+M`):** Abre un cuadro de diálogo que enumera todas sus celdas supervisadas activamente. Pulse `Enter` para saltar instantáneamente a una de ellas.
    - **Volver atrás (`NVDA+E`, luego `\`):** Le devuelve instantáneamente a su celda de trabajo anterior tras comprobar una ranura.
    - **Salto directo a ranura (`Alt` + `Número de ranura`):** Omite el prefijo por completo y salta instantáneamente a una ranura de celda asignada.
* **Personalización de gestos de entrada:** Todas las funciones de todas las aplicaciones de Office se han expuesto explícitamente al cuadro de diálogo nativo Gestos de entrada de NVDA, otorgándole total libertad para personalizar cada atajo de teclado.

#### Mejoras de UX/UI
* **Informes navegables unificados:** Hemos adoptado un sistema unificado de informes HTML en todo el complemento. Funciones como el Anunciador de formato condicional de Excel, los Analizadores de diseño y los Analizadores de documentos ya no solo verbalizan bloques enormes de texto; sus resultados ahora se abren en una ventana HTML nativa y navegable, lo que le permite revisar los datos a su propio ritmo.
* **Excel: Seguimiento mejorado de dependientes/precedentes:** Se ha mejorado enormemente la salida de voz para los atajos nativos de rastreo de fórmulas de Excel (`Ctrl+[` para precedentes directos y `Ctrl+]` para dependientes directos). NVDA ahora anunciará explícitamente exactamente qué celdas se seleccionaron.
* **Excel: Compatibilidad con celdas combinadas:** Las celdas combinadas ahora se detectan correctamente y las anuncia explícitamente el rastreador de celdas que omite espacios.

#### Corrección de errores
* **Word: Lectura doble de elementos de lista:** Se ha implementado un parche temporal para corregir el error por el cual NVDA lee dos veces los elementos de lista de párrafo en determinadas vistas de Word.
* **Excel: Error de localización del Supervisor de celdas:** Se han resuelto los errores de seguimiento subyacentes causados por las recientes actualizaciones de localización de traducciones.

### Novedades en la v1.6.1
* **Localización profunda de archivos**: Se han corregido traducciones de cadenas faltantes en los módulos de mejora de Excel (como el Analizador de diseño de la hoja y el Movimiento rápido de hojas) para garantizar una cobertura de localización del 100 %.
* **Compatibilidad ampliada de traducción**: Se han añadido 7 nuevos idiomas al sistema (turco, polaco, coreano, ucraniano, checo, urdu y punyabí). 
  *(Nota: Estas traducciones fueron generadas por IA, por lo que pueden existir algunos errores o imprecisiones menores de traducción).*

### v1.6.0
* **Compatibilidad integral de traducción**: El complemento ahora está totalmente localizado con soporte para 17 idiomas globales. 
  *(Nota: Estas traducciones fueron generadas por IA, por lo que pueden existir algunos errores o imprecisiones menores de traducción).*
* **Estricta gobernanza del código**: Se han aplicado encabezados de derechos de autor GPL-2.0 en toda la base de código.

### Versión 1.5.0 
#### Nuevas funciones
##### Radar de fin de datos
Al navegar por hojas de cálculo grandes, puede resultar difícil saber si una celda vacía significa que ha llegado al final de una lista o si simplemente hay un espacio en blanco en los datos. El **Radar de fin de datos** actúa como una comprobación inteligente del perímetro para evitar que avance a ciegas con las flechas por espacios vacíos.
Cada vez que navega hacia una celda vacía, BOA explora instantáneamente las celdas restantes en su dirección de desplazamiento. Si no quedan datos en absoluto, anunciará de forma proactiva:

* *«No hay más datos abajo»*
* *«No hay más datos arriba»*
* *«No hay más datos a la derecha»*
* *«No hay más datos a la izquierda»*

**Opciones de configuración:**
Puede configurar esta función mediante `Preferencias de NVDA -> Opciones -> BOA Office Enhancements`. Dado que las hojas de cálculo pueden contener complejidades ocultas (como fórmulas invisibles o filas contraídas), el radar ofrece tres modos de funcionamiento:

1. **Desactivado**: Desactiva el radar por completo.
2. **Comprobación estricta de memoria (CountA) [Predeterminado]**: El enfoque más seguro y rápido. Comprueba la memoria sin procesar de la hoja de cálculo. Si detecta *cualquier cosa* debajo de usted (incluidas filas ocultas, texto, números o fórmulas invisibles), permanece completamente en silencio para evitar falsas alarmas. Solo anuncia «No hay más datos» cuando el resto de la hoja está 100 % matemáticamente en blanco.
3. **Solo datos visibles (Motor matemático)**: Un motor muy avanzado diseñado para hojas complejas. Filtra de forma inteligente las filas ocultas y las fórmulas invisibles (por ejemplo, `=""`). Solo permanecerá en silencio si quedan números o texto reales y visibles en su trayectoria.

### Versión 1.4 - 2026-06-12
#### Nuevas funciones
* **Supervisor de celdas:** Utilice rutas de comandos para asignar celdas específicas a ranuras de memoria. Puede volver atrás y leerlas en cualquier momento utilizando la ranura numérica asignada.
* **Supervisión continua:** Las celdas asignadas a ranuras se supervisan automáticamente en segundo plano. Si Excel activa un recálculo o una edición de celda, BOA anuncia instantáneamente el nuevo valor. Actívelo o desactívelo manualmente o bórrelo todo mediante las ranuras de comandos.

#### Corrección de errores

### Versión 1.3.0 — 2026-06-05
*Versión final.*

#### Nuevas funciones
* **Analizador de diseño de la hoja:** Se ha añadido una potente infraestructura de exploración de diseño. Detecta instantáneamente la protección de la hoja de cálculo, los filtros de columna activos, las pestañas de hojas ocultas y los bordes absolutos ocultos mientras almacena en caché los bloques de datos descubiertos.
* **Navegación guiada por bloques de datos:** La navegación posterior al análisis permite saltos inmediatos del cursor entre grupos principales de datos, omitiendo las celdas vacías sin problemas.
* **Anunciador de formato condicional:** Detecta y lee automáticamente el color dinámico, el estilo de fuente y el sombreado de fondo de las celdas modificadas por las reglas de formato condicional de Excel.
* **Aceleradores explícitos de opciones:** Se ha rediseñado por completo la interfaz gráfica de opciones de BOA para cumplir estrictamente con la arquitectura de NVDA. Cada casilla de verificación de función posee ahora un atajo globalmente único `Alt+Letra`, lo que evita el ciclo de teclado y elimina los fallos de navegación por primera letra.

#### Corrección de errores
* **Detección de límites de borde absolutos:** Se han sustituido las comprobaciones de borde nativas COM `UsedRange` por comprobaciones matemáticas absolutas de límites en 1D (`Fila 1048576` y `Columna 16384`) para garantizar la detección de filas/columnas ocultas incluso si se encuentran muy lejos fuera del bloque de datos activo.
* **Salidas seguras de propiedades COM diferidas:** Se han reforzado los bucles de propiedades COM para evitar que el hilo de NVDA se congele al evaluar millones de estructuras ocultas contiguas.

### Versión 1.2.0 — 2026-06-03
*Versión final.*

#### Nuevas funciones
* **Almacenamiento en caché al iniciar la aplicación:** Revisión arquitectónica importante. Los módulos principales ahora se cargan de forma diferida exactamente cuando enfoca las aplicaciones de Office, eliminando el retraso de arranque, resolviendo por completo el fallo de foco del objeto «desconocido» en los cuadros de diálogo de cambio de nombre y conservando la estructura de código base de múltiples archivos.
* **Rastreador de celdas mejorado (Matemáticas COM 1D):** Se ha reescrito la lógica de detección de huecos de celdas ocultas para evaluar únicamente secciones transversales unidimensionales (`current_col` o `current_row`). Esto reduce la carga útil de cálculo COM en más de 16 millones de celdas, eliminando instantáneamente las congelaciones de navegación al saltar rangos ocultos.
* **Limpieza de memoria del proceso:** Se ha implementado el seguimiento del identificador de ventana de Excel (`Hwnd`) para detectar cuándo el usuario cierra y vuelve a abrir Excel. Esto borra activamente la memoria de estado global obsoleta y resuelve por completo el falso anuncio de «Hoja oculta» al abrir un nuevo «Libro1».

#### Corrección de errores
* **Doble anuncio de selección:** Se ha abandonado la función asíncrona poco fiable `winUser.getKeyState` y se ha implementado `api.getLastInputGesture()` para suprimir perfectamente los anuncios dobles al utilizar las teclas Shift+Flecha.
* **Desactivación del detector de límites:** Se ha desactivado el detector proactivo de límites para proteger la estabilidad de la navegación nativa de NVDA, recurriendo por completo al rastreador que omite huecos.

### Versión 1.1.0 — 2026-05-30
*Versión final.*

#### Nuevas funciones
* **Interfaz gráfica de opciones:** Se ha añadido un panel nativo de BOA Office Enhancements dentro de `NVDA -> Preferencias -> Opciones` para activar o desactivar funciones fácilmente.
* **Enlace SafeRichEdit:** Evita bloqueos silenciosos de NVDA al interactuar con controles RichEdit en Office 2024.
* **Teclas de acceso rápido personalizables:** Todas las teclas de acceso rápido de BOA ahora están totalmente expuestas en el cuadro de diálogo Gestos de entrada de NVDA bajo la categoría «Better Office Accessibility».
* **Excel: Detección de salto de filas/columnas ocultas:** Anuncia de forma proactiva cuando se navega pasando por filas o columnas ocultas, garantizando que nunca pase por alto datos filtrados. Se puede activar o desactivar en las opciones.

#### Corrección de errores
* **Seguridad de hilos:** Se han eliminado todos los retrasos de bloqueo (`time.sleep`) y se han sustituido por devoluciones de llamada asíncronas sin bloqueo de NVDA para garantizar que el lector de pantalla nunca se entrecorte durante las operaciones en segundo plano.

### Versión 1.0.0 — 2026-05-24
*Versión pública inicial.*

#### Nuevas funciones
* **Excel: Organizador masivo de hojas:** Reordene varias hojas a la vez de forma instantánea mediante un cuadro de diálogo totalmente accesible.
* **Excel: Movimiento rápido de hojas:** Mueva la hoja activa a la izquierda, a la derecha, al principio o al final mediante comandos de teclado.
* **Excel: Cambio de nombre de hoja accesible:** Intercepta el campo de cambio de nombre nativo inaccesible y lo sustituye por un cuadro de diálogo accesible y fiable.
* **Excel: Seguimiento inteligente de selección:** Anuncia con precisión las selecciones y deselecciones de rangos de múltiples celdas.
* **PowerPoint: Selectores de color accesibles:** Permite a NVDA leer con precisión los valores RGB y Hex dentro del cuadro de diálogo Color personalizado.
* **PowerPoint: Compatibilidad con la cuadrícula de colores estándar:** Intercepta la navegación con teclas de flecha para leer códigos Hex ocultos desde la cuadrícula hexagonal de colores inaccesible.

---

## 🙏 Créditos y agradecimientos

* **Paul (`paulber19`) — *Word Access* (`wordAccessEnhancement`, GPL-2.0):** Agradecimiento especial por los conceptos fundamentales de enumeración y propiedades de objetos de Word que inspiraron el **Analizador de documentos de Word** y el **Analizador de elementos del documento de Word** de BOA.
* **Vision Assistant Pro:** Reconocimiento por inspirar el diseño accesible de pestañas de cuaderno en el panel de opciones de BOA (`&Excel`, `&Word`, `&PowerPoint`).
* **Evaluadores y colaboradores de comentarios:** Sincero agradecimiento a los usuarios de NVDA y evaluadores de la comunidad cuyos comentarios en el mundo real, informes de errores y sugerencias ayudan a dar forma y perfeccionar BOA.