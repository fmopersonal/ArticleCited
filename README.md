# ArticleCited v3.3.1

Herramienta para **notificar a los autores citados** que su trabajo ha sido referenciado en un artículo publicado. A partir de la lista de referencias del artículo citante, el programa localiza cada artículo citado (con o sin DOI), recupera sus autores y su correo de contacto y genera los mensajes de notificación en el idioma que corresponda.

- **Licencia:** Creative Commons Attribution 4.0 International (CC BY 4.0)
- **Autores originales:** Francesc Martínez-Olmo, Felipe González-Catalán y Fernando Lillo-Fuentes
- **Autor de contacto:** Francesc Martínez-Olmo ([fmartinezo@ub.edu](mailto:fmartinezo@ub.edu))
- **Con asistencia de:** Microsoft M365 Copilot (versiones iniciales), Claude Sonnet 5.5 y Claude Sonnet 5.6 (Anthropic).
- **Lenguaje:** Python 3.8 o superior
- **Interfaz:** menús en consola, en **catalán, castellano o inglés**
- **DOI:** [10.5281/zenodo.25767831](https://doi.org/10.5281/zenodo.25767831)

---

## Índice

1. [Qué hace el programa](#1-qué-hace-el-programa)
2. [Novedades de la v3.3](#2-novedades-de-la-v33)
3. [Requisitos e instalación](#3-requisitos-e-instalación)
4. [Archivos que intervienen](#4-archivos-que-intervienen)
5. [Uso paso a paso](#5-uso-paso-a-paso)
6. [Menús](#6-menús)
7. [Idiomas: interfaz y mensajes](#7-idiomas-interfaz-y-mensajes)
8. [Configuración de los mensajes](#8-configuración-de-los-mensajes)
9. [El archivo `ArticleCited.conf`](#9-el-archivo-articlecitedconf)
10. [Cómo trabaja el programa](#10-cómo-trabaja-el-programa)
11. [Archivos generados](#11-archivos-generados)
12. [Limitaciones y buenas prácticas](#12-limitaciones-y-buenas-prácticas)
13. [Solución de problemas](#13-solución-de-problemas)
14. [Estructura del código](#14-estructura-del-código)
15. [Historial de versiones](#15-historial-de-versiones)

---

## 1. Qué hace el programa

Para cada referencia del fichero de entrada, el programa:

1. **Localiza el artículo citado.** Si la referencia lleva DOI, consulta Crossref con él. Si no lleva DOI (o Crossref no lo conoce), **busca el artículo a partir del texto de la referencia**, primero en Crossref y después en OpenAlex.
2. **Recupera todos los autores** del artículo, no solo el primero.
3. Para cada autor, **busca un correo de contacto**: primero el que figure en Crossref y, si no hay, el correo público de su perfil de ORCID.
4. Opcionalmente, **consulta OpenAlex** para añadir el identificador y la afiliación de cada autor.
5. **Determina el idioma** del mensaje.
6. **Construye el asunto y el cuerpo** con las plantillas configuradas para ese idioma. Cada autor con correo recibe su propia notificación.
7. Genera los ficheros de salida (Excel, CSV para Outlook y Word) en la carpeta `Output`. Después, con la opción 3 del menú, se pueden convertir los CSV en borradores `.eml`.

**Ninguna referencia desaparece.** Las que no se pueden resolver, y **cada autor sin correo localizable**, quedan listados en la hoja **Pendientes** del Excel. Allí puedes escribir el correo a mano y, con la opción 2 del menú, regenerar los mensajes de esos autores (véase la sección 5).

---

## 2. Novedades de la v3.3

| Cambio | Detalle |
|---|---|
| **Archivos `.eml`** | Nueva opción 3 del menú: genera un borrador `.eml` por cada registro de `outlook_import.csv` y, si existe, de `outlook_import_manual.csv`. |
| **Menú renumerado** | *Editar mensajes* pasa a ser la opción 4, *Configuración general* la 5 y *Restaurar configuración* la 6. |

No se requieren librerías nuevas: se usa el módulo `email`, incluido en Python.

### Cambios anteriores (v3.2)

| Cambio | Detalle |
|---|---|
| **Nuevo nombre** | El programa pasa a llamarse **ArticleCited**. El script, el archivo de configuración, el registro y los textos del programa ya no usan el nombre anterior. |
| **Estructura de carpetas** | El programa y el fichero de referencias están en la raíz; las salidas se crean en `Output/`; la configuración y este documento están en `Conf/`. |
| **Hoja «Pendientes» por autor** | Una fila por cada autor sin correo localizado, con el **enlace al artículo** y una **columna (resaltada en amarillo) para añadir el correo a mano**. |
| **Nueva opción 2 del menú** | *Regenerar mensajes con los correos añadidos a mano*: genera los mensajes solo de los autores a los que se ha añadido un correo en la hoja «Pendientes». |
| **Firma neutra** | Las firmas por defecto de los mensajes pasan a ser «Equipo Editorial» / «Equip Editorial» / «Editorial Team», sin nombre de revista. Se pueden personalizar en *Editar mensajes por idioma*. |
| **Configuración limpia** | La v3.2 no lee ningún archivo de configuración anterior: en la primera ejecución se crea `Conf/ArticleCited.conf` con los valores por defecto. |

### Cambios de la v3.1

| Cambio | Detalle |
|---|---|
| **Interfaz en tres idiomas** | Menús, mensajes del programa, resumen final y cabeceras de los ficheros de salida se muestran en catalán, castellano o inglés. El idioma se elige en la primera ejecución y se puede cambiar en *Configuración general*. |
| **Todos los autores** | Se procesan todos los autores de cada artículo. Cada uno recibe su propia notificación, con su nombre en `{autor}`. Los autores institucionales (sin nombre ni apellidos) se omiten. |
| **Referencias sin DOI** | Ya no se descartan. Se buscan en Crossref y en OpenAlex y solo se dan por buenas si el título encontrado coincide con el de la referencia. |

---

## 3. Requisitos e instalación

Python 3.8 o superior y conexión a internet (para la opción 1). Abre una terminal en la carpeta del programa y ejecuta:

```bash
pip install requests pandas openpyxl tqdm langdetect python-docx
```

## 4. Archivos que intervienen

```
ArticleCited.py
referencias.txt          (una referencia por línea, en UTF-8)
Conf/
    ArticleCited.conf    (se crea en la primera ejecución)
    readme.md
Output/                  (se crea automáticamente)
    eml/                 (opción 3)
    eml_manual/          (opción 3, si hay correos manuales)
```

## 5. Uso paso a paso

1. Copia en `referencias.txt` las referencias del artículo citante, una por línea.
2. Ejecuta `python ArticleCited.py`.
3. Elige la **opción 1** e introduce la referencia completa del artículo citante.
4. Revisa `envios.docx` y la hoja *Notificaciones* del Excel.
5. Si quieres completar correos, escríbelos en la hoja *Pendientes*, guarda y cierra el Excel, y elige la **opción 2**.
6. Elige la **opción 3** para generar los `.eml`. Hazlo siempre **después** de las opciones 1 y 2, y repítelo si vuelves a ejecutar alguna.
7. Abre cada `.eml` en Outlook (doble clic), revísalo y envíalo.

Si modificas el CSV a mano (por ejemplo, para borrar un destinatario), guárdalo en formato CSV UTF-8 antes de usar la opción 3. Cambiar el Excel o el Word no cambia los `.eml`.

### Los archivos `.eml` en Outlook

- Cada archivo contiene destinatario, asunto y cuerpo en texto sin formato. No lleva remitente: Outlook usa la cuenta con la que envías.
- El programa **no envía nada**. Cada borrador se envía manualmente.
- El **Outlook clásico para Windows** es la opción recomendada: abre el archivo como borrador gracias a la cabecera `X-Unsent: 1`.
- En el **nuevo Outlook**, la web o Mac el resultado puede variar (por ejemplo, abrirse como mensaje recibido o no permitir guardarlo). Haz antes una prueba con un solo archivo dirigido a tu propio correo.
- Arrastrar los archivos a una carpeta de Outlook no garantiza que queden como borradores; usa el doble clic.

## 6. Menús

| Opción | Acción |
|---|---|
| 1 | Procesar referencias y generar notificaciones |
| 2 | Regenerar mensajes con los correos añadidos a mano |
| 3 | Generar archivos `.eml` para Outlook |
| 4 | Editar mensajes por idioma |
| 5 | Configuración general |
| 6 | Restaurar la configuración predeterminada |
| 0 | Salir |

## 7. Idiomas: interfaz y mensajes

La interfaz está disponible en catalán, castellano e inglés (*Configuración general* → opción 3). Los mensajes tienen plantillas en esos tres idiomas y se pueden añadir o eliminar otros. El idioma de cada mensaje se determina, por este orden, a partir del título, del texto de la referencia y de los metadatos de Crossref; si nada sirve, se usa el predeterminado (inicialmente `en`).

## 8. Configuración de los mensajes

En la opción 4 se editan el asunto, el saludo, el cuerpo, la firma y el nombre de cada idioma, y se pueden previsualizar o restaurar. Marcadores disponibles: `{titol}`, `{autor}`, `{article_citant}` y `{doi}`. En los textos de varias líneas, termina con un punto (`.`) solo en una línea. Si cambias una plantilla, vuelve a ejecutar la opción 1 o 2 y después la 3.

## 9. El archivo `ArticleCited.conf`

Se guarda en `Conf/`. La sección `[general]` contiene:

| Clave | Valor inicial |
|---|---|
| `fitxer_referencies` | `referencias.txt` |
| `idioma_per_defecte` | `en` |
| `idioma_interficie` | `ca` |
| `cercar_openalex` | `true` |
| `cercar_sense_doi` | `true` |
| `llindar_coincidencia` | `0.85` |

Cada idioma de los mensajes tiene su sección `[missatge_xx]`.

## 10. Cómo trabaja el programa

Con DOI, consulta Crossref. Sin DOI (o si falla), busca en Crossref y luego en OpenAlex, y solo acepta un título que coincida con la referencia según el umbral. El correo se toma de Crossref o, en su defecto, del perfil público de ORCID. Un mismo correo y artículo no se notifica dos veces.

## 11. Archivos generados

### `Output/referencias_filtradas.xlsx`

Contiene la hoja **Notificaciones** (una fila por autor con correo) y la hoja **Pendientes**. Una fila por cada **autor sin correo** y por cada referencia que no se ha podido resolver o encontrar.


| Columna | Contenido |
|---|---|
| Referencia | Texto de la referencia |
| DOI | DOI, si se conoce |
| Título | Título, si se ha encontrado |
| Motivo | *No se han encontrado los datos del artículo*, *El artículo no tiene autores en las fuentes consultadas* o *No se ha localizado la dirección de correo electrónico* |
| Autor | Nombre del autor sin correo (vacío si el motivo es de artículo) |
| Enlace al artículo | Enlace al DOI o, si no hay DOI, a la página que ofrece la fuente |
| **Correo (añadir a mano)** | **Columna en blanco y resaltada en amarillo: aquí el editor escribe el correo del autor** |
| Idioma | Idioma del mensaje que se generará |
| Origen del artículo | Cómo se localizó el artículo |
| Artículo citante | Referencia del artículo citante, necesaria para regenerar el mensaje |

No modifiques los encabezados ni borres las columnas «Autor», «Idioma» y «Artículo citante»: la opción 2 del menú las necesita. El programa reconoce la hoja y las columnas aunque cambies después el idioma de la interfaz.

Un mismo artículo puede aparecer en las dos hojas: los autores con correo en *Notificaciones* y los demás en *Pendientes*.

### Regeneración con los correos añadidos a mano (opción 2)

El programa lee la hoja *Pendientes* de `Output/referencias_filtradas.xlsx` y, para cada fila con un correo escrito:

1. Comprueba que el correo tenga un formato válido (si no, avisa y omite esa fila).
2. Construye el mensaje con la plantilla del idioma indicado en la fila.
3. Omite los duplicados (mismo correo y mismo artículo).

Genera `referencias_manuales.xlsx` (con «Manual» en *Origen del correo*), `outlook_import_manual.csv` y `envios_manual.docx`. **Los ficheros de la opción 1 no se modifican**, y los de la opción 2 se sobrescriben en cada regeneración.

### `Output/outlook_import.csv`

Codificación UTF-8 con BOM, con tres columnas: `To`, `Subject`, `Body`.

### `Output/envios.docx`

Documento Word con un registro por página (destinatario con su nombre y correo, asunto y cuerpo). Está pensado para **revisar** las notificaciones antes de enviarlas.

### `Output/eml/` y `Output/eml_manual/` (opción 3)

Un archivo `.eml` por registro, numerado y con el correo del destinatario en el nombre (p. ej. `001_nombre@universidad.edu.eml`). `eml/` procede de `outlook_import.csv` y `eml_manual/` de `outlook_import_manual.csv`.

- Cada vez que se usa la opción 3 **se borran los `.eml` anteriores** de ambas carpetas, para evitar envíos repetidos.
- Los mensajes idénticos (mismo correo, asunto y cuerpo) se generan una sola vez. Las filas sin correo válido o sin cuerpo se omiten y se avisa.
- Si `outlook_import_manual.csv` es anterior a `outlook_import.csv`, el programa avisa de que puede ser de otro artículo citante y pregunta si se incluye. Respuesta recomendada en caso de duda: **no**.
- Si la opción 1 o la 2 no generan ninguna notificación, el CSV anterior **no se borra**. En ese caso no uses la opción 3, o elimina antes el CSV antiguo.

### `Output/ArticleCited.log`

Registro acumulativo con fecha y hora: artículos no resueltos, autores sin correo, respuestas HTTP distintas de 200 y errores de red.

> Los ficheros de salida se **sobrescriben** en cada ejecución. Si quieres conservar los de una ejecución anterior, cámbiales el nombre o muévelos fuera de `Output/`. Si un fichero está abierto en Excel o Word, el programa avisa de que no puede escribirlo: ciérralo y repite el proceso.

### Resumen final

Al terminar se muestran: referencias leídas (con DOI, resueltas por búsqueda y sin resolver), autores procesados, correos obtenidos de Crossref y de ORCID, autores sin correo y total de notificaciones.

---

## 12. Limitaciones y buenas prácticas

- **Revisa siempre las notificaciones antes de enviarlas.** Hay dos fuentes de posible error:
  - *Artículos hallados por búsqueda* (sin DOI): aunque se verifica el título, conviene echar un vistazo a la columna «Origen del artículo» y comprobar los que no vienen de un DOI.
  - *Búsqueda en ORCID por nombre*: se toma el primer resultado, y con autores homónimos podría corresponder a otra persona. Contrasta el correo con la afiliación y el ORCID. Cuando el ORCID viene de Crossref u OpenAlex este riesgo desaparece.
- **Crossref rara vez incluye correos**, y en ORCID solo aparecen los que el investigador ha hecho públicos. Es normal que una parte de los autores quede en *Pendientes*, y para eso está la opción 2.
- **No todo se encuentra por búsqueda.** Libros, capítulos, informes, tesis o documentos institucionales a menudo no están en Crossref ni en OpenAlex; irán a *Pendientes*.
- Las **referencias mal formadas o muy abreviadas** pueden no superar la verificación del título.
- **Más autores implican más consultas**, así que el procesamiento es más lento que en versiones anteriores. Las API externas pueden tener límites de uso o caídas temporales: el programa registra el error y continúa.
- Los datos personales (nombres, correos) deben tratarse conforme a la normativa de protección de datos aplicable en tu institución.

---

## 13. Solución de problemas

| Síntoma | Causa probable | Solución |
|---|---|---|
| «No se encuentra el fichero de referencias» | `referencias.txt` no está en la carpeta raíz del programa | Colócalo junto a `ArticleCited.py`, o cambia el nombre en *Configuración general* |
| Muchas referencias en *Pendientes* por «no se han encontrado los datos» | Referencias sin DOI de libros, informes, etc.; o umbral demasiado alto | Añade el DOI si existe; prueba a bajar el umbral a 0.75-0.80 |
| Aparecen artículos que no corresponden a la referencia | Umbral demasiado bajo | Sube el umbral (0.90-0.95) |
| Procesamiento muy lento | Muchos autores y consultas externas | Desactiva la afiliación de OpenAlex o la búsqueda sin DOI en *Configuración general* |
| Muchos autores sin correo | Crossref y ORCID no tienen correo público | Es esperable; consulta la web de la revista o la afiliación |
| Mensajes en el idioma equivocado | Título muy corto o referencia ambigua | Revisa la columna «Idioma» del Excel; ajusta el idioma predeterminado |
| La interfaz está en un idioma que no quiero | Elegido en la primera ejecución | *Configuración general* → opción 3 |
| Caracteres extraños al abrir el CSV | Programa que no reconoce UTF-8 | Importa el CSV indicando codificación UTF-8 |
| Aviso de `ArticleCited.conf` ilegible | Error de sintaxis al editar a mano | Revisa el sangrado de las líneas; se ha guardado una copia `.bak` |
| `ModuleNotFoundError` | Falta instalar una librería | Ejecuta el comando `pip install` de la sección 3 |
| La opción 2 dice que no encuentra `referencias_filtradas.xlsx` | Aún no se ha ejecutado la opción 1 | Procesa primero las referencias |
| La opción 2 no puede leer el Excel | Excel lo tiene abierto y bloqueado | Guarda y cierra el Excel, y repite |
| La opción 2 dice «correo no válido» | Hay espacios, varios correos en una celda o un formato incorrecto | Deja una sola dirección por celda |
| La opción 2 no encuentra correos | La columna amarilla está vacía, o no se ha guardado el Excel | Escribe los correos y guarda el fichero |
| El `.eml` se abre como mensaje recibido y no se puede enviar | Nuevo Outlook, Outlook para Mac o web | Ábrelo con el Outlook clásico para Windows |
| La opción 3 no encuentra ningún CSV | Aún no se han generado notificaciones | Ejecuta la opción 1 |
| La opción 3 no puede leer el CSV | Codificación o columnas modificadas | Guárdalo como CSV UTF-8 con las columnas `To`, `Subject`, `Body` |
| Errores de conexión en el log | Sin internet o servicio externo caído | Reintenta más tarde; consulta `Output/ArticleCited.log` |

---

## 14. Estructura del código

| Bloque | Funciones principales |
|---|---|
| Textos de la interfaz | `TEXTOS`, `t`, `estableix_idioma_ui` |
| Configuración | `carrega_config`, `guarda_config`, `CONFIG_PER_DEFECTE` |
| Extracción de texto | `extreu_doi`, `extreu_orcid` |
| Idioma de los mensajes | `detecta_idioma_text`, `determina_idioma` |
| Correos | `valida_correu` |
| Coincidencia de títulos | `paraules`, `coincideix` |
| Crossref | `parseja_obra`, `buscar_metadades_crossref`, `buscar_obra_crossref` |
| OpenAlex | `buscar_obra_openalex`, `cercar_openalex` |
| ORCID | `buscar_correu_orcid` |
| Resolución | `resol_article`, `troba_correu` |
| Mensajes | `omple`, `construeix_missatge` |
| Procesamiento | `processa_referencies`, `escriu_sortides`, `formata_pendents`, `enllac_article` |
| Regeneración manual | `regenera_manuals`, `noms_possibles` |
| Archivos `.eml` | `llegeix_csv`, `crea_eml`, `genera_eml` |
| Menús | `menu_missatges`, `edita_idioma`, `afegeix_idioma`, `elimina_idioma`, `menu_general`, `tria_idioma_interficie`, `main` |

**Para añadir o corregir un texto de la interfaz** se edita el diccionario `TEXTOS`. Cada entrada tiene tres versiones, en este orden: catalán, castellano e inglés.

```python
'adeu': ('Fins aviat.', 'Hasta pronto.', 'Goodbye.'),
```

Los textos de las notificaciones, en cambio, no están en el código: se editan desde los menús.

---

## 15. Historial de versiones

| Versión | Cambios |
|---|---|
| **3.3** | Generación de borradores `.eml` a partir de `outlook_import.csv` y `outlook_import_manual.csv` (nueva opción 3 del menú). Readme completado. |
| 3.2 | Nuevo nombre: ArticleCited. Estructura de carpetas (`Conf/`, `Output/`). Hoja *Pendientes* con una fila por autor, enlace al artículo y columna para el correo manual. Nueva opción 2 del menú: regeneración de mensajes con los correos añadidos a mano. Autor de contacto en la cabecera. Firmas por defecto sin nombre de revista. |
| 3.1 | Interfaz completa en catalán, castellano e inglés. Procesamiento de todos los autores de cada artículo. Las referencias sin DOI se buscan en Crossref y OpenAlex con verificación de título. Hoja *Pendientes* en el Excel. Uso directo del ORCID cuando se conoce. Nuevas columnas de trazabilidad. Nuevos ajustes: búsqueda sin DOI y umbral de coincidencia. |
| 3.0 | Interfaz por menús. Mensajes configurables por idioma (asunto, saludo, cuerpo y firma) con marcadores. Alta y baja de idiomas. Configuración persistente en un archivo de configuración. Opción para desactivar OpenAlex. |
| 2.3 | Corrección de la expresión regular del DOI (no reconocía ninguno). Búsqueda en ORCID por nombre y apellidos por separado. Validación del correo de Crossref. Prioridad real de detección de idioma. Registro de errores en un archivo de registro. |
