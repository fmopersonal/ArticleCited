#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ArticleCited v3.3
Llicència: Creative Commons Attribution 4.0 International (CC BY 4.0)
Autors originals: Francesc Martínez-Olmo, Felipe González-Catalán i Fernando Lillo-Fuentes
Autor de contacte: Francesc Martínez-Olmo (fmartinezo@ub.edu)
Amb assistència de Microsoft M365 Copilot (versions inicials) i Claude Sonnet 5.5
(Anthropic). v3.3 amb assistència de Claude Sonnet 5.6 (Anthropic).

v3.3 — Novetats respecte de la v3.2:
  * Nova opció del menú principal: genera un fitxer .eml (esborrany per a
    Outlook) per cada registre d'outlook_import.csv i, si existeix,
    d'outlook_import_manual.csv. Es desen a Output/eml/ i Output/eml_manual/.

v3.2 — Novetats respecte de la v3.1:
  * El programa passa a dir-se ArticleCited.
  * Estructura de carpetes: el programa i el fitxer de referències són a l'arrel;
    els fitxers de sortida es creen a Output/ i la configuració (ArticleCited.conf
    i readme.md) és a Conf/.
  * El full "Pendents" de l'Excel té ara una fila per cada autor sense correu
    localitzat, amb l'enllaç a l'article i una columna on l'editor pot afegir
    el correu a mà.
  * Nova opció del menú principal: regenera els missatges dels autors als quals
    l'editor ha afegit el correu manualment al full "Pendents".

v3.1 — Novetats respecte de la v3.0:
  * Tota la interfície (menús, missatges, resum, fitxers de sortida) es pot
    mostrar en català, castellà o anglès. Es tria a la primera execució i es
    pot canviar a "Configuració general".
  * Es processen TOTS els autors de cada article, no només el primer. Cada
    autor amb correu rep la seva pròpia notificació.
  * Les referències sense DOI ja no s'exclouen: se'n cerquen les dades a
    Crossref i, si no hi són, a OpenAlex, i només es donen per bones si el
    títol trobat coincideix amb el de la referència. Les que no es poden
    resoldre (o els autors sense correu) queden llistats al full "Pendents"
    de l'Excel.
  * Si l'autor té ORCID a Crossref/OpenAlex, s'usa directament (evita
    confusions entre homònims).

Marcadors disponibles dins dels textos dels missatges:
    {titol}           títol de l'article citat
    {autor}           nom complet de l'autor destinatari
    {article_citant}  referència de l'article citant
    {doi}             DOI de l'article citat
"""

import configparser
import copy
import logging
import re
import shutil
import unicodedata
from email import policy
from email.message import EmailMessage
from functools import lru_cache
from pathlib import Path
from urllib.parse import quote

import requests
import pandas as pd
from tqdm import tqdm
from langdetect import detect, DetectorFactory
from docx import Document

# Perquè la detecció d'idioma doni sempre el mateix resultat
DetectorFactory.seed = 0

# ---------------------------------------------------------------------------
# Estructura de carpetes (relativa a la ubicació d'aquest script)
#   ArticleCited.py, referencias.txt  -> arrel
#   Output/                           -> fitxers de sortida i registre
#   Conf/                             -> ArticleCited.conf i readme.md
# ---------------------------------------------------------------------------
BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = BASE_DIR / 'Output'
CONF_DIR = BASE_DIR / 'Conf'
OUTPUT_DIR.mkdir(exist_ok=True)

FITXER_EXCEL = 'referencias_filtradas.xlsx'
FITXER_CSV = 'outlook_import.csv'
FITXER_DOCX = 'envios.docx'
FITXER_LOG = 'ArticleCited.log'
FITXER_EXCEL_MANUAL = 'referencias_manuales.xlsx'
FITXER_CSV_MANUAL = 'outlook_import_manual.csv'
FITXER_DOCX_MANUAL = 'envios_manual.docx'
CARPETA_EML = 'eml'
CARPETA_EML_MANUAL = 'eml_manual'

logging.basicConfig(
    filename=OUTPUT_DIR / FITXER_LOG,
    level=logging.INFO,
    format='%(asctime)s | %(levelname)s | %(message)s'
)

VERSIO = '3.3'
NOM_PROGRAMA = 'ArticleCited'
HEADERS = {'User-Agent': f'{NOM_PROGRAMA}/{VERSIO}'}
EMAIL_REGEX = re.compile(r'^[^@\s]+@[^@\s]+\.[^@\s]+$')
ORCID_REGEX = re.compile(r'(\d{4}-\d{4}-\d{4}-\d{3}[\dXx])')


# ===========================================================================
# TEXTOS DE LA INTERFÍCIA (català, castellà, anglès)
# ===========================================================================
IDIOMES_UI = ('ca', 'es', 'en')
NOMS_UI = {'ca': 'Català', 'es': 'Español', 'en': 'English'}
IDIOMA_UI = 'ca'   # canvia en carregar la configuració

# Cada entrada: (català, castellà, anglès)
TEXTOS = {
    # --- Menú principal ---------------------------------------------------
    'menu_proces': ('Processar referències i generar notificacions',
                    'Procesar referencias y generar notificaciones',
                    'Process references and generate notifications'),
    'menu_regenera': ('Regenerar missatges amb els correus afegits a mà',
                      'Regenerar mensajes con los correos añadidos a mano',
                      'Regenerate messages with manually added emails'),
    'menu_eml': ('Generar fitxers .eml per a Outlook',
                 'Generar archivos .eml para Outlook',
                 'Generate .eml files for Outlook'),
    'menu_missatges': ('Editar missatges per idioma',
                       'Editar mensajes por idioma',
                       'Edit messages by language'),
    'menu_general': ('Configuració general', 'Configuración general',
                     'General settings'),
    'menu_restaura': ('Restaurar tota la configuració per defecte',
                      'Restaurar la configuración predeterminada',
                      'Restore all default settings'),
    'menu_sortir': ('Sortir', 'Salir', 'Exit'),
    'opcio': ('Opció: ', 'Opción: ', 'Option: '),
    'opcio_invalida': ('Opció no vàlida.', 'Opción no válida.', 'Invalid option.'),
    'adeu': ('Fins aviat.', 'Hasta pronto.', 'Goodbye.'),
    'sn': ('(s/n)', '(s/n)', '(y/n)'),
    'ok_desat': ('✔ Desat.', '✔ Guardado.', '✔ Saved.'),
    'confirma_perdre': ('Es perdran els textos que has personalitzat. Segur?',
                        'Se perderán los textos que has personalizado. ¿Seguro?',
                        'Your customised texts will be lost. Are you sure?'),
    'ok_restaurat_tot': ('✔ Configuració restaurada.',
                         '✔ Configuración restaurada.',
                         '✔ Settings restored.'),
    'prem_enter': ('Prem ENTER per tornar al menú...',
                   'Pulsa ENTER para volver al menú...',
                   'Press ENTER to return to the menu...'),
    'tornar': ('  0. Tornar', '  0. Volver', '  0. Back'),

    # --- Menú de missatges per idioma ------------------------------------
    'cap_missatges': ('MISSATGES PER IDIOMA', 'MENSAJES POR IDIOMA',
                      'MESSAGES BY LANGUAGE'),
    'marca_defecte': (' (per defecte)', ' (predeterminado)', ' (default)'),
    'opt_afegir': ('  A. Afegir un idioma', '  A. Añadir un idioma',
                   '  A. Add a language'),
    'opt_eliminar': ('  E. Eliminar un idioma', '  E. Eliminar un idioma',
                     '  E. Delete a language'),
    'tria_idioma': ('Tria un idioma (número) o una opció: ',
                    'Elige un idioma (número) o una opción: ',
                    'Choose a language (number) or an option: '),
    'codi_idioma': ("Codi de l'idioma (2-3 lletres, p. ex. fr, de, pt): ",
                    'Código del idioma (2-3 letras, p. ej. fr, de, pt): ',
                    'Language code (2-3 letters, e.g. fr, de, pt): '),
    'codi_invalid': ('Codi no vàlid.', 'Código no válido.', 'Invalid code.'),
    'idioma_existeix': ('Aquest idioma ja existeix.',
                        'Este idioma ya existe.',
                        'This language already exists.'),
    'idioma_no_existeix': ("Aquest idioma no existeix.",
                           'Este idioma no existe.',
                           'This language does not exist.'),
    'nom_idioma_prompt': ("Nom de l'idioma (p. ex. Français): ",
                          'Nombre del idioma (p. ej. Français): ',
                          'Language name (e.g. Français): '),
    'idioma_afegit': ('✔ Idioma {codi} afegit. Ara pots traduir-ne els textos.',
                      '✔ Idioma {codi} añadido. Ahora puedes traducir sus textos.',
                      '✔ Language {codi} added. You can now translate its texts.'),
    'minim_un': ('Ha de quedar com a mínim un idioma.',
                 'Debe quedar al menos un idioma.',
                 'At least one language must remain.'),
    'no_elim_defecte': ("No es pot eliminar l'idioma per defecte. Canvia'l abans a "
                        'Configuració general.',
                        'No se puede eliminar el idioma predeterminado. Cámbialo '
                        'antes en Configuración general.',
                        'The default language cannot be deleted. Change it first '
                        'in General settings.'),
    'codi_eliminar': ("Codi de l'idioma a eliminar: ",
                      'Código de idioma que quieres eliminar: ',
                      'Code of the language to delete: '),
    'confirma_eliminar': ('Segur que vols eliminar {codi}?',
                          '¿Seguro que quieres eliminar {codi}?',
                          'Are you sure you want to delete {codi}?'),
    'idioma_eliminat': ('✔ Idioma eliminat.', '✔ Idioma eliminado.',
                        '✔ Language deleted.'),

    # --- Edició d'un idioma ----------------------------------------------
    'cap_edita': ('MISSATGE EN {codi} — {nom}', 'MENSAJE EN {codi} — {nom}',
                  'MESSAGE IN {codi} — {nom}'),
    'camp_assumpte': ('Assumpte', 'Asunto', 'Subject'),
    'camp_salutacio': ('Salutació', 'Saludo', 'Greeting'),
    'camp_cos': ('Cos del missatge', 'Cuerpo del mensaje', 'Message body'),
    'camp_signatura': ('Signatura', 'Firma', 'Signature'),
    'camp_nom': ("Nom de l'idioma", 'Nombre del idioma', 'Language name'),
    'edit_previ': ('Previsualitzar el missatge', 'Previsualizar el mensaje',
                   'Preview the message'),
    'edit_restaura': ("Restaurar els valors per defecte d'aquest idioma",
                      'Restaurar los valores por defecto de este idioma',
                      'Restore the default values for this language'),
    'segur': ('Segur?', '¿Seguro?', 'Are you sure?'),
    'restaurat': ('✔ Valors restaurats.', '✔ Valores restaurados.',
                  '✔ Values restored.'),
    'sense_defecte': ("Aquest idioma no té valors per defecte (l'has afegit tu).",
                      'Este idioma no tiene valores por defecto (lo has añadido tú).',
                      'This language has no default values (you added it).'),
    'valor_actual': ('Valor actual: {valor}', 'Valor actual: {valor}',
                     'Current value: {valor}'),
    'enter_mantenir': ('{etiqueta} (Enter = mantenir): ',
                       '{etiqueta} (Enter = mantener): ',
                       '{etiqueta} (Enter = keep): '),
    'text_actual': ('{etiqueta} actual:', '{etiqueta} actual:',
                    'Current {etiqueta}:'),
    'ml_ajuda': (
        "Escriu el text nou, línia a línia (una línia buida = paràgraf en blanc).\n"
        "Per acabar, escriu un punt (.) tot sol en una línia.\n"
        "Si escrius el punt de seguida, es manté el text actual.",
        "Escribe el texto nuevo, línea a línea (una línea vacía = párrafo en blanco).\n"
        "Para terminar, escribe un punto (.) solo en una línea.\n"
        "Si escribes el punto de inmediato, se mantiene el texto actual.",
        "Type the new text line by line (an empty line = blank paragraph).\n"
        "To finish, type a single full stop (.) on a line by itself.\n"
        "If you type it straight away, the current text is kept."),
    'marcadors': ('Marcadors: {titol}  {autor}  {article_citant}  {doi}',
                  'Marcadores: {titol}  {autor}  {article_citant}  {doi}',
                  'Placeholders: {titol}  {autor}  {article_citant}  {doi}'),
    'previ_cap': ('PREVISUALITZACIÓ ({codi})', 'PREVISUALIZACIÓN ({codi})',
                  'PREVIEW ({codi})'),
    'previ_assumpte': ('Assumpte: {assumpte}', 'Asunto: {assumpte}',
                       'Subject: {assumpte}'),
    'ex_titol': ("Títol d'exemple de l'article citat",
                 'Título de ejemplo del artículo citado',
                 'Sample title of the cited article'),
    'ex_citant': ("Cognom, N. (2026). Títol de l'article citant. "
                  "Revista d'Exemple, 1(1), 1-10.",
                  'Apellido, N. (2026). Título del artículo citante. '
                  'Revista de Ejemplo, 1(1), 1-10.',
                  'Surname, N. (2026). Title of the citing article. '
                  'Example Journal, 1(1), 1-10.'),

    # --- Configuració general --------------------------------------------
    'cap_general': ('CONFIGURACIÓ GENERAL', 'CONFIGURACIÓN GENERAL',
                    'GENERAL SETTINGS'),
    'gen_fitxer': ('Fitxer de referències', 'Fichero de referencias',
                   'References file'),
    'gen_idioma_msg': ('Idioma per defecte dels missatges',
                       'Idioma predeterminado de los mensajes',
                       'Default language of the messages'),
    'gen_idioma_ui': ('Idioma de la interfície', 'Idioma de la interfaz',
                      'Interface language'),
    'gen_openalex': ('Afiliació a OpenAlex', 'Afiliación en OpenAlex',
                     'Affiliation from OpenAlex'),
    'gen_sense_doi': ('Cercar referències sense DOI',
                      'Buscar referencias sin DOI',
                      'Search references without a DOI'),
    'gen_llindar': ('Llindar de coincidència de títol',
                    'Umbral de coincidencia del título',
                    'Title match threshold'),
    'si': ('sí', 'sí', 'yes'),
    'no': ('no', 'no', 'no'),
    'activat': ('activada', 'activada', 'enabled'),
    'desactivat': ('desactivada', 'desactivada', 'disabled'),
    'ok_estat': ('✔ {opcio}: {estat}.', '✔ {opcio}: {estat}.', '✔ {opcio}: {estat}.'),
    'nom_fitxer': ('Nom del fitxer', 'Nombre del fichero', 'File name'),
    'idiomes_disponibles': ('Idiomes disponibles: {llista}',
                            'Idiomas disponibles: {llista}',
                            'Available languages: {llista}'),
    'codi_defecte': ("Codi de l'idioma per defecte: ",
                     'Código del idioma predeterminado: ',
                     'Code of the default language: '),
    'llindar_prompt': ('Nou llindar (0.50-1.00): ', 'Nuevo umbral (0.50-1.00): ',
                       'New threshold (0.50-1.00): '),
    'llindar_invalid': ('Valor no vàlid: ha de ser un nombre entre 0.50 i 1.00.',
                        'Valor no válido: debe ser un número entre 0.50 y 1.00.',
                        'Invalid value: it must be a number between 0.50 and 1.00.'),
    'tria_ui_prompt': ('Idioma / Language: ', 'Idioma / Language: ',
                       'Idioma / Language: '),

    # --- Processament -----------------------------------------------------
    'err_fitxer': ('\n⚠ No es troba el fitxer de referències: {fitxer}\n'
                   '  Pots canviar-ne el nom a: Configuració general.',
                   '\n⚠ No se encuentra el fichero de referencias: {fitxer}\n'
                   '  Puedes cambiar su nombre en: Configuración general.',
                   '\n⚠ References file not found: {fitxer}\n'
                   '  You can change its name in: General settings.'),
    'err_fitxer_buit': ('\n⚠ El fitxer {fitxer} és buit.',
                        '\n⚠ El fichero {fitxer} está vacío.',
                        '\n⚠ The file {fitxer} is empty.'),
    'demana_citant': ("\nReferència completa de l'article citant:\n> ",
                      '\nReferencia completa del artículo citante:\n> ',
                      '\nFull reference of the citing article:\n> '),
    'cancel': ('Operació cancel·lada: cal indicar la referència citant.',
               'Operación cancelada: hay que indicar la referencia citante.',
               'Operation cancelled: the citing reference is required.'),
    'progres': ('Processant referències', 'Procesando referencias',
                'Processing references'),
    'motiu_no_resolt': ("No s'han trobat les dades de l'article",
                        'No se han encontrado los datos del artículo',
                        'Article data could not be found'),
    'motiu_sense_autors': ("L'article no té autors a les fonts consultades",
                           'El artículo no tiene autores en las fuentes consultadas',
                           'The article lists no authors in the sources consulted'),
    'motiu_sense_correu': ('Autor sense correu localitzat',
                           'No se ha localizado la dirección de correo electrónico',
                           'Author with no email found'),
    'origen_doi': ('DOI (Crossref)', 'DOI (Crossref)', 'DOI (Crossref)'),
    'origen_crossref': ('Cerca per referència (Crossref)',
                        'Búsqueda por referencia (Crossref)',
                        'Reference search (Crossref)'),
    'origen_openalex': ('Cerca per referència (OpenAlex)',
                        'Búsqueda por referencia (OpenAlex)',
                        'Reference search (OpenAlex)'),
    'font_crossref': ('Crossref', 'Crossref', 'Crossref'),
    'font_orcid': ('ORCID', 'ORCID', 'ORCID'),
    'font_manual': ('Manual', 'Manual', 'Manual'),
    'log_no_resolt': ('Article no resolt: {ref}', 'Artículo no resuelto: {ref}',
                      'Unresolved article: {ref}'),
    'log_sense_correu': ('{ref} | {autor} sense correu',
                         '{ref} | {autor} sin correo',
                         '{ref} | {autor} no email'),
    'log_conf': ('ArticleCited.conf il·legible ({error}); còpia a {copia}',
                 'ArticleCited.conf ilegible ({error}); copia en {copia}',
                 'ArticleCited.conf unreadable ({error}); backup at {copia}'),

    # --- Resum final -------------------------------------------------------
    'r_titol': ('RESUM FINAL', 'RESUMEN FINAL', 'FINAL SUMMARY'),
    'r_llegides': ('Referències llegides', 'Referencias leídas',
                   'References read'),
    'r_amb_doi': ('  amb DOI', '  con DOI', '  with a DOI'),
    'r_per_cerca': ('  resoltes per cerca (sense DOI)',
                    '  resueltas por búsqueda (sin DOI)',
                    '  resolved by search (no DOI)'),
    'r_no_resoltes': ("  sense poder resoldre", '  sin poder resolver',
                      '  unresolved'),
    'r_autors': ('Autors processats', 'Autores procesados', 'Authors processed'),
    'r_correu_crossref': ('  correus de Crossref', '  correos de Crossref',
                          '  emails from Crossref'),
    'r_correu_orcid': ('  correus d\'ORCID', '  correos de ORCID',
                       '  emails from ORCID'),
    'r_sense_correu': ('  autors sense correu', '  autores sin correo',
                       '  authors without email'),
    'r_notificacions': ('Total notificacions', 'Total de notificaciones',
                        'Total notifications'),
    'r_fitxers': ('Fitxers a la carpeta Output: referencias_filtradas.xlsx, '
                  'outlook_import.csv, envios.docx, ArticleCited.log',
                  'Ficheros en la carpeta Output: referencias_filtradas.xlsx, '
                  'outlook_import.csv, envios.docx, ArticleCited.log',
                  'Files in the Output folder: referencias_filtradas.xlsx, '
                  'outlook_import.csv, envios.docx, ArticleCited.log'),

    # --- Capçaleres dels fitxers de sortida ------------------------------
    'col_correu': ('Correu', 'Correo', 'Email'),
    'col_autor': ('Autor', 'Autor', 'Author'),
    'col_titol': ('Títol', 'Título', 'Title'),
    'col_doi': ('DOI', 'DOI', 'DOI'),
    'col_idioma': ('Idioma', 'Idioma', 'Language'),
    'col_origen_article': ("Origen de l'article", 'Origen del artículo',
                           'Article source'),
    'col_origen_correu': ('Origen del correu', 'Origen del correo',
                          'Email source'),
    'col_orcid': ('ORCID', 'ORCID', 'ORCID'),
    'col_openalex': ('OpenAlex', 'OpenAlex', 'OpenAlex'),
    'col_afiliacio': ('Afiliació', 'Afiliación', 'Affiliation'),
    'col_assumpte': ('Assumpte', 'Asunto', 'Subject'),
    'col_cos': ('Cos', 'Cuerpo', 'Body'),
    'col_referencia': ('Referència', 'Referencia', 'Reference'),
    'col_motiu': ('Motiu', 'Motivo', 'Reason'),
    'col_enllac': ("Enllaç a l'article", 'Enlace al artículo', 'Link to the article'),
    'col_correu_manual': ('Correu (afegir a mà)', 'Correo (añadir a mano)',
                          'Email (add manually)'),
    'col_article_citant': ('Article citant', 'Artículo citante', 'Citing article'),
    'full_notificacions': ('Notificacions', 'Notificaciones', 'Notifications'),
    'full_pendents': ('Pendents', 'Pendientes', 'Pending'),
    'docx_titol': ('Notificacions ArticleCited', 'Notificaciones ArticleCited',
                   'ArticleCited notifications'),
    'docx_registre': ('Registre {n}', 'Registro {n}', 'Record {n}'),
    'docx_destinatari': ('Destinatari', 'Destinatario', 'Recipient'),
    'docx_assumpte': ('Assumpte', 'Asunto', 'Subject'),

    # --- Regeneració amb correus afegits a mà -----------------------------
    'err_sense_excel': ("\n⚠ No es troba {fitxer}.\n"
                        "  Primer cal processar les referències (opció 1).",
                        "\n⚠ No se encuentra {fitxer}.\n"
                        "  Primero hay que procesar las referencias (opción 1).",
                        "\n⚠ {fitxer} not found.\n"
                        "  Process the references first (option 1)."),
    'err_lectura_excel': ("\n⚠ No s'ha pogut llegir {fitxer} ({error}).\n"
                          "  Si el tens obert a l'Excel, desa'l i torna-ho a provar.",
                          "\n⚠ No se ha podido leer {fitxer} ({error}).\n"
                          "  Si lo tienes abierto en Excel, guárdalo y vuelve a probar.",
                          "\n⚠ {fitxer} could not be read ({error}).\n"
                          "  If it is open in Excel, save it and try again."),
    'err_sense_full': ('\n⚠ El fitxer no té el full «{full}».',
                       '\n⚠ El fichero no tiene la hoja «{full}».',
                       '\n⚠ The file has no sheet called "{full}".'),
    'err_sense_columnes': ("\n⚠ Al full no es troben les columnes «{autor}» i «{correu}».",
                           "\n⚠ En la hoja no se encuentran las columnas «{autor}» y «{correu}».",
                           '\n⚠ The sheet has no "{autor}" and "{correu}" columns.'),
    'err_escriptura': ("\n⚠ No s'ha pogut escriure {fitxer}. Tanca'l si el tens obert "
                       "i torna-ho a provar.",
                       "\n⚠ No se ha podido escribir {fitxer}. Ciérralo si lo tienes "
                       "abierto y vuelve a probar.",
                       "\n⚠ {fitxer} could not be written. Close it if it is open "
                       "and try again."),
    'rg_sense_correus': ("\nNo hi ha cap correu afegit a mà a la columna «{col}» "
                         "del full «{full}».",
                         "\nNo hay ningún correo añadido a mano en la columna «{col}» "
                         "de la hoja «{full}».",
                         '\nNo manually added email found in the "{col}" column of '
                         'the "{full}" sheet.'),
    'rg_demana_citant': ("\nHi ha files sense l'article citant. "
                         "Referència completa de l'article citant:\n> ",
                         "\nHay filas sin el artículo citante. "
                         "Referencia completa del artículo citante:\n> ",
                         '\nSome rows have no citing article. '
                         'Full reference of the citing article:\n> '),
    'rg_invalid': ('  ⚠ Correu no vàlid o sense autor: {autor} → {correu}',
                   '  ⚠ Correo no válido o sin autor: {autor} → {correu}',
                   '  ⚠ Invalid email or missing author: {autor} → {correu}'),
    'rg_titol': ('RESUM DE LA REGENERACIÓ', 'RESUMEN DE LA REGENERACIÓN',
                 'REGENERATION SUMMARY'),
    'rg_llegits': ('Correus afegits a mà', 'Correos añadidos a mano',
                   'Manually added emails'),
    'rg_invalids': ('  no vàlids o sense autor', '  no válidos o sin autor',
                    '  invalid or without author'),
    'rg_duplicats': ('  duplicats', '  duplicados', '  duplicates'),
    'rg_notificacions': ('Notificacions generades', 'Notificaciones generadas',
                         'Notifications generated'),
    'rg_fitxers': ('Fitxers a la carpeta Output: referencias_manuales.xlsx, '
                   'outlook_import_manual.csv, envios_manual.docx',
                   'Ficheros en la carpeta Output: referencias_manuales.xlsx, '
                   'outlook_import_manual.csv, envios_manual.docx',
                   'Files in the Output folder: referencias_manuales.xlsx, '
                   'outlook_import_manual.csv, envios_manual.docx'),

    # --- Fitxers .eml ----------------------------------------------------
    'eml_sense_csv': ('\n⚠ No es troba cap CSV a la carpeta Output. '
                      'Primer cal processar les referències (opció 1).',
                      '\n⚠ No se encuentra ningún CSV en la carpeta Output. '
                      'Primero hay que procesar las referencias (opción 1).',
                      '\n⚠ No CSV file found in the Output folder. '
                      'Process the references first (option 1).'),
    'eml_manual_antic': ('\n⚠ {manual} és anterior a {principal}: pot ser d\'una '
                         'execució anterior.',
                         '\n⚠ {manual} es anterior a {principal}: puede ser de una '
                         'ejecución anterior.',
                         '\n⚠ {manual} is older than {principal}: it may belong to '
                         'a previous run.'),
    'eml_incloure': ('Vols incloure\'l igualment?', '¿Quieres incluirlo de todos modos?',
                     'Include it anyway?'),
    'eml_err_csv': ('\n⚠ No s\'ha pogut llegir {fitxer} ({error}).',
                    '\n⚠ No se ha podido leer {fitxer} ({error}).',
                    '\n⚠ {fitxer} could not be read ({error}).'),
    'eml_err_columnes': ('falten les columnes To, Subject i Body',
                         'faltan las columnas To, Subject y Body',
                         'the To, Subject and Body columns are missing'),
    'eml_fila_invalida': ('  ⚠ {fitxer}, fila {fila}: no s\'ha generat ({correu})',
                          '  ⚠ {fitxer}, fila {fila}: no se ha generado ({correu})',
                          '  ⚠ {fitxer}, row {fila}: not generated ({correu})'),
    'eml_err_carpeta': ('\n⚠ No s\'han pogut esborrar els .eml anteriors ({error}). '
                        'Tanca\'ls i torna-ho a provar.',
                        '\n⚠ No se han podido borrar los .eml anteriores ({error}). '
                        'Ciérralos y vuelve a probar.',
                        '\n⚠ The previous .eml files could not be deleted ({error}). '
                        'Close them and try again.'),
    'eml_resum': ('{fitxer}: {n} fitxers .eml a {carpeta}',
                  '{fitxer}: {n} archivos .eml en {carpeta}',
                  '{fitxer}: {n} .eml files in {carpeta}'),
    'eml_duplicats': ('Duplicats omesos: {n}', 'Duplicados omitidos: {n}',
                      'Duplicates skipped: {n}'),

    # --- Configuració il·legible -----------------------------------------
    'conf_illegible': (
        "\n⚠ No s'ha pogut llegir {fitxer} ({error}).\n"
        "  S'ha desat una còpia a {copia} i s'usen els valors per defecte.",
        "\n⚠ No se ha podido leer {fitxer} ({error}).\n"
        "  Se ha guardado una copia en {copia} y se usan los valores por defecto.",
        "\n⚠ {fitxer} could not be read ({error}).\n"
        "  A backup was saved at {copia} and the default values are used."),
}

def t(clau, **dades):
    """Torna el text de la interfície en l'idioma actual."""
    text = TEXTOS[clau][IDIOMES_UI.index(IDIOMA_UI)]
    return text.format(**dades) if dades else text


def estableix_idioma_ui(codi):
    global IDIOMA_UI
    IDIOMA_UI = codi if codi in IDIOMES_UI else 'ca'


# ===========================================================================
# CONFIGURACIÓ
# ===========================================================================
CONFIG_FILE = CONF_DIR / 'ArticleCited.conf'
PREFIX = 'missatge_'          # cada idioma de missatge és una secció
CAMPS = ['assumpte', 'salutacio', 'cos', 'signatura']
CAMPS_MULTILINIA = {'cos', 'signatura'}

CONFIG_PER_DEFECTE = {
    'general': {
        'fitxer_referencies': 'referencias.txt',
        'idioma_per_defecte': 'en',
        'idioma_interficie': 'ca',
        'cercar_openalex': True,
        'cercar_sense_doi': True,
        'llindar_coincidencia': 0.85,
    },
    'idiomes': {
        'ca': {
            'nom': 'Català',
            'assumpte': 'El seu article ha estat citat',
            'salutacio': 'Benvolgut/da,',
            'cos': ('Ens complau informar-lo/la que el seu article:\n\n'
                    '"{titol}"\n\n'
                    'ha estat citat a:\n\n'
                    '{article_citant}'),
            'signatura': 'Equip Editorial',
        },
        'es': {
            'nom': 'Español',
            'assumpte': 'Su artículo ha sido citado',
            'salutacio': 'Estimado/a:',
            'cos': ('Nos complace informarle de que su artículo:\n\n'
                    '"{titol}"\n\n'
                    'ha sido citado en:\n\n'
                    '{article_citant}'),
            'signatura': 'Equipo Editorial',
        },
        'en': {
            'nom': 'English',
            'assumpte': 'Your article has been cited',
            'salutacio': 'Dear colleague,',
            'cos': ('Your article:\n\n'
                    '"{titol}"\n\n'
                    'has been cited in:\n\n'
                    '{article_citant}'),
            'signatura': 'Editorial Team',
        },
    },
}


def nou_parser():
    """Lector/escriptor d'arxius INI (sense interpolació de '%')."""
    return configparser.ConfigParser(interpolation=None, delimiters=('=',))


def carrega_config():
    """Llegeix Conf/ArticleCited.conf i el completa amb els valors per defecte."""
    cfg = copy.deepcopy(CONFIG_PER_DEFECTE)
    cami = CONFIG_FILE
    if not cami.exists():
        return cfg

    parser = nou_parser()
    try:
        parser.read(cami, encoding='utf-8')

        if parser.has_section('general'):
            g = cfg['general']
            g['fitxer_referencies'] = parser.get(
                'general', 'fitxer_referencies', fallback=g['fitxer_referencies'])
            g['idioma_per_defecte'] = parser.get(
                'general', 'idioma_per_defecte',
                fallback=g['idioma_per_defecte']).strip().lower()
            g['idioma_interficie'] = parser.get(
                'general', 'idioma_interficie',
                fallback=g['idioma_interficie']).strip().lower()
            g['cercar_openalex'] = parser.getboolean(
                'general', 'cercar_openalex', fallback=g['cercar_openalex'])
            g['cercar_sense_doi'] = parser.getboolean(
                'general', 'cercar_sense_doi', fallback=g['cercar_sense_doi'])
            g['llindar_coincidencia'] = parser.getfloat(
                'general', 'llindar_coincidencia',
                fallback=g['llindar_coincidencia'])

        codis = [s[len(PREFIX):].lower() for s in parser.sections()
                 if s.startswith(PREFIX)]
        if codis:
            plantilla = CONFIG_PER_DEFECTE['idiomes']['en']
            cfg['idiomes'] = {}
            for codi in codis:
                sec = parser[PREFIX + codi]
                dades = {camp: sec.get(camp, plantilla[camp]).strip()
                         for camp in CAMPS}
                dades['nom'] = sec.get('nom', codi).strip() or codi
                cfg['idiomes'][codi] = dades

    except (configparser.Error, ValueError) as e:
        # Fitxer malmès: en guardem una còpia i tornem als valors per defecte
        copia = cami.with_name(cami.name + '.bak')
        shutil.copyfile(cami, copia)
        logging.error(t('log_conf', error=e, copia=copia))
        print(t('conf_illegible', fitxer=CONFIG_FILE, error=e, copia=copia))
        return copy.deepcopy(CONFIG_PER_DEFECTE)

    g = cfg['general']
    if g['idioma_per_defecte'] not in cfg['idiomes']:
        g['idioma_per_defecte'] = next(iter(cfg['idiomes']))
    if g['idioma_interficie'] not in IDIOMES_UI:
        g['idioma_interficie'] = 'ca'
    if not 0.5 <= g['llindar_coincidencia'] <= 1.0:
        g['llindar_coincidencia'] = CONFIG_PER_DEFECTE['general']['llindar_coincidencia']
    return cfg


def guarda_config(cfg):
    """Desa la configuració a Conf/ArticleCited.conf, conservant les seccions alienes."""
    CONF_DIR.mkdir(exist_ok=True)
    parser = nou_parser()
    try:
        parser.read(CONFIG_FILE, encoding='utf-8')
    except configparser.Error:
        pass  # si el fitxer anterior estava malmès, comencem net

    g = cfg['general']
    parser['general'] = {
        'fitxer_referencies': g['fitxer_referencies'],
        'idioma_per_defecte': g['idioma_per_defecte'],
        'idioma_interficie': g['idioma_interficie'],
        'cercar_openalex': 'true' if g['cercar_openalex'] else 'false',
        'cercar_sense_doi': 'true' if g['cercar_sense_doi'] else 'false',
        'llindar_coincidencia': f'{g["llindar_coincidencia"]:.2f}',
    }

    # Esborra les seccions d'idiomes eliminats
    for sec in list(parser.sections()):
        if sec.startswith(PREFIX) and sec[len(PREFIX):] not in cfg['idiomes']:
            parser.remove_section(sec)

    for codi, dades in cfg['idiomes'].items():
        parser[PREFIX + codi] = {camp: dades[camp] for camp in ['nom'] + CAMPS}

    with open(CONFIG_FILE, 'w', encoding='utf-8') as f:
        parser.write(f)


# ===========================================================================
# DOI I ORCID (extracció de text)
# ===========================================================================
def extreu_doi(text):
    """Torna el DOI (p. ex. 10.1234/abc) d'una referència, o None."""
    patro = r'(?:https?://(?:dx\.)?doi\.org/|doi:\s*)(10\.\S+)'
    m = re.search(patro, text, re.I)
    if not m:
        return None

    doi = m.group(1).rstrip('.,;:')
    # Traiem un ")" final només si sobra (cas "(doi: 10.1234/abc)")
    while doi.endswith(')') and doi.count(')') > doi.count('('):
        doi = doi[:-1].rstrip('.,;:')
    return doi


def extreu_orcid(text):
    """Torna l'identificador ORCID (0000-0000-0000-0000) d'un text, o None."""
    if not isinstance(text, str):
        return None
    m = ORCID_REGEX.search(text)
    return m.group(1).upper() if m else None


# ===========================================================================
# IDIOMA DELS MISSATGES
# ===========================================================================
# Crossref a vegades dóna codis de tres lletres
CODIS_3_A_2 = {'cat': 'ca', 'spa': 'es', 'eng': 'en', 'fra': 'fr', 'fre': 'fr',
               'deu': 'de', 'ger': 'de', 'por': 'pt', 'ita': 'it'}


def detecta_idioma_text(text, valids):
    """Detecta l'idioma d'un text; None si és massa curt o no és un dels
    idiomes configurats."""
    if not text or len(text.strip()) < 15:
        return None
    try:
        codi = detect(text)
    except Exception:
        return None
    return codi if codi in valids else None


def determina_idioma(idioma_crossref, titol, referencia, valids, per_defecte):
    """Títol > referència (sense el DOI) > metadada de Crossref > per defecte."""
    idioma = detecta_idioma_text(titol, valids)
    if idioma:
        return idioma

    sense_doi = re.sub(r'https?://(?:dx\.)?doi\.org/\S+', '', referencia or '')
    idioma = detecta_idioma_text(sense_doi, valids)
    if idioma:
        return idioma

    if idioma_crossref:
        valor = idioma_crossref.strip().lower()
        valor = CODIS_3_A_2.get(valor, valor)
        if valor in valids:
            return valor

    return per_defecte


# ===========================================================================
# CORREUS
# ===========================================================================
def valida_correu(valor):
    """Accepta text o llista; torna l'adreça si té un format raonable."""
    if isinstance(valor, list):
        valor = valor[0] if valor else None
    if not isinstance(valor, str):
        return None
    valor = valor.strip()
    return valor if EMAIL_REGEX.match(valor) else None


# ===========================================================================
# COINCIDÈNCIA DE TÍTOLS (per a les referències sense DOI)
# ===========================================================================
def paraules(text):
    """Paraules en minúscules i sense accents, per comparar textos."""
    text = unicodedata.normalize('NFKD', (text or '').lower())
    text = ''.join(c for c in text if not unicodedata.combining(c))
    return re.findall(r'[a-z0-9]+', text)


def coincideix(titol, referencia, llindar):
    """Cert si (quasi) totes les paraules del títol apareixen a la referència.
    Els títols de menys de 3 paraules no es consideren fiables."""
    paraules_titol = paraules(titol)
    if len(paraules_titol) < 3:
        return False
    paraules_ref = set(paraules(referencia))
    trobades = sum(1 for p in paraules_titol if p in paraules_ref)
    return trobades / len(paraules_titol) >= llindar


# ===========================================================================
# CROSSREF
# ===========================================================================
def parseja_obra(data):
    """Converteix un registre de Crossref en un diccionari uniforme amb
    títol, DOI, idioma i la LLISTA de tots els autors."""
    titols = data.get('title') or []
    autors = []
    for a in data.get('author') or []:
        nom = (a.get('given') or '').strip() or None
        cognoms = (a.get('family') or '').strip() or None
        if not (nom or cognoms):
            continue  # autor institucional (només té 'name')
        autors.append({
            'nom': nom,
            'cognoms': cognoms,
            'nom_complet': f'{nom or ""} {cognoms or ""}'.strip(),
            'orcid': extreu_orcid(a.get('ORCID')),
            'correu': valida_correu(a.get('email')),
        })
    return {'titol': titols[0] if titols else None,
            'doi': data.get('DOI'),
            'idioma': data.get('language'),
            'url': data.get('URL'),
            'autors': autors}


def buscar_metadades_crossref(doi):
    """Dades d'un article a partir del DOI; None si no es troben."""
    try:
        url = f'https://api.crossref.org/works/{quote(doi, safe="/")}'
        r = requests.get(url, headers=HEADERS, timeout=20)
        if r.status_code != 200:
            logging.warning(f'{doi} | Crossref | HTTP {r.status_code}')
            return None
        return parseja_obra(r.json().get('message', {}))
    except Exception as e:
        logging.error(f'{doi} | Crossref | {e}')
        return None


def buscar_obra_crossref(referencia, llindar):
    """Cerca a Crossref una referència sense DOI. Només torna un resultat si
    el seu títol coincideix amb el text de la referència."""
    try:
        r = requests.get('https://api.crossref.org/works',
                         params={'query.bibliographic': referencia, 'rows': 3},
                         headers=HEADERS, timeout=30)
        if r.status_code != 200:
            logging.warning(f'Crossref cerca | HTTP {r.status_code}')
            return None
        for item in r.json().get('message', {}).get('items', []):
            obra = parseja_obra(item)
            if obra['titol'] and coincideix(obra['titol'], referencia, llindar):
                return obra
    except Exception as e:
        logging.error(f'Crossref cerca | {referencia[:60]} | {e}')
    return None


# ===========================================================================
# OPENALEX
# ===========================================================================
def buscar_obra_openalex(referencia, llindar):
    """Cerca a OpenAlex una referència que Crossref no ha resolt.
    OpenAlex dona el nom complet de l'autor (no nom i cognoms separats) i
    sovint l'ORCID; només es podrà buscar el correu dels autors amb ORCID."""
    try:
        r = requests.get('https://api.openalex.org/works',
                         params={'search': referencia, 'per-page': 3},
                         headers=HEADERS, timeout=30)
        if r.status_code != 200:
            logging.warning(f'OpenAlex cerca | HTTP {r.status_code}')
            return None
        for w in r.json().get('results', []):
            titol = w.get('title') or w.get('display_name')
            if not (titol and coincideix(titol, referencia, llindar)):
                continue
            autors = []
            for a in w.get('authorships') or []:
                au = a.get('author') or {}
                nom_complet = (au.get('display_name') or '').strip()
                if nom_complet:
                    autors.append({'nom': None, 'cognoms': None,
                                   'nom_complet': nom_complet,
                                   'orcid': extreu_orcid(au.get('orcid')),
                                   'correu': None})
            doi = (w.get('doi') or '').replace('https://doi.org/', '') or None
            url = ((w.get('primary_location') or {}).get('landing_page_url')
                   or w.get('id'))
            return {'titol': titol, 'doi': doi, 'url': url,
                    'idioma': w.get('language'), 'autors': autors}
    except Exception as e:
        logging.error(f'OpenAlex cerca | {referencia[:60]} | {e}')
    return None


@lru_cache(maxsize=None)
def cercar_openalex(nom_complet, orcid_id=''):
    """Torna (identificador OpenAlex, institució) d'un autor o ('', '').
    Si es coneix l'ORCID, es cerca per ORCID; si no, pel nom."""
    intents = []
    if orcid_id:
        intents.append({'filter': f'orcid:https://orcid.org/{orcid_id}'})
    if nom_complet:
        intents.append({'search': nom_complet})

    for params in intents:
        try:
            r = requests.get('https://api.openalex.org/authors',
                             params=params, headers=HEADERS, timeout=20)
            if r.status_code != 200:
                continue
            resultats = r.json().get('results', [])
            if not resultats:
                continue
            a = resultats[0]
            instit = (a.get('last_known_institution') or {}).get('display_name', '')
            return a.get('id', ''), instit
        except Exception as e:
            logging.error(f'OpenAlex | {nom_complet} | {e}')
    return '', ''


# ===========================================================================
# ORCID
# ===========================================================================
@lru_cache(maxsize=None)
def buscar_correu_orcid(nom, cognoms, orcid_id=None):
    """Torna (identificador ORCID, correu públic) o (None, None).
    Si ja es coneix l'ORCID es consulta directament; si no, es cerca per nom i
    cognoms (amb risc d'homònims: convé revisar el resultat)."""
    try:
        headers = {'Accept': 'application/json', **HEADERS}

        if not orcid_id:
            if not (nom and cognoms):
                return None, None
            consulta = f'given-names:"{nom}" AND family-name:"{cognoms}"'
            r = requests.get('https://pub.orcid.org/v3.0/search/',
                             params={'q': consulta}, headers=headers, timeout=20)
            if r.status_code != 200:
                logging.warning(f'ORCID | {nom} {cognoms} | HTTP {r.status_code}')
                return None, None
            resultats = r.json().get('result') or []
            if not resultats:
                return None, None
            orcid_id = resultats[0]['orcid-identifier']['path']

        p = requests.get(f'https://pub.orcid.org/v3.0/{orcid_id}/person',
                         headers=headers, timeout=20)
        if p.status_code != 200:
            return orcid_id, None

        correus = (p.json().get('emails') or {}).get('email') or []
        for c in correus:
            correu = valida_correu(c.get('email'))
            if correu:
                return orcid_id, correu

        return orcid_id, None

    except Exception as e:
        logging.error(f'ORCID | {nom} {cognoms} | {e}')
        return None, None


# ===========================================================================
# RESOLUCIÓ D'ARTICLES I AUTORS
# ===========================================================================
def resol_article(referencia, doi_ref, g):
    """Troba les dades d'un article citat. Torna (obra, origen) o (None, None).
    origen: 'doi', 'crossref' o 'openalex'."""
    llindar = g['llindar_coincidencia']

    if doi_ref:
        obra = buscar_metadades_crossref(doi_ref)
        if obra:
            obra['doi'] = obra['doi'] or doi_ref
            return obra, 'doi'

    # Sense DOI (o DOI que Crossref no coneix): cerca per la referència
    if g['cercar_sense_doi']:
        obra = buscar_obra_crossref(referencia, llindar)
        if obra:
            return obra, 'crossref'
        obra = buscar_obra_openalex(referencia, llindar)
        if obra:
            return obra, 'openalex'

    return None, None


def troba_correu(autor):
    """Torna (correu, orcid, font) d'un autor. font: 'crossref', 'orcid' o None."""
    orcid = autor['orcid'] or ''
    if autor['correu']:
        return autor['correu'], orcid, 'crossref'
    if autor['orcid'] or (autor['nom'] and autor['cognoms']):
        orcid_id, correu = buscar_correu_orcid(
            autor['nom'], autor['cognoms'], autor['orcid'])
        orcid = orcid_id or orcid
        if correu:
            return correu, orcid, 'orcid'
    return None, orcid, None


# ===========================================================================
# MISSATGES
# ===========================================================================
def omple(plantilla, valors):
    """Substitueix {titol}, {autor}... per les dades reals.
    Els altres claudàtors que hi pugui haver es deixen intactes."""
    for clau, valor in valors.items():
        plantilla = plantilla.replace('{' + clau + '}', valor or '')
    return plantilla


def construeix_missatge(cfg, idioma, titol, autor, article_citant, doi):
    """Torna (assumpte, cos) segons la configuració de l'idioma."""
    if idioma not in cfg['idiomes']:
        idioma = cfg['general']['idioma_per_defecte']
    d = cfg['idiomes'][idioma]
    valors = {'titol': titol, 'autor': autor,
              'article_citant': article_citant, 'doi': doi}

    parts = [omple(d['salutacio'], valors),
             omple(d['cos'], valors),
             omple(d['signatura'], valors)]
    cos = '\n\n'.join(p for p in parts if p.strip())
    return omple(d['assumpte'], valors), cos


# ===========================================================================
# PROCESSAMENT DE REFERÈNCIES
# ===========================================================================
COLS_NOTIFICACIO = ['correu', 'autor', 'titol', 'doi', 'idioma',
                    'origen_article', 'origen_correu', 'orcid', 'openalex',
                    'afiliacio', 'assumpte', 'cos']
# Full "Pendents": una fila per cada autor sense correu (o per cada referència
# no resolta). L'editor escriu el correu a la columna 'correu_manual'.
COLS_PENDENTS = ['referencia', 'doi', 'titol', 'motiu', 'autor', 'enllac',
                 'correu_manual', 'idioma', 'origen_article', 'article_citant']

COLOR_CORREU_MANUAL = 'FFF2CC'   # groc suau: indica on cal escriure


def enllac_article(doi, url=None):
    """Enllaç a l'article: el del DOI si n'hi ha; si no, l'URL de la font."""
    if doi:
        return f'https://doi.org/{doi}'
    return url or ''


def noms_possibles(clau):
    """Tots els textos possibles (ca/es/en) d'una clau, en minúscules. Serveix per
    reconèixer fulls i columnes encara que l'Excel s'hagi creat amb una altra
    llengua d'interfície."""
    return {text.strip().lower() for text in TEXTOS[clau]}


def formata_pendents(ws, n_files):
    """Dona format al full de pendents: amples, enllaços i columna de correu."""
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    ample = {'referencia': 60, 'doi': 28, 'titol': 45, 'motiu': 32, 'autor': 28,
             'enllac': 40, 'correu_manual': 34, 'idioma': 10,
             'origen_article': 30, 'article_citant': 40}
    for i, clau in enumerate(COLS_PENDENTS, start=1):
        ws.column_dimensions[get_column_letter(i)].width = ample[clau]
        ws.cell(row=1, column=i).font = Font(bold=True)

    col_enllac = COLS_PENDENTS.index('enllac') + 1
    col_correu = COLS_PENDENTS.index('correu_manual') + 1
    omplena = PatternFill('solid', start_color=COLOR_CORREU_MANUAL,
                          end_color=COLOR_CORREU_MANUAL)
    for fila in range(2, n_files + 2):
        cel = ws.cell(row=fila, column=col_enllac)
        if cel.value:
            cel.hyperlink = str(cel.value)
            cel.font = Font(color='0563C1', underline='single')
        ws.cell(row=fila, column=col_correu).fill = omplena
    ws.freeze_panes = 'A2'


def escriu_sortides(resultats, nom_excel, nom_csv, nom_docx, pendents=None):
    """Escriu a Output/ l'Excel, el CSV per a Outlook i el Word de revisió.
    Si es passa 'pendents', l'Excel inclou també el full de pendents."""
    def prova(fitxer, accio):
        try:
            accio()
            return True
        except PermissionError:
            print(t('err_escriptura', fitxer=OUTPUT_DIR / fitxer))
            logging.error(f'No es pot escriure {fitxer} (PermissionError)')
            return False

    if resultats or pendents:
        noms_not = {c: t('col_' + c) for c in COLS_NOTIFICACIO}

        def escriu_excel():
            with pd.ExcelWriter(OUTPUT_DIR / nom_excel, engine='openpyxl') as esc:
                pd.DataFrame(resultats, columns=COLS_NOTIFICACIO) \
                    .rename(columns=noms_not) \
                    .to_excel(esc, sheet_name=t('full_notificacions'), index=False)
                if pendents is not None:
                    noms_pen = {c: t('col_' + c) for c in COLS_PENDENTS}
                    pd.DataFrame(pendents, columns=COLS_PENDENTS) \
                        .rename(columns=noms_pen) \
                        .to_excel(esc, sheet_name=t('full_pendents'), index=False)
                    formata_pendents(esc.sheets[t('full_pendents')], len(pendents))
        prova(nom_excel, escriu_excel)

    if resultats:
        def escriu_csv():
            df = pd.DataFrame(resultats)
            df[['correu', 'assumpte', 'cos']].rename(columns={
                'correu': 'To', 'assumpte': 'Subject', 'cos': 'Body'
            }).to_csv(OUTPUT_DIR / nom_csv, index=False, encoding='utf-8-sig')
        prova(nom_csv, escriu_csv)

        def escriu_docx():
            doc = Document()
            doc.add_heading(t('docx_titol'), level=1)
            for i, r in enumerate(resultats, start=1):
                doc.add_heading(t('docx_registre', n=i), level=2)
                doc.add_paragraph(
                    f'{t("docx_destinatari")}: {r["autor"]} <{r["correu"]}>')
                doc.add_paragraph(f'{t("docx_assumpte")}: {r["assumpte"]}')
                doc.add_paragraph(r['cos'])
                doc.add_page_break()
            doc.save(OUTPUT_DIR / nom_docx)
        prova(nom_docx, escriu_docx)


def processa_referencies(cfg):
    """Opció 1 del menú: llegeix les referències i genera els fitxers."""
    g = cfg['general']
    fitxer = g['fitxer_referencies']
    cami_ref = BASE_DIR / fitxer          # si 'fitxer' és absolut, preval
    if not cami_ref.exists():
        print(t('err_fitxer', fitxer=cami_ref))
        return

    with open(cami_ref, 'r', encoding='utf-8') as f:
        referencies = [x.strip() for x in f if x.strip()]
    if not referencies:
        print(t('err_fitxer_buit', fitxer=cami_ref))
        return

    article_citant = input(t('demana_citant')).strip()
    if not article_citant:
        print(t('cancel'))
        return

    # Buidem les memòries de cerques d'execucions anteriors
    buscar_correu_orcid.cache_clear()
    cercar_openalex.cache_clear()

    valids = set(cfg['idiomes'])
    per_defecte = g['idioma_per_defecte']
    origens = {'doi': t('origen_doi'), 'crossref': t('origen_crossref'),
               'openalex': t('origen_openalex')}
    fonts = {'crossref': t('font_crossref'), 'orcid': t('font_orcid')}

    est = {'amb_doi': 0, 'per_cerca': 0, 'no_resoltes': 0, 'autors': 0,
           'correu_crossref': 0, 'correu_orcid': 0, 'sense_correu': 0}
    resultats = []
    pendents = []
    vists = set()

    def fila_pendent(ref, doi, titol, motiu, autor='', url='', idioma='',
                     origen=''):
        return {'referencia': ref, 'doi': doi, 'titol': titol, 'motiu': motiu,
                'autor': autor, 'enllac': enllac_article(doi, url),
                'correu_manual': '', 'idioma': idioma, 'origen_article': origen,
                'article_citant': article_citant}

    for ref in tqdm(referencies, desc=t('progres'), ncols=90):
        doi_ref = extreu_doi(ref)
        if doi_ref:
            est['amb_doi'] += 1

        obra, origen = resol_article(ref, doi_ref, g)

        if not obra:
            est['no_resoltes'] += 1
            logging.warning(t('log_no_resolt', ref=ref[:80]))
            pendents.append(fila_pendent(ref, doi_ref or '', '',
                                         t('motiu_no_resolt')))
            continue

        if origen != 'doi':
            est['per_cerca'] += 1

        doi = obra['doi'] or doi_ref or ''
        titol = obra['titol'] or ''
        url = obra.get('url') or ''
        idioma = determina_idioma(obra['idioma'], titol, ref, valids, per_defecte)

        if not obra['autors']:
            pendents.append(fila_pendent(ref, doi, titol, t('motiu_sense_autors'),
                                         url=url, idioma=idioma,
                                         origen=origens[origen]))
            continue

        for autor in obra['autors']:
            est['autors'] += 1
            correu, orcid, font = troba_correu(autor)

            if not correu:
                est['sense_correu'] += 1
                logging.info(t('log_sense_correu', ref=doi or ref[:60],
                               autor=autor['nom_complet']))
                pendents.append(fila_pendent(
                    ref, doi, titol, t('motiu_sense_correu'),
                    autor=autor['nom_complet'], url=url, idioma=idioma,
                    origen=origens[origen]))
                continue

            # El mateix autor i article no es notifica dues vegades
            clau = (correu.lower(), (doi or titol).lower())
            if clau in vists:
                continue
            vists.add(clau)

            est['correu_' + font] += 1

            openalex, afiliacio = '', ''
            if g['cercar_openalex']:
                openalex, afiliacio = cercar_openalex(
                    autor['nom_complet'], autor['orcid'] or '')

            assumpte_msg, cos_msg = construeix_missatge(
                cfg, idioma, titol, autor['nom_complet'], article_citant, doi)

            resultats.append({
                'correu': correu,
                'autor': autor['nom_complet'],
                'titol': titol,
                'doi': doi,
                'idioma': idioma,
                'origen_article': origens[origen],
                'origen_correu': fonts[font],
                'orcid': orcid,
                'openalex': openalex,
                'afiliacio': afiliacio,
                'assumpte': assumpte_msg,
                'cos': cos_msg,
            })

    # --- Fitxers de sortida (carpeta Output) --------------------------------
    escriu_sortides(resultats, FITXER_EXCEL, FITXER_CSV, FITXER_DOCX,
                    pendents=pendents)

    # --- Resum --------------------------------------------------------------
    print(f'\n{t("r_titol")}')
    print(f'{t("r_llegides")}: {len(referencies)}')
    print(f'{t("r_amb_doi")}: {est["amb_doi"]}')
    print(f'{t("r_per_cerca")}: {est["per_cerca"]}')
    print(f'{t("r_no_resoltes")}: {est["no_resoltes"]}')
    print(f'{t("r_autors")}: {est["autors"]}')
    print(f'{t("r_correu_crossref")}: {est["correu_crossref"]}')
    print(f'{t("r_correu_orcid")}: {est["correu_orcid"]}')
    print(f'{t("r_sense_correu")}: {est["sense_correu"]}')
    print(f'{t("r_notificacions")}: {len(resultats)}')
    print(t('r_fitxers'))


def regenera_manuals(cfg):
    """Opció 2 del menú: llegeix el full de pendents de l'Excel, agafa els
    autors als quals l'editor ha afegit un correu i en genera els missatges."""
    g = cfg['general']
    cami = OUTPUT_DIR / FITXER_EXCEL
    if not cami.exists():
        print(t('err_sense_excel', fitxer=cami))
        return

    try:
        fulls = pd.read_excel(cami, sheet_name=None, dtype=str)
    except Exception as e:
        logging.error(f'Lectura de {cami} | {e}')
        print(t('err_lectura_excel', fitxer=cami, error=e))
        return

    # Reconeix el full i les columnes en qualsevol de les tres llengües
    noms_full = noms_possibles('full_pendents')
    full = next((df for nom, df in fulls.items()
                 if nom.strip().lower() in noms_full), None)
    if full is None:
        print(t('err_sense_full', full=t('full_pendents')))
        return
    full = full.fillna('')

    cols = {}
    for clau in COLS_PENDENTS:
        noms = noms_possibles('col_' + clau)
        cols[clau] = next((c for c in full.columns
                           if str(c).strip().lower() in noms), None)
    if not (cols['autor'] and cols['correu_manual']):
        print(t('err_sense_columnes', autor=t('col_autor'),
                correu=t('col_correu_manual')))
        return

    def valor(fila, clau):
        c = cols.get(clau)
        return str(fila[c]).strip() if c else ''

    valids = set(cfg['idiomes'])
    per_defecte = g['idioma_per_defecte']
    citant_demanat = None
    llegits = invalids = duplicats = 0
    resultats = []
    vists = set()

    for _, fila in full.iterrows():
        manual = valor(fila, 'correu_manual')
        if not manual:
            continue
        llegits += 1
        autor = valor(fila, 'autor')
        correu = valida_correu(manual)
        if not (correu and autor):
            invalids += 1
            print(t('rg_invalid', autor=autor or '?', correu=manual))
            logging.warning(t('rg_invalid', autor=autor or '?', correu=manual).strip())
            continue

        titol = valor(fila, 'titol')
        doi = valor(fila, 'doi')
        referencia = valor(fila, 'referencia')
        clau = (correu.lower(), (doi or titol).lower())
        if clau in vists:
            duplicats += 1
            continue
        vists.add(clau)

        citant = valor(fila, 'article_citant')
        if not citant:
            if citant_demanat is None:
                citant_demanat = input(t('rg_demana_citant')).strip()
            citant = citant_demanat

        idioma = valor(fila, 'idioma').lower()
        if idioma not in valids:
            idioma = determina_idioma(None, titol, referencia, valids, per_defecte)

        assumpte_msg, cos_msg = construeix_missatge(
            cfg, idioma, titol, autor, citant, doi)
        resultats.append({
            'correu': correu, 'autor': autor, 'titol': titol, 'doi': doi,
            'idioma': idioma, 'origen_article': valor(fila, 'origen_article'),
            'origen_correu': t('font_manual'), 'orcid': '', 'openalex': '',
            'afiliacio': '', 'assumpte': assumpte_msg, 'cos': cos_msg,
        })

    if llegits == 0:
        print(t('rg_sense_correus', col=t('col_correu_manual'),
                full=t('full_pendents')))
        return

    escriu_sortides(resultats, FITXER_EXCEL_MANUAL, FITXER_CSV_MANUAL,
                    FITXER_DOCX_MANUAL)

    print(f'\n{t("rg_titol")}')
    print(f'{t("rg_llegits")}: {llegits}')
    print(f'{t("rg_invalids")}: {invalids}')
    print(f'{t("rg_duplicats")}: {duplicats}')
    print(f'{t("rg_notificacions")}: {len(resultats)}')
    if resultats:
        print(t('rg_fitxers'))


# ===========================================================================
# FITXERS .EML PER A OUTLOOK
# ===========================================================================
def llegeix_csv(cami):
    """Llegeix un CSV d'Outlook. Accepta coma o punt i coma (l'Excel en
    configuració europea sol desar amb punt i coma)."""
    for separador in (',', ';'):
        df = pd.read_csv(cami, sep=separador, encoding='utf-8-sig', dtype=str,
                         keep_default_na=False)
        if {'To', 'Subject', 'Body'} <= set(df.columns):
            return df
    raise ValueError(t('eml_err_columnes'))


def crea_eml(correu, assumpte, cos):
    """Torna un missatge .eml en forma d'esborrany (sense enviar)."""
    msg = EmailMessage(policy=policy.SMTP)
    msg['To'] = correu
    msg['Subject'] = ' '.join(assumpte.split())   # l'assumpte va en una línia
    msg['X-Unsent'] = '1'                         # Outlook l'obre com a esborrany
    msg.set_content(cos, charset='utf-8', cte='quoted-printable')
    return msg


def genera_eml():
    """Opció 3 del menú: un fitxer .eml per cada registre dels CSV."""
    principal = OUTPUT_DIR / FITXER_CSV
    manual = OUTPUT_DIR / FITXER_CSV_MANUAL

    fonts = []
    if principal.exists():
        fonts.append((principal, OUTPUT_DIR / CARPETA_EML))
    if manual.exists():
        antic = (principal.exists()
                 and manual.stat().st_mtime < principal.stat().st_mtime)
        if antic:
            print(t('eml_manual_antic', manual=FITXER_CSV_MANUAL,
                    principal=FITXER_CSV))
        if not antic or confirma('eml_incloure'):
            fonts.append((manual, OUTPUT_DIR / CARPETA_EML_MANUAL))
    if not (principal.exists() or manual.exists()):
        print(t('eml_sense_csv'))
        return

    # Primer es llegeixen tots els CSV: si un falla, no es toca res
    dades = []
    for cami, carpeta in fonts:
        try:
            dades.append((cami, carpeta, llegeix_csv(cami)))
        except Exception as e:
            logging.error(f'Lectura de {cami} | {e}')
            print(t('eml_err_csv', fitxer=cami, error=e))
            return

    # S'esborren els .eml anteriors perquè no es tornin a enviar per error
    try:
        for nom in (CARPETA_EML, CARPETA_EML_MANUAL):
            for vell in (OUTPUT_DIR / nom).glob('*.eml'):
                vell.unlink()
    except OSError as e:
        logging.error(f'Esborrat de .eml | {e}')
        print(t('eml_err_carpeta', error=e))
        return

    vists = set()
    duplicats = 0
    for cami, carpeta, df in dades:
        carpeta.mkdir(exist_ok=True)
        n = 0
        # La fila 1 del CSV és la capçalera: les dades comencen a la 2
        for fila, registre in enumerate(df.to_dict('records'), start=2):
            correu = valida_correu(registre['To'])
            cos = registre['Body'].replace('\r\n', '\n')
            clau = ((correu or '').lower(), registre['Subject'], cos)
            if correu and clau in vists:
                duplicats += 1
                continue
            try:
                if not (correu and cos.strip()):
                    raise ValueError('To/Body')
                contingut = bytes(crea_eml(correu, registre['Subject'], cos))
                nom = re.sub(r'[^A-Za-z0-9._@-]+', '_', correu)[:60]
                (carpeta / f'{n + 1:03d}_{nom}.eml').write_bytes(contingut)
            except Exception as e:
                logging.warning(f'{cami.name} fila {fila} | {e}')
                print(t('eml_fila_invalida', fitxer=cami.name, fila=fila,
                        correu=registre['To'] or '?'))
                continue
            vists.add(clau)
            n += 1
        print(t('eml_resum', fitxer=cami.name, n=n, carpeta=carpeta))
    if duplicats:
        print(t('eml_duplicats', n=duplicats))


# ===========================================================================
# MENÚS
# ===========================================================================
def capcalera(titol):
    print('\n' + '=' * 70)
    print(titol)
    print('=' * 70)


def confirma(clau, **dades):
    """Pregunta de sí/no. Accepta s, si, sí, y, yes."""
    resposta = input(f'{t(clau, **dades)} {t("sn")}: ').strip().lower()
    return resposta in ('s', 'si', 'sí', 'y', 'yes')


def resum(text, llarg=50):
    """Primera línia del text, escurçada, per mostrar-la als menús."""
    primera = text.strip().split('\n')[0] if text.strip() else '—'
    return primera if len(primera) <= llarg else primera[:llarg - 1] + '…'


def demana_linia(etiqueta, actual):
    """Demana un valor d'una sola línia. Enter = mantenir l'actual."""
    print(f'\n{t("valor_actual", valor=actual)}')
    nou = input(t('enter_mantenir', etiqueta=etiqueta)).strip()
    return nou or actual


def demana_text_multilinia(etiqueta, actual):
    """Demana un text de diverses línies. Acaba amb una línia que sigui només '.'"""
    print(f'\n{t("text_actual", etiqueta=etiqueta)}')
    print('  ' + '\n  '.join(actual.split('\n')))
    print(f'\n{t("ml_ajuda")}')
    print(t('marcadors'))
    linies = []
    while True:
        linia = input()
        if linia.strip() == '.':
            break
        linies.append(linia)
    nou = '\n'.join(linies).strip('\n')
    return nou if nou.strip() else actual


def previsualitza(cfg, codi):
    assumpte_msg, cos_msg = construeix_missatge(
        cfg, codi,
        titol=t('ex_titol'),
        autor='Maria Exemple',
        article_citant=t('ex_citant'),
        doi='10.1234/exemple')
    print('\n' + '-' * 70)
    print(t('previ_cap', codi=codi))
    print('-' * 70)
    print(f'{t("previ_assumpte", assumpte=assumpte_msg)}\n')
    print(cos_msg)
    print('-' * 70)


def edita_idioma(cfg, codi):
    """Submenú d'edició d'un idioma. Cada canvi es desa de seguida."""
    while True:
        dades = cfg['idiomes'][codi]
        capcalera(t('cap_edita', codi=codi.upper(), nom=dades['nom']))
        print(f'  1. {t("camp_assumpte")}: {resum(dades["assumpte"])}')
        print(f'  2. {t("camp_salutacio")}: {resum(dades["salutacio"])}')
        print(f'  3. {t("camp_cos")}: {resum(dades["cos"])}')
        print(f'  4. {t("camp_signatura")}: {resum(dades["signatura"])}')
        print(f'  5. {t("camp_nom")}: {dades["nom"]}')
        print(f'  6. {t("edit_previ")}')
        print(f'  7. {t("edit_restaura")}')
        print(t('tornar'))
        opcio = input(f'\n{t("opcio")}').strip()

        if opcio == '0':
            return
        elif opcio in ('1', '2', '3', '4'):
            camp = CAMPS[int(opcio) - 1]
            etiqueta = t('camp_' + camp)
            if camp in CAMPS_MULTILINIA:
                dades[camp] = demana_text_multilinia(etiqueta, dades[camp])
            else:
                dades[camp] = demana_linia(etiqueta, dades[camp])
            guarda_config(cfg)
            print(t('ok_desat'))
        elif opcio == '5':
            dades['nom'] = demana_linia(t('camp_nom'), dades['nom'])
            guarda_config(cfg)
            print(t('ok_desat'))
        elif opcio == '6':
            previsualitza(cfg, codi)
        elif opcio == '7':
            if codi in CONFIG_PER_DEFECTE['idiomes']:
                if confirma('segur'):
                    cfg['idiomes'][codi] = copy.deepcopy(
                        CONFIG_PER_DEFECTE['idiomes'][codi])
                    guarda_config(cfg)
                    print(t('restaurat'))
            else:
                print(t('sense_defecte'))
        else:
            print(t('opcio_invalida'))


def afegeix_idioma(cfg):
    codi = input(f'\n{t("codi_idioma")}').strip().lower()
    if not re.fullmatch(r'[a-z]{2,3}', codi):
        print(t('codi_invalid'))
        return None
    if codi in cfg['idiomes']:
        print(t('idioma_existeix'))
        return None
    nom = input(t('nom_idioma_prompt')).strip() or codi
    # Es parteix dels textos de l'idioma per defecte perquè es tradueixin
    base = copy.deepcopy(cfg['idiomes'][cfg['general']['idioma_per_defecte']])
    base['nom'] = nom
    cfg['idiomes'][codi] = base
    guarda_config(cfg)
    print(t('idioma_afegit', codi=codi))
    return codi


def elimina_idioma(cfg, codi):
    if len(cfg['idiomes']) <= 1:
        print(t('minim_un'))
        return
    if codi == cfg['general']['idioma_per_defecte']:
        print(t('no_elim_defecte'))
        return
    if confirma('confirma_eliminar', codi=codi):
        del cfg['idiomes'][codi]
        guarda_config(cfg)
        print(t('idioma_eliminat'))


def menu_missatges(cfg):
    """Llista d'idiomes de missatge: editar, afegir o eliminar."""
    while True:
        capcalera(t('cap_missatges'))
        codis = list(cfg['idiomes'])
        for i, codi in enumerate(codis, start=1):
            marca = t('marca_defecte') if codi == cfg['general']['idioma_per_defecte'] else ''
            print(f'  {i}. {codi} — {cfg["idiomes"][codi]["nom"]}{marca}')
        print(t('opt_afegir'))
        print(t('opt_eliminar'))
        print(t('tornar'))
        opcio = input(f'\n{t("tria_idioma")}').strip().lower()

        if opcio == '0':
            return
        elif opcio == 'a':
            nou = afegeix_idioma(cfg)
            if nou:
                edita_idioma(cfg, nou)
        elif opcio == 'e':
            codi = input(t('codi_eliminar')).strip().lower()
            if codi in cfg['idiomes']:
                elimina_idioma(cfg, codi)
            else:
                print(t('idioma_no_existeix'))
        elif opcio.isdigit() and 1 <= int(opcio) <= len(codis):
            edita_idioma(cfg, codis[int(opcio) - 1])
        else:
            print(t('opcio_invalida'))


def tria_idioma_interficie(cfg):
    """Tria l'idioma de la interfície (el missatge és trilingüe a propòsit,
    perquè es mostra abans que l'usuari hagi triat)."""
    print('\nIdioma de la interfície / Idioma de la interfaz / Interface language')
    for i, codi in enumerate(IDIOMES_UI, start=1):
        print(f'  {i}. {NOMS_UI[codi]}')
    opcio = input(f'\n{t("tria_ui_prompt")}').strip()
    if opcio.isdigit() and 1 <= int(opcio) <= len(IDIOMES_UI):
        cfg['general']['idioma_interficie'] = IDIOMES_UI[int(opcio) - 1]
    estableix_idioma_ui(cfg['general']['idioma_interficie'])


def estat(valor):
    return t('si') if valor else t('no')


def menu_general(cfg):
    while True:
        g = cfg['general']
        capcalera(t('cap_general'))
        print(f'  1. {t("gen_fitxer")}: {g["fitxer_referencies"]}')
        print(f'  2. {t("gen_idioma_msg")}: {g["idioma_per_defecte"]}')
        print(f'  3. {t("gen_idioma_ui")}: {NOMS_UI[g["idioma_interficie"]]}')
        print(f'  4. {t("gen_openalex")}: {estat(g["cercar_openalex"])}')
        print(f'  5. {t("gen_sense_doi")}: {estat(g["cercar_sense_doi"])}')
        print(f'  6. {t("gen_llindar")}: {g["llindar_coincidencia"]:.2f}')
        print(t('tornar'))
        opcio = input(f'\n{t("opcio")}').strip()

        if opcio == '0':
            return
        elif opcio == '1':
            g['fitxer_referencies'] = demana_linia(
                t('nom_fitxer'), g['fitxer_referencies'])
            guarda_config(cfg)
            print(t('ok_desat'))
        elif opcio == '2':
            print(f'\n{t("idiomes_disponibles", llista=", ".join(cfg["idiomes"]))}')
            nou = input(t('codi_defecte')).strip().lower()
            if nou in cfg['idiomes']:
                g['idioma_per_defecte'] = nou
                guarda_config(cfg)
                print(t('ok_desat'))
            else:
                print(t('idioma_no_existeix'))
        elif opcio == '3':
            tria_idioma_interficie(cfg)
            guarda_config(cfg)
            print(t('ok_desat'))
        elif opcio == '4':
            g['cercar_openalex'] = not g['cercar_openalex']
            guarda_config(cfg)
            print(t('ok_estat', opcio=t('gen_openalex'),
                    estat=t('activat') if g['cercar_openalex'] else t('desactivat')))
        elif opcio == '5':
            g['cercar_sense_doi'] = not g['cercar_sense_doi']
            guarda_config(cfg)
            print(t('ok_estat', opcio=t('gen_sense_doi'),
                    estat=t('activat') if g['cercar_sense_doi'] else t('desactivat')))
        elif opcio == '6':
            try:
                valor = float(input(t('llindar_prompt')).strip().replace(',', '.'))
                if not 0.5 <= valor <= 1.0:
                    raise ValueError
                g['llindar_coincidencia'] = valor
                guarda_config(cfg)
                print(t('ok_desat'))
            except ValueError:
                print(t('llindar_invalid'))
        else:
            print(t('opcio_invalida'))


def main():
    primera_vegada = not CONFIG_FILE.exists()
    cfg = carrega_config()
    estableix_idioma_ui(cfg['general']['idioma_interficie'])

    if primera_vegada:
        tria_idioma_interficie(cfg)
        guarda_config(cfg)   # primera execució: es crea Conf/ArticleCited.conf

    while True:
        capcalera(f'{NOM_PROGRAMA} v{VERSIO}')
        print(f'  1. {t("menu_proces")}')
        print(f'  2. {t("menu_regenera")}')
        print(f'  3. {t("menu_eml")}')
        print(f'  4. {t("menu_missatges")}')
        print(f'  5. {t("menu_general")}')
        print(f'  6. {t("menu_restaura")}')
        print(f'  0. {t("menu_sortir")}')
        opcio = input(f'\n{t("opcio")}').strip()

        if opcio == '1':
            processa_referencies(cfg)
            input(f'\n{t("prem_enter")}')
        elif opcio == '2':
            regenera_manuals(cfg)
            input(f'\n{t("prem_enter")}')
        elif opcio == '3':
            genera_eml()
            input(f'\n{t("prem_enter")}')
        elif opcio == '4':
            menu_missatges(cfg)
        elif opcio == '5':
            menu_general(cfg)
        elif opcio == '6':
            if confirma('confirma_perdre'):
                idioma_ui = cfg['general']['idioma_interficie']
                cfg = copy.deepcopy(CONFIG_PER_DEFECTE)
                cfg['general']['idioma_interficie'] = idioma_ui   # no es perd
                guarda_config(cfg)
                print(t('ok_restaurat_tot'))
        elif opcio == '0':
            print(t('adeu'))
            break
        else:
            print(t('opcio_invalida'))


if __name__ == '__main__':
    main()
