import base64
import csv
import datetime
import difflib
import io
import json
import os
import re
import shutil
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import date
from html import escape as html_escape
from pathlib import Path

import cv2
import pdfplumber
import numpy as np
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from dotenv import load_dotenv, set_key
from openai import OpenAI
from PIL import Image, ImageOps

import expiration_matcher

load_dotenv()

# ============================== language (English / Spanish) ==============================
# Every user-visible string lives here as (English, Spanish). The chosen language is UI-only:
# exported files keep their stable English headers, since they feed an ordering system.

LANGS = {"en": "English", "es": "Español"}

_T = {
    "app_title": ("AI Workflow Assistant", "Asistente Laboral con IA"),
    "app_caption": (
        "Upload photos of order sheets. Rows with a handwritten number will be pulled out into a table you can export.",
        "Suba fotos de las hojas de pedido. Las filas con un número escrito a mano se extraerán a una tabla que puede exportar.",
    ),
    "api_key_missing": (
        "No API key found. Open the .env file in the project folder and paste your OpenAI API key "
        "after OPENAI_API_KEY=, or use the ⚙️ Settings tab once the app is running.",
        "No se encontró la clave de API. Abra el archivo .env en la carpeta del proyecto y pegue su clave de OpenAI "
        "después de OPENAI_API_KEY=, o use la pestaña ⚙️ Configuración cuando la app esté funcionando.",
    ),
    "tab_upload": ("📤 Upload Photos", "📤 Subir Fotos"),
    "tab_expiration": ("📅 Expiration Dates", "📅 Fechas de Vencimiento"),
    "tab_catalog": ("📦 Catalogs", "📦 Catálogos"),
    "tab_batches": ("🏢 Customer Batches", "🏢 Lotes por Cliente"),
    "tab_reports": ("📊 Reports", "📊 Reportes"),
    "tab_settings": ("⚙️ Settings", "⚙️ Configuración"),
    # --- expiration date updater (self-contained; see expiration_matcher.py) ---
    "exp_caption": (
        "Fill in expiration dates on an invoice from a separate expiration-dates list. "
        "This tool is independent of the order extractor above.",
        "Complete las fechas de vencimiento en una factura a partir de una lista de fechas de vencimiento aparte. "
        "Esta herramienta es independiente del extractor de pedidos de arriba.",
    ),
    "exp_list_header": ("1. Expiration date lists", "1. Listas de fechas de vencimiento"),
    "exp_lists_caption": (
        "Every list below stays active. If an item is in more than one list, or appears several times in the same "
        "list, the closest expiration date is the one used on the invoice.",
        "Todas las listas de abajo permanecen activas. Si un artículo está en más de una lista, o aparece varias veces "
        "en la misma lista, se usa la fecha de vencimiento más cercana en la factura.",
    ),
    "exp_slot_1": ("Expiration list 1", "Lista de vencimiento 1"),
    "exp_slot_2": ("Expiration list 2", "Lista de vencimiento 2"),
    "exp_slot_empty": ("No file uploaded yet.", "Aún no se ha subido ningún archivo."),
    "exp_list_drop": ("Drop the expiration list here (.xlsx)", "Suelte aquí la lista de vencimiento (.xlsx)"),
    "exp_list_replace_drop": (
        "Drop a newer list here to replace it (.xlsx)", "Suelte aquí una lista más nueva para reemplazarla (.xlsx)",
    ),
    "exp_list_save": ("Save list", "Guardar lista"),
    "exp_list_s_question": (
        "Do the item numbers in this list need an S in front? Choose Yes if the list shows 4476 but the invoice says S4476.",
        "¿Los números de artículo de esta lista necesitan una S al frente? Elija Sí si la lista muestra 4476 pero la factura dice S4476.",
    ),
    "exp_list_s_no": ("No", "No"),
    "exp_list_s_yes": ("Yes - add an S", "Sí - agregar una S"),
    "exp_list_s_note": ("Item numbers are read as S + the code in the list.", "Los números de artículo se leen como S + el código de la lista."),
    "exp_list_replace": ("Replace list", "Reemplazar lista"),
    "exp_list_reading": ("Reading the list...", "Leyendo la lista..."),
    "exp_list_remove_confirm": (
        "Remove this list? Its dates will no longer be used.", "¿Quitar esta lista? Sus fechas ya no se usarán.",
    ),
    "exp_lists_active": (
        "{lists} list(s) active - {n:,} item codes with an expiration date.",
        "{lists} lista(s) activa(s) - {n:,} códigos de artículo con fecha de vencimiento.",
    ),
    "exp_list_loaded": (
        "Loaded: {filename} - {n:,} item(s) (read from the \"{tab}\" tab), uploaded {when}.",
        "Cargada: {filename} - {n:,} artículo(s) (leída de la pestaña \"{tab}\"), subida el {when}.",
    ),
    "exp_list_not_loaded": (
        "No expiration date list loaded yet - upload one above to get started.",
        "Aún no se cargó ninguna lista de fechas de vencimiento - suba una arriba para comenzar.",
    ),
    "exp_list_outdated_warning": (
        "⚠️ WARNING THIS REFERENCE MAY BE OUTDATED - this list was uploaded {days} days ago.",
        "⚠️ ADVERTENCIA, ESTA REFERENCIA PUEDE ESTAR DESACTUALIZADA - esta lista se subió hace {days} días.",
    ),
    "exp_invoice_header": ("2. Invoice to stamp", "2. Factura para completar"),
    "exp_invoice_uploader": (
        "Invoice / order confirmation (.xlsx)",
        "Factura / confirmación de pedido (.xlsx)",
    ),
    "exp_go_button": ("Go", "Procesar"),
    "exp_go_hint": (
        "Upload both an expiration dates list and an invoice to continue.",
        "Suba tanto una lista de fechas de vencimiento como una factura para continuar.",
    ),
    "exp_result_line": (
        "✅ Matched {matched} of {total} item(s). {not_found} had no expiration date on file and "
        "were marked {not_found_value} - that's expected for some items, not a sign anything went wrong.",
        "✅ Se encontraron {matched} de {total} artículo(s). {not_found} no tenían fecha de vencimiento "
        "registrada y se marcaron como {not_found_value} - eso es normal para algunos artículos, no indica un error.",
    ),
    "exp_download_button": (
        "⬇️ Download stamped invoice",
        "⬇️ Descargar factura completada",
    ),
    "exp_finished_button": (
        "🏁 Finished - start a new batch",
        "🏁 Terminado - comenzar un nuevo lote",
    ),
    "exp_error_list_headers": (
        "Couldn't find a tab with item codes and expiration dates in that file. Some tab needs columns like "
        "\"Item #\" (or \"C&S Code\") and \"Expiration Date\".",
        "No se encontró una pestaña con códigos de artículo y fechas de vencimiento en ese archivo. Alguna pestaña "
        "necesita columnas como \"Item #\" (o \"C&S Code\") y \"Expiration Date\".",
    ),
    "exp_error_invoice_headers": (
        "Couldn't find an \"Item No\" column in that invoice.",
        "No se encontró una columna \"Item No\" en esa factura.",
    ),
    "exp_error_generic": (
        "Couldn't read that file: {error}",
        "No se pudo leer ese archivo: {error}",
    ),
    # --- upload tab ---
    "drop_photos": ("Drop photos or a PDF order here", "Suelte fotos o un PDF de pedido aquí"),
    "customer": ("Customer", "Cliente"),
    "select_customer": ("Select a customer...", "Seleccione un cliente..."),
    "other_customer": ("Other Customer", "Otro Cliente"),
    "customer_help_cloud": (
        "Required - names the output file after the customer.",
        "Obligatorio: el archivo de salida llevará el nombre del cliente.",
    ),
    "customer_help_local": (
        "Required - names the output file after the customer and, if a parent folder "
        "is configured in Customer Batches, also saves a copy into that customer's Output folder.",
        "Obligatorio: el archivo de salida llevará el nombre del cliente y, si hay una carpeta principal "
        "configurada en Lotes por Cliente, también guarda una copia en la carpeta Output de ese cliente.",
    ),
    "select_customer_warning": (
        "Select a customer above before extracting.",
        "Seleccione un cliente arriba antes de procesar.",
    ),
    "go_process": ("GO PROCESS", "¡A PROCESAR!"),
    "go_hint": (
        "Add photos and pick a customer to enable this button.",
        "Agregue fotos y elija un cliente para activar este botón.",
    ),
    "job_started": (
        "Started processing {n} photo(s) for {customer} in the background - you don't need to keep this page "
        "open. You can upload another batch right away.",
        "Se empezaron a procesar {n} foto(s) de {customer} en segundo plano: no necesita mantener esta página "
        "abierta. Puede subir otro lote de inmediato.",
    ),
    "jobs_title": ("Orders in progress", "Órdenes en proceso"),
    "jobs_caption": (
        "Photos are processed in the background on the server - you can close this tab or let your "
        "screen sleep, then come back and pick up here.",
        "Las fotos se procesan en segundo plano en el servidor: puede cerrar esta pestaña o dejar que la "
        "pantalla se suspenda, y luego volver y continuar aquí.",
    ),
    "job_photos": ("{n} photo(s)", "{n} foto(s)"),
    "status_processing": ("PROCESSING", "PROCESANDO"),
    "job_progress": ("{done} of {total} photos done", "{done} de {total} fotos listas"),
    "status_ready": ("READY TO REVIEW", "LISTO PARA REVISAR"),
    "open_review": ("OPEN TO REVIEW", "ABRIR PARA REVISAR"),
    "job_interrupted": (
        "⚠️ Interrupted (the server restarted mid-run) - your photos are saved, restart to continue.",
        "⚠️ Interrumpido (el servidor se reinició durante el proceso): sus fotos están guardadas, reinicie para continuar.",
    ),
    "job_failed": ("❌ Failed: {error}", "❌ Falló: {error}"),
    "restart": ("Restart", "Reiniciar"),
    "dismiss": ("Dismiss", "Descartar"),
    "dismiss_confirm": (
        "Delete this order and its photos? This can't be undone.",
        "¿Eliminar este pedido y sus fotos? No se puede deshacer.",
    ),
    "dismiss_yes": ("Yes, dismiss", "Sí, descartar"),
    "dismiss_no": ("Keep it", "Conservarlo"),
    "draft_restored": (
        "Your review edits are saved automatically - if the page reloads, they come back when you reopen this order.",
        "Sus cambios de revisión se guardan automáticamente: si la página se recarga, vuelven al reabrir este pedido.",
    ),
    "photo_counts": (
        "Per-photo counts (for checking accuracy)",
        "Conteo por foto (para verificar la precisión)",
    ),
    "photo_problems": ("Some photos had problems:", "Algunas fotos tuvieron problemas:"),
    "rows_found": ("Marked rows found: {n}", "Filas marcadas encontradas: {n}"),
    "customer_label": ("Customer: {name}", "Cliente: {name}"),
    "review_needed": (
        "⚠️ {n} row(s) need a quick double-check before the results are shown.",
        "⚠️ {n} fila(s) necesitan una revisión rápida antes de mostrar los resultados.",
    ),
    "review_hint": (
        "Fix the Qty if it's wrong, or check \"Ignore\" to drop a duplicate/bad row from the export.",
        "Corrija la cantidad si es incorrecta, o marque \"Ignorar\" para excluir una fila duplicada o errónea de la exportación.",
    ),
    "commit_review": ("Commit review and show results", "Confirmar revisión y mostrar resultados"),
    "no_preview": ("(no preview available)", "(vista previa no disponible)"),
    "pdf_customer_detected": (
        "Detected customer on this PDF: {name} - already selected below (pick a different one if it's wrong).",
        "Cliente detectado en este PDF: {name}: ya seleccionado abajo (elija otro si no es correcto).",
    ),
    "pdf_customer_new": (
        "New customer detected on this PDF: {name}. Add it to the customer list, or pick an existing one below.",
        "Nuevo cliente detectado en este PDF: {name}. Agréguelo a la lista de clientes, o elija uno existente abajo.",
    ),
    "job_po": ("PO # {po}", "OC # {po}"),
    "pdf_add_customer": ("Add \"{name}\" as a customer", "Agregar \"{name}\" como cliente"),
    "pdf_customer_added": (
        "Added {name} to the customer list - it will be pre-selected automatically next time.",
        "Se agregó {name} a la lista de clientes: se preseleccionará automáticamente la próxima vez.",
    ),
    "pdf_no_text": (
        "This PDF has no selectable text, so it looks like a scanned or faxed document - it'll be read "
        "from its page images instead. Customer auto-detection isn't available for this file; please pick "
        "the customer below.",
        "Este PDF no tiene texto seleccionable, por lo que parece ser un documento escaneado o enviado por "
        "fax - se leerá a partir de las imágenes de sus páginas. La detección automática del cliente no "
        "está disponible para este archivo; seleccione el cliente abajo.",
    ),
    "cant_find": (
        "🔍 Can't find item {item}? Show the full section",
        "🔍 ¿No encuentra el artículo {item}? Mostrar la sección completa",
    ),
    "item_num": ("Item #", "Artículo #"),
    "recheck_ok": (
        "✅ Checked: {code} is in the catalog as item {item} - {desc}. It was only a misread; nothing else to do here.",
        "✅ Verificado: {code} está en el catálogo como artículo {item} - {desc}. Solo fue un error de lectura; no hay nada más que hacer.",
    ),
    "recheck_new": (
        "🆕 {code} is not in the catalog. It will be saved as a new item when you commit (and remembered once you keep it twice).",
        "🆕 {code} no está en el catálogo. Se guardará como artículo nuevo al confirmar (y se recordará cuando lo conserve dos veces).",
    ),
    "recheck_in_catalog": (
        "✅ Checked: {code} is in the catalog - {desc}.",
        "✅ Verificado: {code} está en el catálogo - {desc}.",
    ),
    "recheck_not_in_catalog": (
        "ℹ️ {code} is not in the catalogs. Please make sure it matches the sheet.",
        "ℹ️ {code} no está en los catálogos. Verifique que coincida con la hoja.",
    ),
    "recheck_mismatch": (
        "⚠️ {code} is in the catalog as item {item} - {desc}, which doesn't match this row's description. Please double-check.",
        "⚠️ {code} está en el catálogo como artículo {item} - {desc}, que no coincide con la descripción de esta fila. Verifique.",
    ),
    "catalog_item_for_upc": ("Catalog item # for this UPC: {code}", "Artículo # del catálogo para este UPC: {code}"),
    "hw_value": ("Qty", "Cantidad"),
    "ai_usage_title": ("AI usage - {month}", "Uso de IA - {month}"),
    "ai_usage_none": (
        "No AI-usage numbers for this month yet - they are recorded for each order you commit from now on.",
        "Todavía no hay cifras de uso de IA para este mes: se registran en cada pedido que confirme a partir de ahora.",
    ),
    "ai_cheap_calls": ("Cheap-model calls", "Llamadas al modelo económico"),
    "ai_per_order_photo": ("{order} per order · {photo} per photo", "{order} por pedido · {photo} por foto"),
    "ai_disagreements": ("Disagreements → premium", "Desacuerdos → premium"),
    "ai_of_rows": ("{pct} of {rows} rows", "{pct} de {rows} filas"),
    "ai_resolved": ("Premium could resolve", "El premium pudo resolver"),
    "ai_unresolved": ("Premium could not resolve", "El premium no pudo resolver"),
    "ai_of_disagreements": ("{pct} of the disagreements", "{pct} de los desacuerdos"),
    "ai_usage_note": (
        "Based on {orders} order(s) committed since tracking began. A cheap-model call is one paid reading (each "
        "photo takes about 5: a rotation check plus two readings of each half of the page). The three other numbers "
        "count ONLY rows where the two cheap readings disagreed (different Qty, only one found the row, or read "
        "differently across overlapping crops) and the premium model was asked to settle it - rows flagged for a "
        "Qty of 6 or higher, a catalog problem or low confidence are not counted. \"Could resolve\" means the premium "
        "model sided with one of the two cheap readings (a 2-of-3 majority - the row is then NOT sent to a human unless "
        "it has another reason to be reviewed, such as a Qty of 6 or higher) or showed there was no mark; \"could not\" "
        "means it gave a different value, no value, or failed, and the row goes to a human.",
        "Basado en {orders} pedido(s) confirmados desde que empezó el registro. Una llamada al modelo económico es una "
        "lectura de pago (cada foto usa unas 5: una revisión de rotación más dos lecturas de cada mitad de la página). "
        "Las otras tres cifras cuentan SOLO las filas donde las dos lecturas económicas no coincidieron (distinta "
        "cantidad, solo una encontró la fila, o se leyó distinto en recortes superpuestos) y se pidió al modelo "
        "premium que lo resolviera; no se cuentan las filas marcadas por una cantidad de 6 o más, un problema de "
        "catálogo o baja confianza. \"Pudo resolver\" significa que el premium coincidió con una de las dos lecturas "
        "económicas (una mayoría de 2 de 3: la fila NO se envía a una persona salvo que tenga otro motivo de revisión, "
        "como una cantidad de 6 o más) o mostró que no había marca; \"no pudo\" significa que dio un valor distinto, "
        "ningún valor, o falló, y la fila va a una persona.",
    ),
    "ai_orders_table": ("Orders", "Pedidos"),
    "ignore_row": ("Ignore this row", "Ignorar esta fila"),
    "qty_gate": (
        "⚠️ Are you sure these quantities are correct? {n} item(s) have a quantity of {threshold} or higher.",
        "⚠️ ¿Está seguro de que estas cantidades son correctas? {n} artículo(s) tienen una cantidad de {threshold} o más.",
    ),
    "qty_confirmed": (
        "✅ Quantities confirmed ({n} item(s) of {threshold} or higher).",
        "✅ Cantidades confirmadas ({n} artículo(s) de {threshold} o más).",
    ),
    "qty_edit": ("Edit the confirmed quantities", "Editar las cantidades confirmadas"),
    "quantity": ("Quantity", "Cantidad"),
    "confirm_qty": ("Confirm quantities and continue", "Confirmar cantidades y continuar"),
    "confirm_qty_first": (
        "Confirm the quantities above to see the results and export.",
        "Confirme las cantidades de arriba para ver los resultados y exportar.",
    ),
    "also_saved": ("Also saved to {path}", "También guardado en {path}"),
    "dl_csv": ("Download CSV", "Descargar CSV"),
    "dl_excel_again": ("Download Excel (again)", "Descargar Excel (otra vez)"),
    "dl_upload_again": ("Download upload file (again)", "Descargar archivo para cargar (otra vez)"),
    "order_finished": (
        "✅ Order finished — 2 files have been downloaded: {a} and {b}",
        "✅ Orden terminada — se descargaron 2 archivos: {a} y {b}",
    ),
    "no_rows": (
        "No handwritten-marked rows were found in these photos.",
        "No se encontraron filas con marcas manuscritas en estas fotos.",
    ),
    "close_order": ("Close this order", "Cerrar esta orden"),
    # --- customer batches tab (local only) ---
    "batches_title": ("Customer Batches", "Lotes por Cliente"),
    "batches_caption": (
        "Watches each SVn subfolder under the parent folder for new photos. Clean batches produce "
        "output automatically; batches needing review show up here, color-coded, until committed.",
        "Vigila cada subcarpeta SVn de la carpeta principal en busca de fotos nuevas. Los lotes limpios generan "
        "el archivo automáticamente; los lotes que necesitan revisión aparecen aquí, con colores, hasta que se confirmen.",
    ),
    "parent_folder": (
        "Parent folder (contains SV1 through SV13 subfolders)",
        "Carpeta principal (contiene las subcarpetas SV1 a SV13)",
    ),
    "parent_folder_help": (
        "Drop photos directly into each SVn folder - it's created automatically. Output is shared "
        "(files are named per-customer), and Processed keeps a per-customer subfolder. Remembered between sessions.",
        "Suelte las fotos directamente en cada carpeta SVn (se crea automáticamente). Output es compartida "
        "(los archivos llevan el nombre del cliente) y Processed guarda una subcarpeta por cliente. Se recuerda entre sesiones.",
    ),
    "watch_toggle": ("Watch all customer folders", "Vigilar todas las carpetas de clientes"),
    "not_watching": (
        "Not watching new photos - existing pending reviews below are still shown and actionable.",
        "No se están vigilando fotos nuevas: las revisiones pendientes de abajo se siguen mostrando y se pueden atender.",
    ),
    "enter_parent": ("Enter a parent folder path above.", "Escriba arriba la ruta de la carpeta principal."),
    "folder_missing": ("Folder does not exist: {path}", "La carpeta no existe: {path}"),
    "banner_flagged": (
        "🚨 {n} row(s) across customer folders need your review before their output "
        "can be produced — see the \"Customer Batches\" tab.",
        "🚨 {n} fila(s) en las carpetas de clientes necesitan su revisión antes de poder generar su archivo "
        "— vea la pestaña \"Lotes por Cliente\".",
    ),
    "sv_in_progress": ("{n} photo(s) in progress", "{n} foto(s) en proceso"),
    "sv_need_review": ("{n} row(s) need review", "{n} fila(s) necesitan revisión"),
    "sv_done_today": ("already processed today", "ya procesado hoy"),
    "sv_up_to_date": ("up to date", "al día"),
    "review_sv": ("Review {sv}", "Revisar {sv}"),
    "batch_line": (
        "**Batch {id}** — {n} row(s), {m} need review",
        "**Lote {id}** — {n} fila(s), {m} necesitan revisión",
    ),
    "commit_output": ("Commit review and produce output", "Confirmar revisión y generar archivo"),
    "saved_file": ("✅ Saved {name} with {n} row(s).", "✅ Se guardó {name} con {n} fila(s)."),
    "all_ignored": (
        "Every row in this batch was marked ignore - no output file was produced.",
        "Todas las filas de este lote se marcaron como ignoradas: no se generó ningún archivo.",
    ),
    "detected_working": (
        "📸 {sv}: detected {n} photo(s). Working on them...",
        "📸 {sv}: se detectaron {n} foto(s). Procesándolas...",
    ),
    "starting": ("Starting...", "Iniciando..."),
    "finished_photo": ("Finished {done}/{total} ({name})", "Terminada {done}/{total} ({name})"),
    "failed_photo": ("Failed {name} ({done}/{total})", "Falló {name} ({done}/{total})"),
    "done_text": ("Done.", "Listo."),
    "flagged_warning": (
        "🚨 {sv}: processed {done} photo(s), found {n} marked row(s), but {m} need review before output can be "
        "produced. No output file was written yet.",
        "🚨 {sv}: se procesaron {done} foto(s), se encontraron {n} fila(s) marcadas, pero {m} necesitan revisión "
        "antes de generar el archivo. Todavía no se escribió ningún archivo.",
    ),
    "clean_success": (
        "✅ {sv}: processed {done} photo(s), found {n} marked row(s) - saved to {name}.",
        "✅ {sv}: se procesaron {done} foto(s), se encontraron {n} fila(s) marcadas - guardado en {name}.",
    ),
    "none_found": (
        "✅ {sv}: processed {done} photo(s), no marked rows found.",
        "✅ {sv}: se procesaron {done} foto(s), no se encontraron filas marcadas.",
    ),
    "photos_failed": (
        "{sv}: {n} photo(s) failed and were left in Input: {list}",
        "{sv}: {n} foto(s) fallaron y se dejaron en Input: {list}",
    ),
    "settling": (
        "📸 {sv}: detected {n} photo(s), waiting for the folder to settle...",
        "📸 {sv}: se detectaron {n} foto(s), esperando a que la carpeta se estabilice...",
    ),
    # --- reports tab ---
    "reports_title": ("Usage Reports", "Reportes de Uso"),
    "reports_caption": (
        "Cumulative within a month; a new file starts each month.",
        "Acumulado dentro del mes; cada mes se inicia un archivo nuevo.",
    ),
    "no_reports": (
        "No batches committed yet this month or any prior month - nothing to report.",
        "Aún no se ha confirmado ningún lote este mes ni en meses anteriores: no hay nada que reportar.",
    ),
    "month": ("Month", "Mes"),
    "dl_report": ("Download {month} report (CSV)", "Descargar reporte de {month} (CSV)"),
    # --- settings tab ---
    "settings_title": ("Settings", "Configuración"),
    "settings_caption": (
        "Change the OpenAI API key this app uses. Takes effect immediately, no restart needed.",
        "Cambie la clave de API de OpenAI que usa esta app. Se aplica de inmediato, sin reiniciar.",
    ),
    "current_key": ("Current key", "Clave actual"),
    "none_set": ("(none set)", "(ninguna)"),
    "new_key": ("New API key", "Nueva clave de API"),
    "save_apply": ("Save and apply", "Guardar y aplicar"),
    "test_key": ("Test current key", "Probar clave actual"),
    "key_saved": ("Key saved and applied to this session.", "Clave guardada y aplicada a esta sesión."),
    "paste_key_first": ("Paste a key before saving.", "Pegue una clave antes de guardar."),
    "key_works": ("Key works - test call succeeded.", "La clave funciona: la llamada de prueba fue exitosa."),
    "test_failed": ("Test call failed: {e}", "La llamada de prueba falló: {e}"),
    "catalog_title": ("Item Catalogs", "Catálogos de Artículos"),
    "catalog_caption": (
        "Every catalog below stays active, and an item number is searched in all of them. Drop a newer file on a "
        "catalog's box to replace it. Used to catch misread item codes: a code that's never been seen with the "
        "description it's paired with gets auto-corrected when the fix is unambiguous, or flagged for review otherwise.",
        "Todos los catálogos de abajo permanecen activos y el número de artículo se busca en cada uno. Suelte un archivo "
        "más nuevo sobre el recuadro de un catálogo para reemplazarlo. Sirve para detectar códigos mal leídos: un código "
        "que nunca se ha visto con la descripción a la que está asociado se corrige automáticamente cuando la corrección "
        "es inequívoca, o se marca para revisión en caso contrario.",
    ),
    "catalog_loaded": (
        "Catalog loaded: {filename} - {n} item(s), last updated {when}.",
        "Catálogo cargado: {filename} - {n} artículo(s), última actualización {when}.",
    ),
    "catalog_outdated_warning": (
        "⚠️ WARNING THIS CATALOG MAY BE OUTDATED - it was uploaded {days} days ago.",
        "⚠️ ADVERTENCIA, ESTE CATÁLOGO PUEDE ESTAR DESACTUALIZADO - se subió hace {days} días.",
    ),
    "catalog_remove": ("Remove", "Quitar"),
    "catalog_remove_confirm": ("Remove this catalog? Its items will no longer be searched.", "¿Quitar este catálogo? Sus artículos ya no se buscarán."),
    "catalog_slot_master": ("Master catalog (AGS)", "Catálogo maestro (AGS)"),
    "catalog_slot_sal_grocery": ("Save a Lot - Grocery", "Save a Lot - Abarrotes"),
    "catalog_slot_sal_dairy_deli": ("Save a Lot - Dairy and Deli", "Save a Lot - Lácteos y Deli"),
    "catalog_slot_empty": ("No file uploaded yet.", "Aún no se ha subido ningún archivo."),
    "catalog_drop": ("Drop the catalog file here (.xlsx or .xls)", "Suelte aquí el archivo del catálogo (.xlsx o .xls)"),
    "catalog_replace_drop": ("Drop a newer file here to replace it (.xlsx or .xls)", "Suelte aquí un archivo más nuevo para reemplazarlo (.xlsx o .xls)"),
    "catalog_replace": ("Replace catalog", "Reemplazar catálogo"),
    "catalog_remove_yes": ("Yes, remove", "Sí, quitar"),
    "catalog_filename_unknown": ("(file name not recorded)", "(nombre de archivo no registrado)"),
    "catalog_reading": ("Reading the catalog (this can take a few seconds)...", "Leyendo el catálogo (puede tardar unos segundos)..."),
    "catalog_unreadable": (
        "Catalog file exists but couldn't be read: {e}",
        "El archivo del catálogo existe pero no se pudo leer: {e}",
    ),
    "no_catalog": (
        "No catalog uploaded yet - item-code cross-checking is off until one is.",
        "Aún no se ha subido un catálogo: la verificación de códigos de artículo está desactivada hasta que se suba uno.",
    ),
    "save_catalog": ("Save catalog", "Guardar catálogo"),
    "learned_caption": (
        "Learned: {confirmed} new item(s) confirmed and now trusted like a catalog entry, "
        "{pending} still awaiting a {thr}nd confirmation, {aliases} alternate description wording(s) accepted, "
        "{corrections} auto-correction(s) made so far.",
        "Aprendido: {confirmed} artículo(s) nuevo(s) confirmado(s) y ya tratados como una entrada del catálogo, "
        "{pending} aún esperan la confirmación n.º {thr}, {aliases} redacción(es) alternativa(s) de descripción "
        "aceptada(s), {corrections} corrección(es) automática(s) hasta ahora.",
    ),
    "correction_history": ("Auto-correction history", "Historial de correcciones automáticas"),
    "clear_autocorrections": ("🗑️ Clear Autocorrections", "🗑️ Borrar Autocorrecciones"),
    "clear_autocorrections_confirm": (
        "Sure to delete the Autocorrections? This removes every learned new-item confirmation, "
        "accepted description wording, old-item pairing, and the correction history. This can't be undone.",
        "¿Seguro que desea borrar las Autocorrecciones? Esto elimina toda confirmación de artículo nuevo "
        "aprendida, redacción de descripción aceptada, emparejamiento de artículo anterior y el historial "
        "de correcciones. Esto no se puede deshacer.",
    ),
    "clear_autocorrections_yes": ("Yes, delete", "Sí, borrar"),
    "clear_autocorrections_no": ("Cancel", "Cancelar"),
    "autocorrections_cleared": ("Autocorrections cleared.", "Autocorrecciones borradas."),
}

MONTHS = {
    "en": ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"],
    "es": ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"],
}

# display-only column labels (the CSV/Excel files always keep the stable English headers)
COLUMN_LABELS_ES = {
    "timestamp": "fecha y hora", "customer": "cliente", "batch_id": "id del lote", "num_photos": "fotos",
    "items_no_escalation": "artículos sin revisión premium", "items_resolved_by_premium": "resueltos por el modelo premium",
    "items_reached_human_review": "llegaron a revisión humana", "items_human_agreed": "humano de acuerdo",
    "items_human_disagreed": "humano corrigió", "from": "de", "to": "a", "description": "descripción",
    "file": "archivo", "deskew": "enderezado", "rotation_applied_degrees": "rotación aplicada (grados)",
    "rows_seen_across_crops": "filas vistas en los recortes", "escalated_to_premium": "escaladas al modelo premium",
    "dropped_as_false_detection": "descartadas como falsa detección",
    "auto_suppressed_known_artifact": "suprimidas (artefacto conocido)",
    "no_escalation_needed": "sin necesidad de escalar", "resolved_by_premium": "resueltas por el modelo premium",
    "items_before_dedupe": "artículos antes de depurar duplicados", "items_returned": "artículos devueltos",
    "flagged_for_review": "marcados para revisión",
    "item_no": "artículo #", "Qty": "Cantidad", "Catalog Tab": "Pestaña del catálogo", "brand": "marca", "pack": "paquete", "size": "tamaño",
    "old_item": "artículo anterior", "needs_review": "requiere revisión", "review_reason": "motivo de revisión",
    "source_image": "foto de origen", "confidence": "confianza", "mark_side": "lado de la marca",
    "appears_altered": "parece alterada", "escalated": "escalada",
    "rows_found": "filas encontradas", "cheap_model_calls": "llamadas modelo económico",
    "premium_model_calls": "llamadas modelo premium", "disagreements_to_premium": "desacuerdos enviados al premium",
    "disagreements_resolved": "desacuerdos resueltos", "disagreements_unresolved": "desacuerdos sin resolver",
    "po_number": "número de orden de compra",
}


def current_lang() -> str:
    try:
        code = st.session_state.get("lang")
    except Exception:
        code = None
    return code if code in LANGS else "en"


def t(key: str, **kwargs) -> str:
    en, es = _T[key]
    text = es if current_lang() == "es" else en
    return text.format(**kwargs) if kwargs else text


def column_label(name: str) -> str:
    return COLUMN_LABELS_ES.get(name, name) if current_lang() == "es" else name


def translate_columns(df):
    return df.rename(columns={c: column_label(c) for c in df.columns})


def month_name(month_index: int) -> str:
    return MONTHS[current_lang()][month_index - 1]


# the review-reason texts are written in English inside the extraction pipeline (which runs
# in a detached thread with no language), so they're translated at display time instead
_REASON_PATTERNS_ES = [
    (r"^model was not confident in this reading( \(even after premium re-check\))?$",
     lambda m: "el modelo no tuvo confianza en esta lectura" + (" (incluso después de la revisión con el modelo premium)" if m.group(1) else "")),
    (r"^mark appears crossed out / scratched / voided - please verify it wasn't cancelled$",
     lambda m: "la marca parece tachada / raspada / anulada: verifique que no haya sido cancelada"),
    (r"^same row read differently across overlapping crops - please verify$",
     lambda m: "la misma fila se leyó distinto en recortes superpuestos: verifique"),
    (r"^(?:handwritten value|Qty) is (\d+) or higher - please verify$",
     lambda m: f"la cantidad es {m.group(1)} o mayor: verifique"),
    (r"^(?:handwritten value|Qty) read as 7 - easily confused with 1, please verify$",
     lambda m: "cantidad leída como 7 (se confunde fácilmente con 1): verifique"),
    (r"^the premium re-check read (.*), which the first readings \((.*)\) did not - it may be another row's mark, please check the photo$",
     lambda m: f"la revisión premium leyó {m.group(1)}, que las primeras lecturas ({m.group(2)}) no vieron: puede ser la marca de otra fila, verifique la foto"),
    (r"^item code could not be read - please enter it from the sheet$",
     lambda m: "no se pudo leer el código de artículo: ingréselo desde la hoja"),
    (r"^item code not found in the catalog \(may be a new item\) - please verify$",
     lambda m: "código de artículo no encontrado en el catálogo (podría ser un artículo nuevo): verifique"),
    (r"^item code's description doesn't match the catalog - please verify$",
     lambda m: "la descripción del código de artículo no coincide con el catálogo: verifique"),
    (r"^found by only one of two independent readings - please verify it is really marked$",
     lambda m: "encontrada en solo una de dos lecturas independientes: verifique que realmente esté marcada"),
    (r"^two independent readings disagree on the item code \((.*) vs (.*)\)$",
     lambda m: f"dos lecturas independientes no coinciden en el código de artículo ({m.group(1)} vs {m.group(2)})"),
    (r"^two independent readings disagree on the (?:handwritten value|Qty) \((.*) vs (.*)\)$",
     lambda m: f"dos lecturas independientes no coinciden en la cantidad ({m.group(1)} vs {m.group(2)})"),
    (r"^the same item was read more than once on this photo with different (?:quantities|Qty values) \((.*)\) - the lowest is shown, please check the photo$",
     lambda m: f"el mismo artículo se leyó más de una vez en esta foto con cantidades distintas ({m.group(1)}): se muestra la menor, verifique la foto"),
    (r"^item code (.*) is shared by rows with different descriptions - the code may be cut off or misread, please verify$",
     lambda m: f"el código de artículo {m.group(1)} lo comparten filas con descripciones distintas: el código puede estar cortado o mal leído, verifique"),
    (r"^item code (.*) appears more than once with different (?:handwritten values|Qty values) - please verify$",
     lambda m: f"el código de artículo {m.group(1)} aparece más de una vez con valores manuscritos distintos: verifique"),
    (r"^the PDF's own printed total \((.*) (.*)\) doesn't match what was extracted \((.*)\) - please check every row against the document$",
     lambda m: f"el total impreso en el PDF ({_ES_PDF_TOTAL_LABELS.get(m.group(1), m.group(1))} {m.group(2)}) no coincide con lo extraído ({m.group(3)}): verifique cada fila contra el documento"),
    (r"^the number read as the item code is the spreadsheet's own row number - please check the item number$",
     lambda m: "el número leído como código de artículo es el número de fila de la hoja de cálculo: verifique el número de artículo"),
    (r"^the visible start of the description doesn't match this item code in the catalog - please verify$",
     lambda m: "el inicio visible de la descripción no coincide con este código en el catálogo: verifique"),
    (r"^only (\d+) of (\d+) readings found this entry - please check the photo$",
     lambda m: f"solo {m.group(1)} de {m.group(2)} lecturas encontraron esta entrada: verifique la foto"),
    (r"^the readings disagree on the item number \((.*)\) - please check the photo$",
     lambda m: f"las lecturas no coinciden en el número de artículo ({m.group(1)}): verifique la foto"),
    (r"^the readings disagree on the Qty \((.*)\) - please check the photo$",
     lambda m: f"las lecturas no coinciden en la cantidad ({m.group(1)}): verifique la foto"),
    (r"^the reader was not sure of every digit - please check the photo$",
     lambda m: "el lector no estaba seguro de todos los dígitos: verifique la foto"),
    (r"^written over or crossed out - please check the photo$",
     lambda m: "escrito encima o tachado: verifique la foto"),
    (r"^no quantity was read for this entry - please check the photo$",
     lambda m: "no se leyó ninguna cantidad en esta entrada: verifique la foto"),
    (r"^this row is cut off by the edge of the screenshot - please verify its quantity and item number$",
     lambda m: "esta fila está cortada por el borde de la captura: verifique su cantidad y su número de artículo"),
    (r"^a red number next to this row wasn't matched to a row that was read - please check against the screenshot that no item was missed$",
     lambda m: "un número rojo junto a esta fila no se asoció a una fila leída: verifique en la captura que no falte ningún artículo"),
]

_ES_PDF_TOTAL_LABELS = {"printed total quantity": "cantidad total impresa", "printed item count": "cantidad de artículos impresa"}


def translate_reason(text: str) -> str:
    if current_lang() != "es" or not text:
        return text
    parts = []
    for part in text.split("; "):
        for pattern, render in _REASON_PATTERNS_ES:
            m = re.match(pattern, part)
            if m:
                part = render(m)
                break
        parts.append(part)
    return "; ".join(parts)


def display_customer(name: str | None) -> str:
    return t("other_customer") if name == "Other Customer" else (name or "?")


def _load_app_timezone():
    """Every date and time the app shows, logs or puts in a file name is US Eastern (AGS_TIMEZONE overrides),
    whatever the clock of the machine running it says - the cloud server is on UTC, which is already
    "tomorrow" on a Florida evening. Eastern follows the EST/EDT switch by itself. If the zone data can't be
    loaded the machine's own clock is used."""
    try:
        from zoneinfo import ZoneInfo
        return ZoneInfo(os.getenv("AGS_TIMEZONE", "America/New_York"))
    except Exception:
        return None


APP_TZ = _load_app_timezone()


def now_est() -> datetime.datetime:
    return datetime.datetime.now(APP_TZ)


def today_est() -> datetime.date:
    return now_est().date()


def est_from_epoch(epoch: float) -> datetime.datetime:
    return datetime.datetime.fromtimestamp(epoch, APP_TZ)


def format_job_time(epoch: float) -> str:
    moment = est_from_epoch(epoch)
    if current_lang() == "es":
        return f"{moment.day} {month_name(moment.month)[:3]} {moment:%H:%M}"
    return moment.strftime("%b %d %I:%M %p")


# the language is decided BEFORE set_page_config so the browser-tab title follows it too;
# it's mirrored into the URL (?lang=es) so a refresh or a reconnect after the screen sleeps
# doesn't silently flip the app back to English
if "lang" not in st.session_state:
    _qp_lang = st.query_params.get("lang", "en")
    st.session_state["lang"] = _qp_lang if _qp_lang in LANGS else "en"

st.set_page_config(page_title=t("app_title"), layout="wide")

APP_CSS = """<style>
.st-key-lang { display:flex; justify-content:flex-end; }
.st-key-go_process button { background:#0B3A8F !important; border:2px solid #082B6B !important; color:#fff !important; min-height:3.4rem; padding:0.6rem 1.6rem; box-shadow:0 2px 6px rgba(11,58,143,.35); }
.st-key-go_process button p { color:#fff !important; font-size:1.2rem !important; font-weight:800 !important; letter-spacing:.08em; }
.st-key-go_process button:hover { background:#0A2F73 !important; }
.st-key-go_process button:disabled { background:#9AA3B2 !important; border-color:#8992A3 !important; box-shadow:none; cursor:not-allowed; }
.st-key-go_process button:disabled p { color:#F1F3F6 !important; }
[class*="st-key-open_"] button { background:#1B5E20 !important; border:2px solid #124116 !important; color:#fff !important; min-height:3.4rem; box-shadow:0 2px 6px rgba(27,94,32,.35); }
[class*="st-key-open_"] button p { color:#fff !important; font-size:1.05rem !important; font-weight:800 !important; letter-spacing:.06em; }
[class*="st-key-open_"] button:hover { background:#154A19 !important; }
[class*="st-key-dismiss_"] button { background:#C62828 !important; border:1px solid #8E1B1B !important; min-height:2rem; padding:0.1rem 0.9rem; }
[class*="st-key-dismiss_"] button p { color:#fff !important; font-size:.85rem !important; font-weight:700 !important; }
[class*="st-key-dismiss_"] button:hover { background:#A61E1E !important; }
[class*="st-key-add_customer_"] button { background:#FFD600 !important; border:2px solid #B28F00 !important; color:#000 !important; min-height:3.4rem; box-shadow:0 2px 6px rgba(178,143,0,.45); }
[class*="st-key-add_customer_"] button p { color:#000 !important; font-size:1.3rem !important; font-weight:800 !important; }
[class*="st-key-add_customer_"] button:hover { background:#FFC400 !important; }
[class*="st-key-catalog_status_"] [data-testid="stAlert"] { min-height:11rem; }
.job-card { border-radius:10px; padding:16px 22px; color:#fff; margin:6px 0; }
.job-card.processing { background:#C75B00; animation:jobpulse 1.6s ease-in-out infinite; }
.job-card.ready { background:#1B5E20; }
.job-card .job-status { font-size:1.4rem; font-weight:800; letter-spacing:.06em; }
.job-card .job-title { font-size:1rem; margin-top:2px; }
.job-card .job-bar { height:10px; background:rgba(255,255,255,.3); border-radius:6px; margin-top:10px; overflow:hidden; }
.job-card .job-bar-fill { height:100%; background:#fff; border-radius:6px; }
.job-card .job-sub { font-size:.9rem; margin-top:6px; }
@keyframes jobpulse { 0%,100% { box-shadow:0 0 0 0 rgba(199,91,0,.55); } 50% { box-shadow:0 0 0 8px rgba(199,91,0,0); } }
[data-testid="stTabs"] [role="tablist"] { gap:4px; border-bottom:3px solid #0B3A8F; }
[data-testid="stTabs"] [data-testid="stTab"] { background:#5A6B87 !important; border-radius:10px 10px 0 0 !important; padding:0.7rem 1.5rem !important; transition:background .15s ease; }
[data-testid="stTabs"] [data-testid="stTab"] p { color:#fff !important; font-size:1.1rem !important; font-weight:700 !important; }
[data-testid="stTabs"] [data-testid="stTab"]:hover { background:#4A5A75 !important; }
[data-testid="stTabs"] [data-testid="stTab"][aria-selected="true"] { background:#0B3A8F !important; box-shadow:0 -2px 6px rgba(11,58,143,.35); }
[data-testid="stTabs"] [data-testid="stTab"][aria-selected="true"] p { font-weight:800 !important; }
[data-testid="stTabs"] .react-aria-SelectionIndicator { display:none !important; }
</style>"""
st.markdown(APP_CSS, unsafe_allow_html=True)

# The file-upload box's own text ("Upload", "200MB per file...") is built into Streamlit and
# can't be reached through the app's translation table, so in Spanish it's swapped via CSS.
# Scoped per uploader because the accepted file types differ. If a future Streamlit release
# changes that markup this quietly stops applying and the box just stays in English.
_DZ = '[data-testid="stFileUploaderDropzone"]'
_PHOTOS, _CATALOG = '[class*="st-key-uploader_"]', '[class*="st-key-catalog_upload"]'
UPLOADER_CSS_ES = "<style>" + "".join(
    f'{scope} {_DZ} [data-testid="stMarkdownContainer"] p{{font-size:0 !important;}}'
    f'{scope} {_DZ} [data-testid="stMarkdownContainer"] p::after{{content:"{button}";font-size:1rem;}}'
    f'{scope} {_DZ} [data-testid="stFileUploaderDropzoneInstructions"] span{{font-size:0 !important;}}'
    f'{scope} {_DZ} [data-testid="stFileUploaderDropzoneInstructions"] span::after{{content:"{limit}";font-size:0.875rem;}}'
    for scope, button, limit in (
        (_PHOTOS, "Subir fotos", "200 MB por archivo • JPG, PNG"),
        (_CATALOG, "Subir archivo", "200 MB por archivo • XLSX, XLS"),
    )
) + "</style>"
if current_lang() == "es":
    st.markdown(UPLOADER_CSS_ES, unsafe_allow_html=True)

_title_col, _lang_col = st.columns([5, 1.4], vertical_alignment="center")
with _title_col:
    st.title(t("app_title"))
with _lang_col:
    st.radio("Language / Idioma", list(LANGS), format_func=LANGS.get, key="lang", horizontal=True, label_visibility="collapsed")
if st.query_params.get("lang") != st.session_state["lang"]:
    st.query_params["lang"] = st.session_state["lang"]
st.caption(t("app_caption"))

ENV_PATH = Path(__file__).parent.parent / ".env"

# Cloud deployments (no shared local drive to watch) set AGS_CLOUD_MODE=1 to hide the
# folder-monitoring tab, and AGS_DATA_DIR to point item memory / usage reports at a
# mounted persistent volume instead of the app folder.
CLOUD_MODE = os.getenv("AGS_CLOUD_MODE", "").strip().lower() in ("1", "true", "yes")
DATA_DIR = Path(os.environ["AGS_DATA_DIR"]) if os.getenv("AGS_DATA_DIR") else Path(__file__).parent

api_key = os.getenv("OPENAI_API_KEY", "")
if not api_key or api_key == "paste-your-key-here":
    st.error(t("api_key_missing"))
    st.stop()

client = OpenAI(api_key=api_key)


def apply_new_api_key(new_key: str) -> None:
    """Saves the key to .env (so it persists across restarts) and swaps the live client
    immediately, so a key change takes effect in this running session without a restart."""
    global client
    new_key = new_key.strip()
    ENV_PATH.parent.mkdir(parents=True, exist_ok=True)
    if not ENV_PATH.exists():
        ENV_PATH.write_text("")
    set_key(str(ENV_PATH), "OPENAI_API_KEY", new_key)
    os.environ["OPENAI_API_KEY"] = new_key
    client = OpenAI(api_key=new_key)

CHEAP_MODEL = "gpt-5.6-luna"
PREMIUM_MODEL = "gpt-5.6-sol"

EXPORT_COLUMN_RENAME = {"handwritten_number": "Qty", "catalog_tab": "Catalog Tab"}
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def trigger_browser_download(files: list[tuple[bytes, str, str]]) -> None:
    """Fires browser downloads with no click needed, via hidden auto-clicked links -
    Streamlit's download_button can't do this itself since it only ever acts on a real click.
    Clicks are staggered so browsers treat them as separate downloads rather than dropping
    the later ones."""
    links, clicks = [], []
    for i, (file_bytes, filename, mime_type) in enumerate(files):
        b64 = base64.b64encode(file_bytes).decode()
        links.append(f'<a id="auto-dl-{i}" href="data:{mime_type};base64,{b64}" download="{filename}"></a>')
        clicks.append(f'setTimeout(function(){{document.getElementById("auto-dl-{i}").click();}},{i * 800});')
    components.html("".join(links) + "<script>" + "".join(clicks) + "</script>", height=0)


def to_export_df(items: list[dict]) -> pd.DataFrame:
    """Items -> the table that gets shown and exported. Internal working fields (review_id and
    anything starting with "_", e.g. the catalog-check flags) are for the app's own bookkeeping
    and must never leak into a file the user opens or uploads."""
    df = pd.DataFrame(items).drop(columns=["review_id"], errors="ignore")
    df = df.drop(columns=[c for c in df.columns if str(c).startswith("_")])
    if "item_no" in df.columns:
        try:
            catalog, _ = cached_catalog_and_learned()
        except Exception:
            catalog = {}
        position = list(df.columns).index("description") + 1 if "description" in df.columns else len(df.columns)
        df.insert(position, "catalog_tab", [catalog_tab_for(code, catalog) for code in df["item_no"]])
    if "UPC" in df.columns and "item_no" in df.columns:  # UPC sits right next to the item number
        cols = [c for c in df.columns if c != "UPC"]
        cols.insert(cols.index("item_no") + 1, "UPC")
        df = df[cols]
        df["UPC"] = df["UPC"].fillna("")
    return df.rename(columns=EXPORT_COLUMN_RENAME)


def build_upload_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """Just item_no + Qty, ready to upload into the ordering system. Quantities become real
    numbers where possible (a text-typed "4" trips up spreadsheet imports); anything that isn't
    a clean number is left exactly as read rather than dropped."""
    upload = df.reindex(columns=["item_no", "Qty"]).copy()
    numeric = pd.to_numeric(upload["Qty"], errors="coerce")
    upload["Qty"] = numeric.where(numeric.notna(), upload["Qty"])
    upload["Qty"] = upload["Qty"].map(lambda v: int(v) if isinstance(v, float) and v.is_integer() else v)
    return upload


WATCH_POLL_SECONDS = 8
WATCH_CONFIG_PATH = Path(__file__).parent / "watch_config.json"
PENDING_DIRNAME = "_pending_review"
SV_CODES = [f"SV{n}" for n in range(1, 14)]

SYSTEM_PROMPT = """You are extracting data from a photo of a printed inventory/order sheet.
The sheet has printed columns such as Brand, Pack, Size, Item No., Old Item, and Item Description.
Some rows have a NUMBER WRITTEN BY HAND in the margin, on the far left or far right of the row.

This image may be only the TOP or BOTTOM portion of a taller sheet, cropped with some overlap so nothing is missed.
If a row is cut off at the very top or bottom edge of the image (less than half of that row's text is visible),
SKIP it entirely - it will be fully visible in the neighboring crop. Only include rows that are more than half visible.

Work through the ENTIRE image methodically, top row to bottom row, left column of the table to right edge of the page.
Do not stop early or sample rows - every single printed row on the page must be checked for a handwritten mark
before you finalize your answer. Handwritten marks can be small, faint, or partially overlapping printed text -
look closely at the full margin on both sides of every row.

Some rows are visually TALL because the item description wraps onto its own line below the item-code line,
which can make a handwritten mark sit low in that row's margin, close to the NEXT row's line. Match a mark to
the row whose printed content (item code, description) it sits beside as a whole block, not just whichever
single printed line happens to be nearest to it vertically - a mark should not be shifted down onto the
following row just because it is drawn near the bottom of a tall row's cell. Pay special attention to the
VERY FIRST row on the page or crop: because there is no preceding row for context, a mark belonging to that
first row is the one most likely to be mistakenly shifted onto the second row instead. Before finalizing,
explicitly double check whether the first row has a handwritten mark that may have been attributed to the
second row by mistake.

SOME sheets are a different style: instead of a printed table with a handwritten quantity mark in the margin,
BOTH the item number AND the quantity are handwritten together as repeating pairs (item number, then quantity)
written straight onto the page. These handwritten-pair sheets are very often laid out in MULTIPLE side-by-side
columns - commonly 2 or 3 - rather than one single list running down the page. If you see this style, you MUST
scan the FULL WIDTH of the page and check every column block, not just the first one or two - entries keep
going in additional columns further to the right, and it is a serious error to stop after the first column(s).
For each handwritten pair, put the handwritten item number in item_no and the handwritten quantity in
handwritten_number; leave brand/pack/size/old_item/description empty since there is no printed table providing
those fields.

Find only the rows/pairs that have a handwritten number. Ignore every row that has no handwritten mark.

If instead the image is a screenshot of a spreadsheet - a left-most column of CONSECUTIVE ROW NUMBERS (for example
1098, 1099, 1100) and quantities TYPED in bold RED digits - then those row numbers are NEVER item numbers. The red
digit is the quantity and the item number is the cell immediately to the RIGHT of the red quantity.

IMPORTANT: every handwritten mark on this sheet is a DIGIT (0-9), never a slash, letter, or other symbol.
A handwritten mark that looks like a forward slash "/" or a lone diagonal stroke is always the digit "1"
written in a stylized way - transcribe it as "1", not as "/".

If a code (item_no or old_item) wraps across two printed lines within the same cell because the column is
narrow, concatenate it into ONE continuous code with NO space and no line break - e.g. "S122957" on one
line and "52" on the next line beneath it in the same cell means the code is "S12295752", not "S122957 52".

The ITEM CODE is the most important field of every row - the row is useless without it. Never leave item_no
empty when ANY printed code is legible in that row. Some sheets print a short item number at the far left
(which the photo can cut off or blur) AND a long code (for example 12 digits) in a column to the right of the
description and the handwritten mark. Use the item-number column when it is fully legible; when it is cut off,
blurred or missing for that row, use the long printed code from that row's own line instead. Copy the code
digit by digit exactly as printed. If you can only make out part of a code, give your best reading and set
confidence to "low" rather than leaving it empty. The code must come from the same printed line as the
description, never from a neighboring row.

For each marked row, return:
- brand
- pack
- size
- item_no
- old_item
- description
- handwritten_number (the handwritten value, as text)
- mark_side ("left" or "right")
- confidence: this field must be EXACTLY the string "high" or EXACTLY the string "low" - no other value
  (not "medium", not "high", not "certain", not a number) is allowed.
- appears_altered: true or false. Set this to true if the mark shows signs of being CROSSED OUT, SCRATCHED
  OVER, STRUCK THROUGH, or otherwise VOIDED - for example a digit with a line drawn through it, an X drawn
  over it, or messy overlapping strokes that look like correction rather than a single clean digit. This is
  different from ordinary messy handwriting: it specifically means the mark looks like someone tried to
  cancel or void it. Still give your best-guess handwritten_number even when appears_altered is true.
- row_bbox: the bounding box of this entire row (printed text plus the handwritten mark) within the image,
  as [x_min, y_min, x_max, y_max], each a fraction from 0.0 to 1.0 of the image width/height
  (0,0 is the top-left corner, 1,1 is the bottom-right corner). Be as precise as possible - a person will
  crop exactly this region out of the image to double-check your reading, so it must tightly contain the row.

Set confidence to "low" whenever you are not fully certain of the handwritten value - for example if it is faint,
smudged, partially cut off, overlapping printed text, or could plausibly be confused with a different digit
(1 vs 7, 6 vs 0, 3 vs 8, 5 vs 6, etc). Otherwise set it to "high" (never anything else). Do not default everything
to "high" - only use it when you are genuinely confident. A mark that appears_altered should virtually always
also be confidence "low", since a voided/crossed-out mark is not a value you can be truly confident in.

Respond ONLY with JSON in this exact shape:
{"total_rows_on_page": 0, "total_marked_rows_found": 0, "items": [{"brand": "", "pack": "", "size": "", "item_no": "", "old_item": "", "description": "", "handwritten_number": "", "mark_side": "", "confidence": "high", "appears_altered": false, "row_bbox": [0.0, 0.0, 1.0, 0.0]}]}

total_rows_on_page must be your count of every printed row visible on the page (marked or not).
total_marked_rows_found must equal the number of entries in items.
If a printed field is missing or unreadable, use an empty string for it. If there are no marked rows, return {"total_rows_on_page": N, "total_marked_rows_found": 0, "items": []}.
"""


OVERLAP_FRACTION = 0.25


def encode_pil_image(image: Image.Image) -> str:
    buffer = io.BytesIO()
    image.save(buffer, format="JPEG", quality=95)
    b64 = base64.b64encode(buffer.getvalue()).decode("utf-8")
    return f"data:image/jpeg;base64,{b64}"


def split_top_bottom(image: Image.Image) -> list[tuple[Image.Image, int]]:
    """Returns (crop_image, y_offset) pairs - y_offset is where this crop starts within the
    original full image, in pixels, so a row's position can later be compared across crops."""
    width, height = image.size
    overlap = int(height * OVERLAP_FRACTION)
    mid = height // 2
    top_y0 = 0
    bottom_y0 = max(0, mid - overlap)
    top = image.crop((0, top_y0, width, min(height, mid + overlap)))
    bottom = image.crop((0, bottom_y0, width, height))
    return [(top, top_y0), (bottom, bottom_y0)]


def merge_overlap_duplicates(items: list[dict]) -> list[dict]:
    """Rows sitting right at the top/bottom crop boundary can get caught by both crops - once
    cleanly, once cut off with a possibly garbled reading (including a misread item code that
    would slip past text-based duplicate checks). Detect these by physical Y-position overlap
    in the original photo instead of by text, and keep the more trustworthy of the two."""
    dropped = set()
    kept = []
    for i, item_a in enumerate(items):
        if i in dropped:
            continue
        range_a = item_a.get("_abs_bbox")
        match_j = None
        if range_a:
            for j in range(i + 1, len(items)):
                if j in dropped:
                    continue
                item_b = items[j]
                if item_b.get("_crop_side") == item_a.get("_crop_side"):
                    continue  # only cross-crop pairs can be this kind of duplicate
                range_b = item_b.get("_abs_bbox")
                if not range_b:
                    continue
                y0, y1 = max(range_a[0], range_b[0]), min(range_a[1], range_b[1])
                intersection = max(0.0, y1 - y0)
                union = max(range_a[1], range_b[1]) - min(range_a[0], range_b[0])
                if union > 0 and intersection / union > 0.3:
                    match_j = j
                    break
        if match_j is None:
            kept.append(item_a)
            continue
        item_b = items[match_j]
        dropped.add(match_j)
        a_conf = str(item_a.get("confidence", "high")).lower()
        b_conf = str(item_b.get("confidence", "high")).lower()
        if a_conf == "high" and b_conf != "high":
            winner = item_a
        elif b_conf == "high" and a_conf != "high":
            winner = item_b
        elif item_a.get("_edge_distance", 0) >= item_b.get("_edge_distance", 0):
            winner = item_a
        else:
            winner = item_b
        winner["_qty_readings"] = list(dict.fromkeys(
            [*item_a.get("_qty_readings", []), *item_b.get("_qty_readings", [])]
        ))
        kept.append(winner)
    return kept


def dedupe_items(items: list[dict]) -> list[dict]:
    seen = set()
    deduped = []
    for item in items:
        key = (
            str(item.get("item_no", "")).strip().lower(),
            str(item.get("description", "")).strip().lower(),
            str(item.get("handwritten_number", "")).strip().lower(),
        )
        if key in seen:
            continue
        seen.add(key)
        deduped.append(item)
    return deduped


HIGH_QTY_THRESHOLD = 6  # a handwritten quantity at or above this always needs a human look (5 is fine)


def is_suspiciously_high(value, threshold: float = HIGH_QTY_THRESHOLD) -> bool:
    try:
        return float(str(value).strip()) >= threshold
    except (ValueError, TypeError):
        return False


def reads_as_seven(value) -> bool:
    """A handwritten 7 is easily misread from (or as) a handwritten 1. Misreading a 7 as a 1
    is low-stakes, but the reverse - a real 1 coming out as 7 - would inflate an order, so every
    7 reading gets a mandatory human look regardless of the model's confidence."""
    try:
        return float(str(value).strip()) == 7
    except (ValueError, TypeError):
        return False


def resolve_duplicate_item_codes(items: list[dict]) -> list[dict]:
    """Purchase orders shouldn't have the same item code twice. If the same item_no shows up
    more than once in a batch: same handwritten value on every instance -> it's a processing
    duplicate, keep just one silently. Different values -> genuine conflict, flag all instances.
    On ONE photo the same item can only appear once, so repeats there are always a reading error."""
    order = []
    groups: dict[str, list[dict]] = {}
    no_code_items = []
    for item in items:
        code = str(item.get("item_no", "")).strip().lower()
        if not code:
            no_code_items.append(item)
            continue
        if code not in groups:
            groups[code] = []
            order.append(code)
        groups[code].append(item)

    def flag(row: dict, reason: str) -> None:
        reasons = [r for r in [row.get("review_reason", "")] if r]
        reasons.append(reason)
        row["needs_review"] = True
        row["review_reason"] = "; ".join(reasons)

    def is_strong(r: dict) -> bool:
        code_norm = normalize_catalog_text(r.get("item_no"))
        return bool(code_norm) and normalize_catalog_text(r.get("_catalog_strong")) == code_norm

    def quantity_of(row: dict) -> float:
        try:
            return float(str(row.get("handwritten_number", "")).strip())
        except ValueError:
            return float("inf")

    def collapse_same_photo(group: list[dict]) -> list[dict]:
        """The same item can only be on a photo once, so two rows of one cluster from the SAME photo
        are one row read twice (both readings, overlapping crops...). Show it once with the LOWEST
        quantity read - the human confirms the real number - and never drop it silently."""
        by_photo: dict[str, list[dict]] = {}
        for row in group:
            by_photo.setdefault(str(row.get("source_image", "")), []).append(row)
        out = []
        for rows in by_photo.values():
            if len(rows) == 1:
                out.append(rows[0])
                continue
            survivor = min(rows, key=lambda g: (quantity_of(g), bool(g.get("needs_review")), not is_strong(g)))
            seen = []
            for r in rows:
                v = str(r.get("handwritten_number", "")).strip()
                if v not in seen:
                    seen.append(v)
            if len(seen) > 1:
                # the older 'read differently across overlapping crops' note is superseded by this one
                survivor["review_reason"] = "; ".join(
                    part for part in str(survivor.get("review_reason", "")).split("; ")
                    if part and not part.startswith("same row read differently across overlapping crops")
                )
                flag(survivor, "the same item was read more than once on this photo with different Qty values "
                               f"({' vs '.join(seen)}) - the lowest is shown, please check the photo")
            out.append(survivor)
        return out

    result = []
    for code in order:
        all_rows = groups[code]
        # Rows with the same code but clearly DIFFERENT descriptions are different products that
        # merely share a code (typically one cut off by the photo edge: four 'SILK ALMOND MLK' rows
        # all reading '0252930'). They are not duplicates of each other, so none may be dropped.
        clusters: list[list[dict]] = []
        for row in all_rows:
            desc = normalize_catalog_text(row.get("description"))
            for cluster in clusters:
                rep = normalize_catalog_text(cluster[0].get("description"))
                # two rows that are both a verified real catalog item with this code ARE the same
                # product, however differently the two readings spelled the description
                same_upc = bool(row.get("UPC")) and row.get("UPC") == cluster[0].get("UPC")
                if (not desc or not rep or descriptions_near_identical(desc, rep) or same_upc
                        or (is_strong(row) and is_strong(cluster[0]))):
                    cluster.append(row)
                    break
            else:
                clusters.append([row])

        for group in [collapse_same_photo(g) for g in clusters]:
            if len(clusters) > 1:
                for g in group:
                    flag(g, f"item code {g.get('item_no', '')} is shared by rows with different descriptions - "
                            "the code may be cut off or misread, please verify")
            if len(group) == 1:
                result.append(group[0])
                continue
            values = {str(g.get("handwritten_number", "")).strip().lower() for g in group}
            if len(values) == 1:
                # same row seen twice: keep one, silently - the cleanest reading of it (one that is not
                # flagged and matched the catalog), not just whichever happened to come first
                result.append(min(group, key=lambda g: (bool(g.get("needs_review")), not is_strong(g))))
            else:
                for g in group:
                    flag(g, f"item code {g.get('item_no', '')} appears more than once with different "
                            "Qty values - please verify")
                    result.append(g)

    # Rows with no readable code can't be grouped by code, but two of them on the same photo with
    # the same description (spelled slightly differently) are still one row read twice.
    codeless_clusters: list[list[dict]] = []
    for row in no_code_items:
        desc = normalize_catalog_text(row.get("description"))
        for cluster in codeless_clusters:
            rep = normalize_catalog_text(cluster[0].get("description"))
            if (desc and rep and row.get("source_image") == cluster[0].get("source_image")
                    and descriptions_near_identical(desc, rep)):
                cluster.append(row)
                break
        else:
            codeless_clusters.append([row])
    for cluster in codeless_clusters:
        result.extend(collapse_same_photo(cluster))
    return result


def find_conflicting_keys(items: list[dict]) -> set:
    values_by_row = {}
    for item in items:
        row_key = (
            str(item.get("item_no", "")).strip().lower(),
            str(item.get("description", "")).strip().lower(),
        )
        values_by_row.setdefault(row_key, set()).add(str(item.get("handwritten_number", "")).strip().lower())
    return {row_key for row_key, values in values_by_row.items() if len(values) > 1}


def crop_region(image: Image.Image, bbox, pad_frac: float = 0.20, pad_abs: float = 0.03) -> Image.Image | None:
    if not isinstance(bbox, (list, tuple)) or len(bbox) != 4:
        return None
    try:
        x0, y0, x1, y1 = (float(v) for v in bbox)
    except (TypeError, ValueError):
        return None
    x0, x1 = sorted((max(0.0, min(1.0, x0)), max(0.0, min(1.0, x1))))
    y0, y1 = sorted((max(0.0, min(1.0, y0)), max(0.0, min(1.0, y1))))
    pad_x = (x1 - x0) * pad_frac + pad_abs
    pad_y = (y1 - y0) * pad_frac + pad_abs
    x0, x1 = max(0.0, x0 - pad_x), min(1.0, x1 + pad_x)
    y0, y1 = max(0.0, y0 - pad_y), min(1.0, y1 + pad_y)
    width, height = image.size
    box = (int(x0 * width), int(y0 * height), int(x1 * width), int(y1 * height))
    if box[2] <= box[0] or box[3] <= box[1]:
        return None
    return image.crop(box)


def crop_context_region(image: Image.Image, abs_y_range, min_pad_frac: float = 0.10) -> Image.Image | None:
    """Crop a generous full-width window from the ORIGINAL photo, centered on a row's actual
    known position - not bounded by which top/bottom crop-half it happened to be detected in.
    That's what makes this reliable as a fallback: it can't cut the target row off at a crop
    seam the way re-showing the source crop-half can."""
    if not abs_y_range:
        return None
    y0, y1 = sorted((max(0.0, min(1.0, abs_y_range[0])), max(0.0, min(1.0, abs_y_range[1]))))
    row_height = y1 - y0
    pad = max(min_pad_frac, row_height * 1.5)
    y0, y1 = max(0.0, y0 - pad), min(1.0, y1 + pad)
    width, height = image.size
    box = (0, int(y0 * height), width, int(y1 * height))
    if box[3] <= box[1]:
        return None
    return image.crop(box)


def order_corners(pts: np.ndarray) -> np.ndarray:
    rect = np.zeros((4, 2), dtype="float32")
    s = pts.sum(axis=1)
    rect[0] = pts[np.argmin(s)]
    rect[2] = pts[np.argmax(s)]
    diff = np.diff(pts, axis=1)
    rect[1] = pts[np.argmin(diff)]
    rect[3] = pts[np.argmax(diff)]
    return rect


def perspective_deskew(image: Image.Image) -> Image.Image | None:
    img_cv = cv2.cvtColor(np.array(image), cv2.COLOR_RGB2BGR)
    gray = cv2.cvtColor(img_cv, cv2.COLOR_BGR2GRAY)
    blurred = cv2.GaussianBlur(gray, (5, 5), 0)
    edges = cv2.dilate(cv2.Canny(blurred, 50, 150), np.ones((5, 5), np.uint8))
    contours, _ = cv2.findContours(edges, cv2.RETR_LIST, cv2.CHAIN_APPROX_SIMPLE)
    img_area = img_cv.shape[0] * img_cv.shape[1]

    for contour in sorted(contours, key=cv2.contourArea, reverse=True)[:5]:
        perimeter = cv2.arcLength(contour, True)
        approx = cv2.approxPolyDP(contour, 0.02 * perimeter, True)
        if len(approx) == 4 and cv2.contourArea(approx) > 0.3 * img_area:
            rect = order_corners(approx.reshape(4, 2).astype("float32"))
            (tl, tr, br, bl) = rect
            max_width = int(max(np.linalg.norm(br - bl), np.linalg.norm(tr - tl)))
            max_height = int(max(np.linalg.norm(tr - br), np.linalg.norm(tl - bl)))
            if max_width < 100 or max_height < 100:
                continue
            dst = np.array(
                [[0, 0], [max_width - 1, 0], [max_width - 1, max_height - 1], [0, max_height - 1]],
                dtype="float32",
            )
            matrix = cv2.getPerspectiveTransform(rect, dst)
            warped = cv2.warpPerspective(img_cv, matrix, (max_width, max_height), flags=cv2.INTER_CUBIC)
            return Image.fromarray(cv2.cvtColor(warped, cv2.COLOR_BGR2RGB))
    return None


def estimate_tilt_angle(image: Image.Image) -> float:
    img_cv = cv2.cvtColor(np.array(image), cv2.COLOR_RGB2BGR)
    height, width = img_cv.shape[:2]

    # search only the central region - photo edges/corners are where folded page corners,
    # torn edges, and background clutter live, and those produce diagonal lines that have
    # nothing to do with the table's actual tilt
    margin_x, margin_y = int(width * 0.12), int(height * 0.12)
    central = img_cv[margin_y : height - margin_y, margin_x : width - margin_x]

    gray = cv2.cvtColor(central, cv2.COLOR_BGR2GRAY)
    edges = cv2.Canny(gray, 50, 150)
    lines = cv2.HoughLinesP(
        edges, 1, np.pi / 180, threshold=150, minLineLength=central.shape[1] // 3, maxLineGap=20
    )
    if lines is None:
        return 0.0

    angles = []
    for line in lines:
        x1, y1, x2, y2 = np.asarray(line).reshape(4)
        angle = np.degrees(np.arctan2(y2 - y1, x2 - x1))
        # a handheld photo can genuinely be tilted quite a lot - the real defense against
        # noise (folded corners, background clutter) is the central-region restriction plus
        # the consistency check below, not a narrow angle cap
        if -40 < angle < 40:
            angles.append(angle)

    # require several roughly-agreeing lines before trusting the estimate at all; a couple
    # of stray lines (or lines that disagree wildly) are noise, not evidence of real tilt
    if len(angles) < 4:
        return 0.0
    if np.std(angles) > 3.0:
        return 0.0

    return float(np.median(angles))


def deskew_image(image: Image.Image) -> tuple[Image.Image, str]:
    warped = perspective_deskew(image)
    if warped is not None:
        return warped, "perspective-corrected"
    angle = estimate_tilt_angle(image)
    if abs(angle) > 0.3:
        rotated = image.rotate(angle, expand=True, fillcolor=(255, 255, 255), resample=Image.BICUBIC)
        return rotated, f"tilt-corrected({angle:.1f} deg)"
    return image, "none needed"


def detect_rotation_degrees(image: Image.Image, max_completion_tokens: int = 500) -> int:
    """On a dense/complex photo the model's reasoning can consume the ENTIRE token budget, leaving
    nothing for the actual answer (finish_reason == 'length', empty content) - exactly the failure
    call_vision_model already retries for. Before this fix, that empty response was silently read as
    'rotation_degrees: 0', so a photo that genuinely needed rotating was left as-is with no warning:
    the row extraction still mostly worked (the cheap model can read sideways text well enough), but
    every review-crop shown to a human came out sideways for that photo."""
    data_url = encode_pil_image(image)
    response = client.chat.completions.create(
        model=CHEAP_MODEL,
        reasoning_effort="medium",
        max_completion_tokens=max_completion_tokens,
        response_format={"type": "json_object"},
        messages=[
            {
                "role": "system",
                "content": (
                    "Look at this photo of a printed document. Determine how many degrees CLOCKWISE "
                    "the image must be rotated so the printed text reads normally, upright, left to right.\n"
                    "Base your answer on recognizable PRINTED WORDS (e.g. column headers, product names) - "
                    "words have one unambiguous correct reading orientation. Do not rely on rows of digits "
                    "alone to judge orientation, since numbers can look plausible rotated or even mirrored.\n"
                    'Respond ONLY with JSON: {"rotation_degrees": 0} where the value is exactly one of 0, 90, 180, 270.'
                ),
            },
            {
                "role": "user",
                "content": [
                    {"type": "image_url", "image_url": {"url": data_url, "detail": "high"}},
                ],
            },
        ],
    )
    choice = response.choices[0]
    if not choice.message.content:
        if choice.finish_reason == "length" and max_completion_tokens < 4000:
            return detect_rotation_degrees(image, max_completion_tokens=max_completion_tokens * 2)
        return 0  # out of retries, or an empty response for some other reason - fall back rather than crash a whole photo
    try:
        parsed = json.loads(choice.message.content)
        degrees = int(parsed.get("rotation_degrees", 0))
        return degrees if degrees in (0, 90, 180, 270) else 0
    except (ValueError, TypeError):
        return 0


def fix_orientation(image: Image.Image) -> tuple[Image.Image, dict]:
    image = ImageOps.exif_transpose(image)

    # fix gross sideways/upside-down rotation BEFORE fine perspective correction - the
    # perspective corner-ordering heuristic assumes the page is roughly right-side-up
    # already, so running it on a still-sideways photo can warp it in the wrong direction
    degrees = detect_rotation_degrees(image)
    rotation_checks = 2 if degrees else 1  # a rotation is verified with a second call
    if degrees:
        image = image.rotate(-degrees, expand=True)
        # verify the fix actually took - vision models can misjudge clockwise/counterclockwise;
        # if it's still off, this catches and corrects it rather than shipping a wrong guess
        confirm_degrees = detect_rotation_degrees(image)
        if confirm_degrees:
            image = image.rotate(-confirm_degrees, expand=True)
            degrees = f"{degrees}+{confirm_degrees}"

    image, deskew_note = deskew_image(image)
    return image, {"deskew": deskew_note, "rotation_applied_degrees": degrees, "rotation_checks": rotation_checks}


def call_vision_model(image: Image.Image, max_completion_tokens: int = 16000) -> dict:
    """A very dense page (many handwritten pairs, e.g. a multi-column notepad order) can push
    the model's combined reasoning+output tokens right up against the budget - if reasoning
    alone consumes it, the response comes back empty. Retries once with double the budget in
    that specific case rather than failing the whole photo outright."""
    data_url = encode_pil_image(image)
    response = client.chat.completions.create(
        model=CHEAP_MODEL,
        reasoning_effort="medium",
        max_completion_tokens=max_completion_tokens,
        response_format={"type": "json_object"},
        messages=[
            {"role": "system", "content": SYSTEM_PROMPT},
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": "Extract the handwritten-marked rows from this photo."},
                    {"type": "image_url", "image_url": {"url": data_url, "detail": "high"}},
                ],
            },
        ],
    )
    choice = response.choices[0]
    content = choice.message.content
    if not content:
        if choice.finish_reason == "length" and max_completion_tokens < 64000:
            retried = call_vision_model(image, max_completion_tokens=max_completion_tokens * 2)
            retried["_api_calls"] = retried.get("_api_calls", 1) + 1  # the retry is a paid call too
            return retried
        raise RuntimeError(
            f"Vision model returned an empty response (finish_reason={choice.finish_reason}) - "
            "this photo may be too dense for the current token budget."
        )
    try:
        parsed = json.loads(content)
    except json.JSONDecodeError as e:
        raise RuntimeError(f"Vision model response wasn't valid JSON ({e}): {content[:200]!r}") from e
    if isinstance(parsed, dict):
        parsed["_api_calls"] = 1  # for the usage report: how many paid calls this reading took
    return parsed


def escalate_uncertain_item(item: dict) -> None:
    crop_img = item.get("_crop_image")
    bbox = item.get("row_bbox")
    if crop_img is None or not bbox:
        return
    # a tight crop: the default padding pulls in the rows above and below, whose (often bolder)
    # handwritten marks the re-check then mistook for this row's own
    region = crop_region(crop_img, bbox, pad_frac=0.15, pad_abs=0.008)
    if region is None:
        return
    data_url = encode_pil_image(region)
    code = str(item.get("UPC") or item.get("item_no") or "").strip()
    row_identity = (
        f'The row to check is the one printed "{str(item.get("description", "")).strip()}"'
        + (f" (code {code})" if code else "") + ". "
    )
    item["_premium_called"] = True  # counted in the usage report: this row costs a premium-model call
    # Only one kind of premium call is reported on: the two cheap readings of this spot DISAGREED (different Qty,
    # only one found the row, or read differently across overlapping crops). Rows flagged for anything else
    # (Qty 6+, a catalog problem, low confidence...) are not part of that statistic.
    item["_premium_disagreement"] = bool(item.get("_reconcile_flag")) or "same row read differently across overlapping crops" in str(
        item.get("review_reason", "")
    )
    item["_premium_outcome"] = "unresolved"  # becomes "resolved" only if the answer below actually settles it
    try:
        response = client.chat.completions.create(
            model=PREMIUM_MODEL,
            reasoning_effort="high",
            max_completion_tokens=1000,
            response_format={"type": "json_object"},
            messages=[
                {
                    "role": "system",
                    "content": (
                        "You are looking at a small cropped region of one row from a printed order sheet. "
                        + row_identity
                        + "Handwritten marks belonging to OTHER rows can show at the top or bottom edge - ignore "
                        "them and read only the mark on this row's own line. "
                        "A prior automated pass flagged this row as uncertain - it is possible there is NO "
                        "handwritten mark here at all (a false detection) and mark_present should be false. "
                        "It's also possible the mark is CROSSED OUT, SCRATCHED OVER, or otherwise VOIDED rather "
                        "than a clean digit - if so set appears_altered to true and still give your best-guess value.\n"
                        "Look carefully at the whole margin before deciding.\n"
                        "If there IS a handwritten mark, it is always a digit 0-9 per character (a mark that "
                        'looks like a slash "/" is a stylized "1"). Read it as carefully as possible.\n'
                        "The confidence field must be EXACTLY \"high\" or EXACTLY \"low\" - no other value - "
                        "report your true confidence, do not default to high.\n"
                        'Respond ONLY with JSON: {"mark_present": true, "appears_altered": false, "handwritten_number": "", "confidence": "high"}'
                    ),
                },
                {
                    "role": "user",
                    "content": [
                        {"type": "image_url", "image_url": {"url": data_url, "detail": "high"}},
                    ],
                },
            ],
        )
        parsed = json.loads(response.choices[0].message.content)
        if not parsed.get("mark_present", True):
            item["_drop"] = True
            item["escalated"] = True
            item["_premium_outcome"] = "resolved"  # it showed the row was never really marked
            return
        value = parsed.get("handwritten_number")
        if value not in (None, ""):
            premium = str(value).strip()
            readings = [str(r).strip() for r in item.get("_qty_readings", []) if str(r).strip()]
            if readings and premium not in readings:
                # A value neither of the first readings saw is more likely a neighbouring row's mark than
                # a correction: keep the LOWEST first reading (the human sets the real number) and say so.
                numeric = []
                for r in readings:
                    try:
                        numeric.append((float(r), r))
                    except ValueError:
                        pass
                item["handwritten_number"] = min(numeric)[1] if numeric else readings[0]
                item["_premium_mismatch"] = premium
                item["confidence"] = "low"
            else:
                item["handwritten_number"] = value
                item["confidence"] = parsed.get("confidence", "low")
                item["_premium_outcome"] = "resolved"  # it sided with one of the cheap readings (2 of 3)
                if readings:
                    # A 2-of-3 majority settles the disagreement between the two cheap readings, so that flag is
                    # cleared - the row only still goes to a human if it has ANOTHER reason (Qty 6+, a 7, a catalog
                    # problem, the premium model itself unsure...), which flag_review re-checks from scratch.
                    item.pop("_reconcile_flag", None)
            item["appears_altered"] = bool(parsed.get("appears_altered", False))
            item["escalated"] = True
    except Exception:
        pass


POSITION_PAIR_MIN_OVERLAP = 0.5  # fraction of the shorter row box that must overlap vertically


def row_y_range(item: dict):
    bbox = item.get("row_bbox")
    try:
        y0, y1 = float(bbox[1]), float(bbox[3])
    except (TypeError, ValueError, IndexError):
        return None
    return (min(y0, y1), max(y0, y1))


def y_overlap(a, b) -> float:
    """Vertical overlap of two row boxes as a fraction of the shorter one (0 if unknown/disjoint)."""
    if not a or not b:
        return 0.0
    shorter = min(a[1] - a[0], b[1] - b[0])
    if shorter <= 0:
        return 0.0
    return max(0.0, min(a[1], b[1]) - max(a[0], b[0])) / shorter


def pick_reading_code(code_a: str, code_b: str) -> tuple[str, bool]:
    """Two readings of the SAME row disagree on its printed code. Returns (code to keep, real conflict).
    A blank loses to a code; a long code (a UPC) wins over a short fragment, since the sheet prints both
    and the short one is often cut off; a partial code loses to the longer code containing it. Only two
    unrelated codes of the same kind are a genuine disagreement a human has to settle."""
    if not code_a or not code_b or code_a == code_b:
        return (code_a or code_b), False
    is_long = lambda c: sum(ch.isdigit() for ch in c) >= 9
    if is_long(code_a) != is_long(code_b):
        return (code_a if is_long(code_a) else code_b), False
    longer, shorter = (code_a, code_b) if len(code_a) >= len(code_b) else (code_b, code_a)
    if shorter in longer:
        return longer, False
    return longer, True


def settle_code_conflict(item: dict, catalog: dict) -> None:
    """Two readings of the same row disagreed on the code. If exactly one of them is a real catalog
    item number or UPC, that settles it - no need to bother a human."""
    alt = item.get("_alt_code")
    if not item.get("_code_conflict") or not alt:
        return
    by_code, by_upc = catalog.get("by_code", {}), catalog.get("by_upc", {})
    is_known = lambda c: normalize_catalog_text(c) in by_code or bool(upc_key(c) and upc_key(c) in by_upc)
    current_known, alt_known = is_known(item.get("item_no")), is_known(alt)
    if current_known != alt_known:
        if alt_known:
            item["item_no"] = alt
        item.pop("_code_conflict", None)
        item.pop("_alt_code", None)


def reconcile_dual_runs(items_a: list[dict], items_b: list[dict]) -> list[dict]:
    """Two independent cheap-model readings of the same crop. A row found by both runs with
    the same handwritten value is trustworthy. A row found by only one run (a possible miss by
    the other, or a possible hallucination by the one that found it) or found by both with
    different values gets tagged for review - resolved later by premium escalation."""

    def row_key(item):
        return (
            str(item.get("item_no", "")).strip().lower(),
            str(item.get("description", "")).strip().lower(),
        )

    def fill_blank_codes(blank_side: list[dict], other_side: list[dict]) -> None:
        """One reading found the code, the other left it empty: they're the same row, so use the
        code that was read instead of leaving a codeless half-row (and its coded twin) behind."""
        coded_by_desc: dict[str, list[dict]] = {}
        for other in other_side:
            desc = str(other.get("description", "")).strip().lower()
            if desc and str(other.get("item_no", "")).strip():
                coded_by_desc.setdefault(desc, []).append(other)
        for item in blank_side:
            desc = str(item.get("description", "")).strip().lower()
            if desc and not str(item.get("item_no", "")).strip() and len(coded_by_desc.get(desc, [])) == 1:
                item["item_no"] = coded_by_desc[desc][0]["item_no"]

    fill_blank_codes(items_a, items_b)
    fill_blank_codes(items_b, items_a)

    def unify_descriptions_by_code() -> None:
        """Same printed code read by both runs but with a slightly different description ('STRW BAN'
        vs 'STRWB BAN'): that is one row, not two rows each 'found by only one reading'."""
        keys_a, keys_b = {row_key(i) for i in items_a}, {row_key(i) for i in items_b}
        lone_a: dict[str, list[dict]] = {}
        lone_b: dict[str, list[dict]] = {}
        for it in items_a:
            code = str(it.get("item_no", "")).strip().lower()
            if code and row_key(it) not in keys_b:
                lone_a.setdefault(code, []).append(it)
        for it in items_b:
            code = str(it.get("item_no", "")).strip().lower()
            if code and row_key(it) not in keys_a:
                lone_b.setdefault(code, []).append(it)
        for code, a_rows in lone_a.items():
            b_rows = lone_b.get(code, [])
            if len(a_rows) == 1 and len(b_rows) == 1:
                b_rows[0]["description"] = a_rows[0].get("description", "")

    unify_descriptions_by_code()

    def pair_by_position() -> None:
        """Both readings saw a marked row at the same spot on the page but transcribed its text
        differently (different code fragments, spelling): it is ONE physical row. Pair them by where
        they sit and merge their code/description, so it is never listed twice or called 'found by
        only one reading'. Adjacent rows do not overlap, so distinct rows are never paired."""
        keys_a, keys_b = {row_key(i) for i in items_a}, {row_key(i) for i in items_b}
        lone_a = [i for i in items_a if row_key(i) not in keys_b]
        lone_b = [i for i in items_b if row_key(i) not in keys_a]
        candidates = []
        for ia, a in enumerate(lone_a):
            ra = row_y_range(a)
            for ib, b in enumerate(lone_b):
                overlap = y_overlap(ra, row_y_range(b))
                if overlap >= POSITION_PAIR_MIN_OVERLAP:
                    candidates.append((overlap, ia, ib))
        used_a, used_b = set(), set()
        for _, ia, ib in sorted(candidates, reverse=True):
            if ia in used_a or ib in used_b:
                continue
            used_a.add(ia)
            used_b.add(ib)
            a, b = lone_a[ia], lone_b[ib]
            code_a, code_b = str(a.get("item_no", "")).strip(), str(b.get("item_no", "")).strip()
            code, conflict = pick_reading_code(code_a, code_b)
            desc_a, desc_b = str(a.get("description", "")), str(b.get("description", ""))
            desc = desc_a if (code == code_a and (code != code_b or len(desc_a) >= len(desc_b))) else desc_b
            for reading in (a, b):
                reading["item_no"], reading["description"] = code, desc
            if conflict:
                a["_code_conflict"] = f"{code_a} vs {code_b}"
                a["_alt_code"] = code_b if code == code_a else code_a

    pair_by_position()

    by_key_b = {}
    for item in items_b:
        by_key_b.setdefault(row_key(item), item)

    matched_b_keys = set()
    combined = []
    for item_a in items_a:
        key = row_key(item_a)
        item_b = by_key_b.get(key)
        if item_b is not None:
            matched_b_keys.add(key)
            val_a = str(item_a.get("handwritten_number", "")).strip().lower()
            val_b = str(item_b.get("handwritten_number", "")).strip().lower()
            item_a["_qty_readings"] = list(dict.fromkeys(
                v for v in (str(item_a.get("handwritten_number", "")).strip(), str(item_b.get("handwritten_number", "")).strip()) if v
            ))
            if val_a != val_b:
                item_a["_reconcile_flag"] = (
                    f"two independent readings disagree on the Qty ({val_a} vs {val_b})"
                )
        else:
            item_a["_reconcile_flag"] = "found by only one of two independent readings - please verify it is really marked"
            item_a["_qty_readings"] = [v for v in [str(item_a.get("handwritten_number", "")).strip()] if v]
        combined.append(item_a)

    for item_b in items_b:
        if row_key(item_b) not in matched_b_keys:
            item_b["_reconcile_flag"] = "found by only one of two independent readings - please verify it is really marked"
            item_b["_qty_readings"] = [v for v in [str(item_b.get("handwritten_number", "")).strip()] if v]
            combined.append(item_b)

    return combined


# --- spreadsheet screenshots with typed red quantities ---
# Some orders arrive as phone screenshots of the order-guide spreadsheet itself, with the quantity typed
# in bold red digits next to the item number (no handwriting at all). They are recognized automatically
# and read with one simple call - none of the handwritten-photo machinery (dual reads, premium re-check,
# rotation/deskew) has anything to resolve on clean digital text. The description is usually cut off by
# the screen edge, so the catalog does the identifying: the item number must exist in it and the visible
# start of the description must look like that item's.

LAYOUT_PROMPT = """Classify this image. It may be a whole screenshot, or only a cropped or zoomed part of one (no toolbars, no
column letters - just the grid).
Answer "spreadsheet_screenshot" if it shows a SPREADSHEET or TABLE rendered by a computer or phone app - crisp
digital text and grid lines, usually a left-most column of consecutive row numbers (like 1098, 1099, 1100) - in
which the quantities are TYPED digits, typically in a bold RED font next to the item numbers.
Answer "paper_sheet" for a photo or scan of a paper sheet, or whenever the quantities are handwritten.
Respond ONLY with JSON: {"layout": "spreadsheet_screenshot"} or {"layout": "paper_sheet"}"""

SCREENSHOT_PROMPT = """This is a screenshot of a spreadsheet app showing a product order guide. Staff typed the
ORDER QUANTITIES in BOLD RED digits (usually underlined) in one column. Each data row reads, left to right:
  1. a gray gutter with the spreadsheet's own ROW NUMBER (e.g. 1145, 1146) - this is NEVER an item number
  2. Pack (e.g. 8, 12)   3. Size (e.g. 16.00 OZ)
  4. QTY - the bold red number, blank when nothing is ordered
  5. ITEM NUMBER - 5-6 digits (sometimes starting with a letter or two such as S or ID), in the cell
     immediately to the RIGHT of the red quantity
  6. the product description, which is usually cut off by the right edge of the screen

Return one entry for every row whose QTY cell contains a red number. That includes a row at the very top or
bottom edge of the sheet area that is partly cut off, as long as its red number and its item number can still
be read - set cut_off to true for such a row. Skip a row only if its red number or its item number cannot be
read at all. Also skip: rows with an empty QTY cell; category banner rows (e.g. "*** DAIRY - YOGURT ***");
phone notifications, toolbars, column letters, and anything else that is not a data row.

For each entry return:
- item_no: the item number exactly as printed in the cell right of the red quantity (never the row-number gutter)
- qty: the red number as plain text (e.g. "2", "10")
- description: whatever part of the description is visible, exactly as printed (it may be cut off; "" if none)
- sheet_row_number: the row number in the left gutter for that same row ("" if not visible)
- row_bbox: [x0, y0, x1, y1] of the whole row as fractions of the image width/height (0 to 1)
- cut_off: true if the red number or item number is partly cut off by the screen edge, otherwise false

Respond ONLY with JSON: {"rows": [{"item_no": "", "qty": "", "description": "", "sheet_row_number": "", "row_bbox": [0, 0, 1, 0], "cut_off": false}]}"""


def red_number_boxes(image: Image.Image) -> list[tuple[float, float, float]]:
    """Every full-size bold-red number on the image as (top, bottom, horizontal centre), all as fractions of the
    image - a free, AI-independent count of how many quantities there are. "Red" is judged by proportion (green
    and blue both under about a third of the red), so JPEG-shifted reds still count while the orange toolbar
    icons (green about half of the red) do not. Bands shorter than a real digit are digits cut by the screen edge."""
    small = image.convert("RGB")
    small.thumbnail((2000, 2000))  # a full-size phone photo would otherwise cost hundreds of MB here
    pixels = np.asarray(small).astype(np.int16)
    height, width = pixels.shape[:2]
    red_channel = pixels[:, :, 0]
    red = (red_channel >= 120) & (pixels[:, :, 1] * 20 <= red_channel * 7) & (pixels[:, :, 2] * 20 <= red_channel * 7)
    has_red = red.sum(axis=1) > 2
    gap, min_height = max(2, int(height * 0.01)), int(height * 0.02)
    runs, start, last = [], None, None
    for y, hit in enumerate(has_red):
        if not hit:
            continue
        if start is None:
            start = y
        elif y - last > gap:
            runs.append((start, last))
            start = y
        last = y
    if start is not None:
        runs.append((start, last))
    boxes = []
    for top, bottom in runs:
        if bottom - top < min_height:
            continue
        columns = np.flatnonzero(red[top:bottom + 1].any(axis=0))
        boxes.append((top / height, bottom / height, float(columns.mean()) / width))
    return boxes


def red_number_bands(image: Image.Image) -> list[tuple[float, float]]:
    return [(top, bottom) for top, bottom, _ in red_number_boxes(image)]


def looks_like_typed_red_column(image: Image.Image) -> bool:
    """Typed quantities sit in one column as bold digits of one size; handwriting wanders and varies. Four or more
    red numbers that are equally tall (a digit cut by the screen edge may be an outlier) and lined up in one
    column is therefore decisive without asking any model."""
    boxes = red_number_boxes(image)
    heights = [bottom - top for top, bottom, _ in boxes]
    if len(boxes) < 4:
        return False
    core = [(h, centre) for h, (_, _, centre) in zip(heights, boxes) if h >= 0.8 * max(heights)]
    if len(core) < 4 or len(boxes) - len(core) > 2:
        return False
    median_height = sorted(h for h, _ in core)[len(core) // 2]
    median_centre = sorted(c for _, c in core)[len(core) // 2]
    return all(abs(h - median_height) <= 0.2 * median_height and abs(c - median_centre) <= 0.03 for h, c in core)


def detect_spreadsheet_screenshot(image: Image.Image) -> bool:
    """Run on every photo. A local look for bold red ink first (a screenshot of this kind always has some), so
    ordinary photos never cost an extra call; a clear typed red column then settles it locally; otherwise one
    classification call (retried once - a silent failure would send the screenshot down the handwritten
    pipeline, which reads the row-number gutter as item numbers). Any remaining failure means 'not a screenshot'."""
    try:
        if not red_number_boxes(image):
            return False
        if looks_like_typed_red_column(image):
            return True
    except Exception:
        return False
    small = image.copy()
    small.thumbnail((1600, 1600))
    for _attempt in range(2):
        try:
            response = client.chat.completions.create(
                model=CHEAP_MODEL,
                reasoning_effort="low",
                max_completion_tokens=1000,
                response_format={"type": "json_object"},
                messages=[
                    {"role": "system", "content": LAYOUT_PROMPT},
                    {"role": "user", "content": [
                        {"type": "image_url", "image_url": {"url": encode_pil_image(small), "detail": "high"}},
                    ]},
                ],
            )
            content = response.choices[0].message.content
            if content:
                return json.loads(content).get("layout") == "spreadsheet_screenshot"
        except Exception:
            continue
    return False


def call_screenshot_model(image: Image.Image, max_completion_tokens: int = 8000) -> dict:
    response = client.chat.completions.create(
        model=CHEAP_MODEL,
        reasoning_effort="low",
        max_completion_tokens=max_completion_tokens,
        response_format={"type": "json_object"},
        messages=[
            {"role": "system", "content": SCREENSHOT_PROMPT},
            {"role": "user", "content": [
                {"type": "image_url", "image_url": {"url": encode_pil_image(image), "detail": "high"}},
            ]},
        ],
    )
    choice = response.choices[0]
    if not choice.message.content:
        if choice.finish_reason == "length" and max_completion_tokens < 32000:
            return call_screenshot_model(image, max_completion_tokens * 2)
        raise RuntimeError(f"Screenshot reading model returned an empty response (finish_reason={choice.finish_reason})")
    return json.loads(choice.message.content)


def description_starts_like(visible: str, full: str) -> bool:
    """The screen cuts the description off, so only its START can be compared with the catalog's. The
    last visible word may itself be cut mid-word, which a prefix comparison of equal length tolerates."""
    v, f = normalize_catalog_text(visible), normalize_catalog_text(full)
    if not v or f.startswith(v) or v.startswith(f):
        return True
    return difflib.SequenceMatcher(None, v, f[:len(v)]).ratio() >= DESCRIPTION_SIMILARITY_THRESHOLD


def extract_from_spreadsheet_screenshot(
    file_name: str, image: Image.Image, item_catalog: dict
) -> tuple[list[dict], dict, dict]:
    parsed = call_screenshot_model(image)
    by_code = item_catalog.get("by_code", {})

    items, review_crops = [], {}
    for idx, raw in enumerate(parsed.get("rows", []) if isinstance(parsed, dict) else []):
        item_no = str(raw.get("item_no", "")).strip()
        qty = str(raw.get("qty", "")).strip()
        visible = str(raw.get("description", "")).strip()
        if not item_no and not qty:
            continue
        code = normalize_catalog_text(item_no)
        reasons = []
        description = visible
        if not item_no:
            reasons.append("item code could not be read - please enter it from the sheet")
        elif item_no == str(raw.get("sheet_row_number", "")).strip():
            reasons.append("the number read as the item code is the spreadsheet's own row number - please check the item number")
        elif by_code:
            known = by_code.get(code)
            if not known:
                reasons.append("item code not found in the catalog (may be a new item) - please verify")
            elif any(description_starts_like(visible, d) for d in catalog_descriptions(known)):
                # the sheet only shows the start of it - use the full wording of the catalog that matches
                description = next(d for d in catalog_descriptions(known) if description_starts_like(visible, d))
            else:
                reasons.append("the visible start of the description doesn't match this item code in the catalog - please verify")
        if raw.get("cut_off") is True:
            reasons.append("this row is cut off by the edge of the screenshot - please verify its quantity and item number")
        if is_suspiciously_high(qty):
            reasons.append(f"Qty is {HIGH_QTY_THRESHOLD} or higher - please verify")  # reviewed with everything else, in one step
        item = {
            "item_no": item_no, "description": description, "handwritten_number": qty,
            "brand": "", "old_item": "", "confidence": "high", "source_image": file_name,
            "needs_review": bool(reasons), "review_reason": "; ".join(reasons),
            "review_id": f"{file_name}::{idx}",
        }
        if by_code and code in by_code and not reasons:
            item["_catalog_strong"] = code
        bbox = raw.get("row_bbox")
        preview = crop_region(image, bbox)
        y_range = None
        if isinstance(bbox, (list, tuple)) and len(bbox) == 4:
            try:
                y_range = (float(bbox[1]), float(bbox[3]))
            except (TypeError, ValueError):
                pass
        context = crop_context_region(image, y_range)
        if preview is not None or context is not None:
            review_crops[item["review_id"]] = {
                "small": preview if preview is not None else context,
                "full": context if context is not None else preview,
            }
        item["_y_range"] = y_range
        items.append(item)

    # AI-independent integrity check: every full-size red number on the screenshot should belong to a row read
    bands = red_number_bands(image)
    centers = [(i["_y_range"][0] + i["_y_range"][1]) / 2 for i in items if i.get("_y_range")]
    if centers:
        # one-to-one: each row read claims the nearest red number, so a skipped row can't hide behind its neighbor
        unmatched = list(bands)
        for center in centers:
            nearest = min(unmatched, key=lambda b: abs((b[0] + b[1]) / 2 - center), default=None)
            if nearest is not None and abs((nearest[0] + nearest[1]) / 2 - center) <= 0.035:
                unmatched.remove(nearest)
    else:
        unmatched = bands[len(items):]
    if unmatched and items:
        # flag only the row(s) next to the unread red number, not the whole screenshot: the reviewer's
        # context crop of that row shows its neighbors, which is where the skipped one is
        reason = (
            "a red number next to this row wasn't matched to a row that was read - "
            "please check against the screenshot that no item was missed"
        )
        for band in unmatched:
            middle = (band[0] + band[1]) / 2
            nearest = min(
                (i for i in items if i.get("_y_range")),
                key=lambda i: abs((i["_y_range"][0] + i["_y_range"][1]) / 2 - middle),
                default=items[0],
            )
            if reason not in nearest["review_reason"]:
                nearest["review_reason"] = "; ".join(r for r in [nearest["review_reason"], reason] if r)
            nearest["needs_review"] = True
    for item in items:
        item.pop("_y_range", None)

    debug_info = {
        "file": file_name,
        "layout": "spreadsheet screenshot",
        "red_numbers_seen": len(bands),
        "items_returned": len(items),
        "flagged_for_review": sum(1 for i in items if i["needs_review"]),
        "no_escalation_needed": sum(1 for i in items if not i["needs_review"]),
        "resolved_by_premium": 0,
        "cheap_model_calls": 2,  # the layout check + the reading
        "premium_model_calls": 0,
        "disagreements_to_premium": 0,
        "disagreements_resolved": 0,
        "disagreements_unresolved": 0,
    }
    return items, debug_info, review_crops


# --- handwritten item/quantity pair lists ---
# Some orders are not a printed sheet with marks beside it but a list written entirely by hand on notepad
# paper: an item number with its quantity right beside it, in several side-by-side columns (with or without
# pen lines between them). The printed-sheet reader pairs readings by their vertical position, which merges
# entries of DIFFERENT columns that sit on the same line, so these lists get their own reader: find the
# columns, cut each one out as its own strip, read every strip three times (two cheap readings and one
# premium reading) and let the three vote. There is no printed description to check a code against, so any
# disagreement is put in front of a person instead.

PAIR_STYLE_PROMPT = """Classify this photo of an order sheet. Answer with one of:
- "handwritten_pairs": the order is written entirely BY HAND as a list of pairs - an item number written by hand
  with a handwritten quantity right beside it - usually on lined notepad paper, often in several side-by-side
  columns. There is no printed table of products.
- "printed_table": a PRINTED sheet or form with a table of printed rows (printed brand/pack/size/item
  number/description columns); any handwriting on it is only marks or quantities written beside printed rows.
- "other": anything else.
Respond ONLY with JSON: {"style": "handwritten_pairs"} or {"style": "printed_table"} or {"style": "other"}"""

PAIR_LAYOUT_PROMPT = """This is a photo of a handwritten order list on ruled notepad paper. The list is written as several side-by-side
COLUMNS of ENTRIES; each entry is an ITEM NUMBER (4-6 digits, sometimes starting with 0 or a letter such as S)
followed immediately, to its right, by a QUANTITY (1-2 digits). Pen lines may or may not separate the columns, and
a quantity is often squeezed right up against the next column's item number.

The page is usually photographed at a slant, so a column is NOT a perfect vertical stripe: its left and right edges
drift sideways as you go down the page. Describe every column of entries, left to right:
- label: the handwritten heading above that column if there is one, else ""
- top: where that column's FIRST (topmost) entry is: {"y": vertical position of the middle of that entry,
  "x": [left edge of its item number, right edge of its quantity]}
- bottom: the same for that column's LAST (bottommost) entry
All positions are fractions 0.0-1.0 of the image width (x) and height (y) as given. Ignore headings, dates, the
notepad's printed margin line and anything that is not an entry.

Respond ONLY with JSON: {"columns": [{"label": "", "top": {"y": 0.0, "x": [0.0, 0.0]}, "bottom": {"y": 0.0, "x": [0.0, 0.0]}}]}"""

PAIR_READ_PROMPT = """This image is ONE column of a handwritten order list on ruled paper, cropped from a photo. Every entry is an ITEM
NUMBER written on the left followed, immediately to its right, by a QUANTITY. The crop may also show a sliver of a
neighbouring column at its left or right edge - ignore any digits that are cut off by the edge of the crop, never
attach a neighbouring column's quantity to an item number, and ignore headings, dates and margin lines. Entries
run top to bottom, one per ruled line.

For EVERY entry in the column, from the top one to the bottom one (do not skip or merge any, do not invent any),
return:
- item_no: the digits of the item number exactly as written (it may start with 0, or with a letter such as S - keep
  it). Count the digits carefully; a number is usually 5 or 6 digits long (a few are 4).
- qty: the quantity written to the right of that item number, as plain digits (1 or 2 digits).
- confidence: "high" only if every digit is clear, otherwise "low" (smudged, written over, easy to confuse such as
  1/7, 4/9, 6/0, 5/6, 3/8, 2/7).
- altered: true if something is written over, scribbled over or crossed out; still give your best reading.
- row_bbox: [x_min, y_min, x_max, y_max] of this entry (item number and quantity together) as fractions 0.0-1.0 of
  this crop's width/height. It must tightly contain just that one entry.

Respond ONLY with JSON: {"entries": [{"item_no": "", "qty": "", "confidence": "high", "altered": false, "row_bbox": [0.0, 0.0, 1.0, 0.0]}]}"""

PAIR_STRIP_MIN_WIDTH = 700  # px; narrow strips are enlarged so the model sees each digit in detail


def _json_vision_call(model: str, system: str, image: Image.Image, effort: str, max_tokens: int, detail: str = "high") -> dict:
    """One vision call that must return a JSON object. A dense page can burn the whole token budget on
    reasoning and return nothing (finish_reason 'length'); that is retried with double the budget."""
    for _attempt in range(3):
        response = client.chat.completions.create(
            model=model,
            reasoning_effort=effort,
            max_completion_tokens=max_tokens,
            response_format={"type": "json_object"},
            messages=[
                {"role": "system", "content": system},
                {"role": "user", "content": [
                    {"type": "image_url", "image_url": {"url": encode_pil_image(image), "detail": detail}},
                ]},
            ],
        )
        choice = response.choices[0]
        if choice.message.content:
            return json.loads(choice.message.content)
        if choice.finish_reason != "length":
            break
        max_tokens *= 2
    raise RuntimeError("the reading model returned an empty response")


def detect_handwritten_pairs(image: Image.Image) -> bool:
    """One classification call per photo that is not a red-quantity screenshot. Any failure means 'no' - the
    photo then simply goes down the printed-sheet reader as it always did."""
    try:
        small = image.copy()
        small.thumbnail((1280, 1280))
        data = _json_vision_call(CHEAP_MODEL, PAIR_STYLE_PROMPT, small, "low", 1000)
        return data.get("style") == "handwritten_pairs"
    except Exception:
        return False


PAIR_LAYOUT_CALLS = 3  # the layout answer varies from call to call; the median of several is steadier than one


def find_pair_columns(image: Image.Image) -> list[dict] | None:
    """Every column of entries as a four-cornered area (the page is photographed at a slant, so a column leans):
    {"label", "top": (y, left, right), "bottom": (y, left, right)}, all fractions of the image; None when the
    answer is not plausible (the caller then falls back to the printed-sheet reader). Asked several times in
    parallel; the answers that agree on the number of columns are combined by taking the median of every
    position."""
    small = image.copy()
    small.thumbnail((1800, 1800))
    layouts = []
    with ThreadPoolExecutor(max_workers=PAIR_LAYOUT_CALLS) as executor:
        for future in [executor.submit(_pair_layout_once, small) for _ in range(PAIR_LAYOUT_CALLS)]:
            try:
                layout = future.result()
            except Exception:
                layout = None
            if layout:
                layouts.append(layout)
    if not layouts:
        return None
    counts = [len(layout) for layout in layouts]
    common = max(set(counts), key=lambda n: (counts.count(n), n))
    agreeing = [layout for layout in layouts if len(layout) == common]
    merged = []
    for position in range(common):
        group = [layout[position] for layout in agreeing]

        def median(values):
            values = sorted(values)
            return values[len(values) // 2] if len(values) % 2 else (values[len(values) // 2 - 1] + values[len(values) // 2]) / 2

        merged.append({
            "label": next((c["label"] for c in group if c["label"]), ""),
            "top": tuple(median([c["top"][i] for c in group]) for i in range(3)),
            "bottom": tuple(median([c["bottom"][i] for c in group]) for i in range(3)),
        })
    return merged


def _pair_layout_once(small: Image.Image) -> list[dict] | None:
    data = _json_vision_call(CHEAP_MODEL, PAIR_LAYOUT_PROMPT, small, "medium", 6000)
    columns = []
    try:
        for column in data["columns"]:
            ends = []
            for end in (column["top"], column["bottom"]):
                left, right = (float(v) for v in end["x"])
                ends.append((float(end["y"]), min(left, right), max(left, right)))
            (y_top, l_top, r_top), (y_bottom, l_bottom, r_bottom) = ends
            if y_bottom < y_top:
                continue
            if y_bottom - y_top < 0.02:  # a one-entry column: give it a little height to cut
                y_top, y_bottom = y_top - 0.02, y_bottom + 0.02
            if all(0.0 <= v <= 1.0 for v in (y_top, y_bottom, l_top, r_top, l_bottom, r_bottom)) \
                    and 0.04 <= r_top - l_top <= 0.7 and 0.04 <= r_bottom - l_bottom <= 0.7:
                columns.append({
                    "label": str(column.get("label") or "").strip(),
                    "top": (y_top, l_top, r_top), "bottom": (y_bottom, l_bottom, r_bottom),
                })
    except (KeyError, TypeError, ValueError):
        return None
    if not 1 <= len(columns) <= 8:
        return None
    return sorted(columns, key=lambda c: c["top"][1])


def cut_pair_strips(image: Image.Image, columns: list[dict], margin: float = 0.04, pad_y: float = 0.05, widen: dict | None = None) -> list[dict]:
    """Each column straightened into an upright rectangle (a perspective warp of its leaning area), so a
    quantity at the bottom of a slanted page is not cut off and the neighbouring column does not creep in.

    The layout answer is only approximate and its right edges tend to come out too tight, which cuts the
    QUANTITY off (the reader then "sees" the pen line beside it and reads a 1). So a strip is never narrower
    than the room up to the next column's item numbers: the right edge is pushed out to just before where the
    next column starts."""
    width, height = image.size
    strips = []

    def edge_at(column: dict, side: int, y: float) -> float:  # side 1 = left edge, 2 = right edge
        (y_t, *top_x), (y_b, *bottom_x) = column["top"], column["bottom"]
        span = max(y_b - y_t, 1e-6)
        return top_x[side - 1] + (bottom_x[side - 1] - top_x[side - 1]) * (y - y_t) / span

    for index, column in enumerate(columns):
        y_t, y_b = column["top"][0], column["bottom"][0]
        y0, y1 = max(-0.02, y_t - pad_y), min(1.02, y_b + pad_y)
        following = columns[index + 1] if index + 1 < len(columns) else None
        extra_left, extra_right = (widen or {}).get(index, (0.0, 0.0))

        def right_at(y: float) -> float:
            own = edge_at(column, 2, y)
            room = own + 0.07 if following is None else min(own + 0.09, edge_at(following, 1, y) - 0.006)
            return max(own + 0.015, room) + extra_right

        def left_at(y: float) -> float:
            return edge_at(column, 1, y) - margin - extra_left

        corners = [(left_at(y0), y0), (right_at(y0), y0), (right_at(y1), y1), (left_at(y1), y1)]
        source = np.float32([[x * width, y * height] for x, y in corners])
        out_w = max(8, int(round((np.linalg.norm(source[1] - source[0]) + np.linalg.norm(source[2] - source[3])) / 2)))
        out_h = max(8, int(round((np.linalg.norm(source[3] - source[0]) + np.linalg.norm(source[2] - source[1])) / 2)))
        scale = min(3.0, max(1.0, PAIR_STRIP_MIN_WIDTH / out_w))
        out_w, out_h = int(out_w * scale), int(out_h * scale)
        matrix = cv2.getPerspectiveTransform(source, np.float32([[0, 0], [out_w, 0], [out_w, out_h], [0, out_h]]))
        warped = cv2.warpPerspective(
            np.asarray(image.convert("RGB")), matrix, (out_w, out_h), flags=cv2.INTER_CUBIC, borderMode=cv2.BORDER_REPLICATE,
        )
        strips.append({"label": column["label"], "image": Image.fromarray(warped), "y_span": (y0, y1)})
    return strips


def _pair_entries(data: dict) -> list[dict]:
    entries = []
    for raw in data.get("entries", []) if isinstance(data, dict) else []:
        item_no = re.sub(r"[^0-9A-Za-z]", "", str(raw.get("item_no", ""))).upper()
        qty = re.sub(r"\D", "", str(raw.get("qty", "")))
        bbox = raw.get("row_bbox")
        try:
            x0, y0, x1, y1 = (float(v) for v in bbox)
        except (TypeError, ValueError):
            continue
        if not item_no and not qty:
            continue
        entries.append({
            "item": item_no, "qty": qty, "y": (y0 + y1) / 2, "bbox": [x0, min(y0, y1), x1, max(y0, y1)],
            "low": str(raw.get("confidence", "high")).lower() != "high", "altered": bool(raw.get("altered", False)),
        })
    return sorted(entries, key=lambda e: e["y"])


def _align_pair_readings(base: list[dict], other: list[dict], tolerance: float) -> list[tuple[int | None, int | None]]:
    """Global alignment of two readings of the same column: pairs of (index in base, index in other); None on
    one side means that reading has no counterpart for the entry."""
    import difflib

    def similarity(a: dict, b: dict) -> float:
        text = difflib.SequenceMatcher(None, a["item"], b["item"]).ratio()
        return 0.8 * text + 0.2 * (a["qty"] == b["qty"]) - 0.5 * min(1.0, abs(a["y"] - b["y"]) / (4 * tolerance))

    gap = -0.35
    rows, cols = len(base), len(other)
    score = [[0.0] * (cols + 1) for _ in range(rows + 1)]
    for i in range(1, rows + 1):
        score[i][0] = i * gap
    for j in range(1, cols + 1):
        score[0][j] = j * gap
    for i in range(1, rows + 1):
        for j in range(1, cols + 1):
            score[i][j] = max(
                score[i - 1][j - 1] + similarity(base[i - 1], other[j - 1]),
                score[i - 1][j] + gap,
                score[i][j - 1] + gap,
            )
    pairs, i, j = [], rows, cols
    while i > 0 or j > 0:
        if i > 0 and j > 0 and abs(score[i][j] - (score[i - 1][j - 1] + similarity(base[i - 1], other[j - 1]))) < 1e-9:
            pairs.append((i - 1, j - 1)); i -= 1; j -= 1
        elif i > 0 and abs(score[i][j] - (score[i - 1][j] + gap)) < 1e-9:
            pairs.append((i - 1, None)); i -= 1
        else:
            pairs.append((None, j - 1)); j -= 1
    pairs.reverse()
    # a pairing that is really two unrelated entries is not a pairing
    result = []
    for base_index, other_index in pairs:
        if base_index is not None and other_index is not None and similarity(base[base_index], other[other_index]) < 0.0:
            result += [(base_index, None), (None, other_index)]
        else:
            result.append((base_index, other_index))
    return result


def vote_pair_entries(readings: dict[str, list[dict]]) -> list[dict]:
    """Lines up the readings of one column (a, b, p: two cheap, one premium) by vertical position and decides
    each entry. The majority value is kept, but ANY dissent - or an entry not seen by every reading - is a
    reason for a person to look, because the readings of one model share their mistakes: two cheap readings can
    agree on a wrong digit that the premium reading does not make."""
    sources = [name for name, entries in readings.items() if entries is not None]
    reference = max((readings[name] for name in sources), key=len, default=[])
    gaps = sorted(b["y"] - a["y"] for a, b in zip(reference, reference[1:]) if b["y"] > a["y"])
    pitch = gaps[len(gaps) // 2] if gaps else 0.05
    tolerance = max(0.012, 0.5 * pitch)

    # The readings are lined up with the premium one (or, without it, the longest) entry by entry. The models'
    # own vertical estimates drift apart near the bottom of a tall column, so position alone is not trusted:
    # the alignment is a sequence alignment that prefers pairing entries that look alike (same digits) and
    # lets a reading skip an entry it missed.
    base_name = "p" if "p" in sources else max(sources, key=lambda n: len(readings[n]), default=None)
    clusters: list[dict] = []
    if base_name is not None:
        base = readings[base_name]
        clusters = [{"y": e["y"], "by": {base_name: e}} for e in base]
        for name in sources:
            if name == base_name:
                continue
            for base_index, other_index in _align_pair_readings(base, readings[name], tolerance):
                if base_index is None:
                    clusters.append({"y": readings[name][other_index]["y"], "by": {name: readings[name][other_index]}})
                elif other_index is not None:
                    clusters[base_index]["by"][name] = readings[name][other_index]
        clusters.sort(key=lambda c: c["y"])

    def decide(values: list[str], order: list[str]) -> str:
        counts = {v: values.count(v) for v in values}
        best = max(counts.values())
        winners = list(dict.fromkeys(v for v in values if counts[v] == best))
        return winners[0] if len(winners) == 1 else values[order.index("p")] if "p" in order else values[0]

    rows = []
    for cluster in sorted(clusters, key=lambda c: c["y"]):
        by = cluster["by"]
        order = [n for n in ("a", "b", "p") if n in by]
        items = [by[n]["item"] for n in order]
        qtys = [by[n]["qty"] for n in order]
        reasons = []
        if len(order) < len(sources):
            reasons.append(f"only {len(order)} of {len(sources)} readings found this entry - please check the photo")
        if len(set(items)) > 1:
            reasons.append(f"the readings disagree on the item number ({' / '.join(i or '?' for i in items)}) - please check the photo")
        if len(set(qtys)) > 1:
            reasons.append(f"the readings disagree on the Qty ({' / '.join(q or '?' for q in qtys)}) - please check the photo")
        # one unsure reading is common and, when all the readings agree, harmless noise; two or more is not
        if sum(by[n]["low"] for n in order) >= 2:
            reasons.append("the reader was not sure of every digit - please check the photo")
        if sum(by[n]["altered"] for n in order) >= 2:
            reasons.append("written over or crossed out - please check the photo")
        boxes = [by[n]["bbox"] for n in order]
        rows.append({
            "item": decide(items, order), "qty": decide(qtys, order), "reasons": reasons, "readings": by,
            "bbox": [sum(b[i] for b in boxes) / len(boxes) for i in range(4)],
        })
    return rows


def extract_from_handwritten_pairs(file_name: str, image: Image.Image, orientation_info: dict, item_catalog: dict | None = None) -> tuple[list[dict], dict, dict] | None:
    columns = find_pair_columns(image)
    if columns is None:
        return None
    strips = cut_pair_strips(image, columns)

    readers = (("a", CHEAP_MODEL, "medium"), ("b", CHEAP_MODEL, "medium"), ("p", PREMIUM_MODEL, "high"))
    results: dict[tuple[int, str], list[dict] | None] = {}
    extra_calls = {"cheap": 0, "premium": 0}

    def read_strips(which: list[int]) -> None:
        with ThreadPoolExecutor(max_workers=min(8, len(which) * len(readers))) as executor:
            futures = {
                executor.submit(_json_vision_call, model, PAIR_READ_PROMPT, strips[k]["image"], effort, 16000): (k, name)
                for k in which for name, model, effort in readers
            }
            for future, key in futures.items():
                try:
                    results[key] = _pair_entries(future.result())
                except Exception:
                    results[key] = None  # that reading failed; the others still vote

    read_strips(list(range(len(strips))))

    # Is the cut too tight? Entries whose box runs right up to the edge of the strip mean the quantity (or the
    # start of the code) was cut off - the reader then takes the pen line beside it for a "1". Such a strip is
    # widened on that side, cut again and read again (once).
    widen: dict[int, tuple[float, float]] = {}
    for k in range(len(strips)):
        boxes = [e["bbox"] for name in ("a", "b") for e in (results.get((k, name)) or [])]
        if len(boxes) >= 4:
            at_right = sum(1 for b in boxes if b[2] >= 0.96) / len(boxes)
            at_left = sum(1 for b in boxes if b[0] <= 0.03) / len(boxes)
            if at_right >= 0.35 or at_left >= 0.35:
                widen[k] = (0.04 if at_left >= 0.35 else 0.0, 0.05 if at_right >= 0.35 else 0.0)
    if widen:
        recut = cut_pair_strips(image, columns, widen=widen)
        for k in widen:
            strips[k] = recut[k]
        read_strips(list(widen))
        extra_calls = {"cheap": 2 * len(widen), "premium": len(widen)}
    if all(entries is None for entries in results.values()):
        return None

    items, review_crops = [], {}
    disagreements = resolved = 0
    page_w, page_h = image.size
    for k, strip in enumerate(strips):
        readings = {name: results[(k, name)] for name, _model, _effort in readers if results[(k, name)] is not None}
        label = strip["label"] or f"column {k + 1}"
        for row in vote_pair_entries(readings):
            qty_reasons = list(row["reasons"])
            if not row["item"]:
                qty_reasons.append("item code could not be read - please enter it from the sheet")
            if not row["qty"]:
                qty_reasons.append("no quantity was read for this entry - please check the photo")
            if is_suspiciously_high(row["qty"]):
                qty_reasons.append(f"Qty is {HIGH_QTY_THRESHOLD} or higher - please verify")
            if reads_as_seven(row["qty"]):
                qty_reasons.append("Qty read as 7 - easily confused with 1, please verify")

            cheap = [row["readings"][n] for n in ("a", "b") if n in row["readings"]]
            if len(cheap) < 2 or (cheap[0]["item"], cheap[0]["qty"]) != (cheap[1]["item"], cheap[1]["qty"]):
                disagreements += 1
                premium = row["readings"].get("p")
                if premium and any((c["item"], c["qty"]) == (premium["item"], premium["qty"]) for c in cheap):
                    resolved += 1

            idx = len(items)
            review_id = f"{file_name}::{idx}"
            # nothing printed on these sheets to check a code against, so a code is never flagged for being
            # absent from the catalogs (many of these lists use another company's numbers); when it IS there
            # its description is simply filled in
            known = (item_catalog or {}).get("by_code", {}).get(normalize_catalog_text(row["item"]))
            item = {
                "item_no": row["item"], "description": known["description"] if known else "", "handwritten_number": row["qty"],
                "_no_printed_description": True,
                "brand": (known or {}).get("brand", "") or "", "old_item": "", "confidence": "low" if qty_reasons else "high",
                "source_image": f"{file_name} - {label}", "needs_review": bool(qty_reasons),
                "review_reason": "; ".join(qty_reasons), "review_id": review_id,
            }
            items.append(item)

            strip_image = strip["image"]
            y_top, y_bottom = strip["y_span"]
            # the whole width of the strip, so the quantity beside the code is always in the picture
            preview = crop_region(strip_image, [0.0, row["bbox"][1], 1.0, row["bbox"][3]], pad_frac=0.3, pad_abs=0.006)
            page_y = (y_top + row["bbox"][1] * (y_bottom - y_top), y_top + row["bbox"][3] * (y_bottom - y_top))
            context = crop_context_region(image, page_y, min_pad_frac=0.04)
            if preview is not None or context is not None:
                review_crops[review_id] = {
                    "small": preview if preview is not None else context,
                    "full": context if context is not None else preview,
                }

    if not items:
        return None
    debug_info = {
        "file": file_name,
        "layout": "handwritten pairs",
        "deskew": orientation_info.get("deskew", ""),
        "rotation_applied_degrees": orientation_info.get("rotation_applied_degrees", 0),
        "columns_found": len(strips),
        "items_returned": len(items),
        "flagged_for_review": sum(1 for i in items if i["needs_review"]),
        "no_escalation_needed": sum(1 for i in items if not i["needs_review"]),
        "resolved_by_premium": 0,
        "cheap_model_calls": orientation_info.get("rotation_checks", 1) + 1 + PAIR_LAYOUT_CALLS + 2 * len(strips) + extra_calls["cheap"],
        "premium_model_calls": len(strips) + extra_calls["premium"],
        "disagreements_to_premium": disagreements,
        "disagreements_resolved": resolved,
        "disagreements_unresolved": disagreements - resolved,
    }
    return items, debug_info, review_crops


def extract_from_image(
    file_name: str,
    file_bytes: bytes,
    item_memory: dict | None = None,
    item_catalog: dict | None = None,
    learned_associations: dict | None = None,
) -> tuple[list[dict], dict, dict]:
    if item_memory is None:
        item_memory = load_item_memory()
    if item_catalog is None:
        item_catalog = load_item_catalog()
    if learned_associations is None:
        learned_associations = load_learned_associations()
    image = Image.open(io.BytesIO(file_bytes)).convert("RGB")
    if detect_spreadsheet_screenshot(image):
        return extract_from_spreadsheet_screenshot(file_name, image, item_catalog)
    image, orientation_info = fix_orientation(image)
    if detect_handwritten_pairs(image):
        try:
            pair_result = extract_from_handwritten_pairs(file_name, image, orientation_info, item_catalog)
        except Exception:
            pair_result = None
        if pair_result is not None:
            return pair_result
    orientation_info["rotation_checks"] = orientation_info.get("rotation_checks", 1) + 1  # the style check above
    crops = split_top_bottom(image)

    image_height = image.size[1]
    crop_sides = ["top", "bottom"]

    raw_items = []
    rows_seen_total = 0
    with ThreadPoolExecutor(max_workers=len(crops) * 2) as executor:
        futures = {
            executor.submit(call_vision_model, crop_img): (crop_idx, run)
            for crop_idx, (crop_img, _y_offset) in enumerate(crops)
            for run in ("a", "b")
        }
        results: dict[int, dict] = {}
        for future in as_completed(futures):
            crop_idx, run = futures[future]
            results.setdefault(crop_idx, {})[run] = future.result()

    cheap_model_calls = orientation_info.get("rotation_checks", 1) + sum(
        r.get("_api_calls", 1) for per_crop in results.values() for r in per_crop.values()
    )

    for crop_idx, (crop_img, y_offset) in enumerate(crops):
        parsed_a = results[crop_idx]["a"]
        parsed_b = results[crop_idx]["b"]
        items_a = parsed_a.get("items", [])
        items_b = parsed_b.get("items", [])
        crop_height = crop_img.size[1]
        for item in items_a + items_b:
            item["_crop_image"] = crop_img
            item["_crop_side"] = crop_sides[crop_idx]
            bbox = item.get("row_bbox")
            if isinstance(bbox, (list, tuple)) and len(bbox) == 4:
                try:
                    y0, y1 = float(bbox[1]), float(bbox[3])
                    item["_abs_bbox"] = (
                        (y_offset + y0 * crop_height) / image_height,
                        (y_offset + y1 * crop_height) / image_height,
                    )
                    item["_edge_distance"] = min(y0, 1.0 - y1)
                except (TypeError, ValueError, IndexError):
                    pass
        raw_items.extend(reconcile_dual_runs(items_a, items_b))
        rows_seen_total += max(parsed_a.get("total_rows_on_page", 0) or 0, parsed_b.get("total_rows_on_page", 0) or 0)

    def flag_review(items_list):
        conflicting = find_conflicting_keys(items_list)
        for item in items_list:
            row_key = (
                str(item.get("item_no", "")).strip().lower(),
                str(item.get("description", "")).strip().lower(),
            )
            reasons = []
            settle_code_conflict(item, item_catalog)
            if item.get("_code_conflict"):
                reasons.append(f"two independent readings disagree on the item code ({item['_code_conflict']})")
            if not str(item.get("item_no", "")).strip():
                # the code is the primary field - a row without one must never pass silently
                reasons.append("item code could not be read - please enter it from the sheet")
            if str(item.get("confidence", "high")).lower() != "high":
                suffix = " (even after premium re-check)" if item.get("escalated") else ""
                reasons.append(f"model was not confident in this reading{suffix}")
            if item.get("appears_altered"):
                reasons.append("mark appears crossed out / scratched / voided - please verify it wasn't cancelled")
            if row_key in conflicting:
                reasons.append("same row read differently across overlapping crops - please verify")
            if is_suspiciously_high(item.get("handwritten_number")):
                reasons.append(f"Qty is {HIGH_QTY_THRESHOLD} or higher - please verify")
            if item.get("_premium_mismatch"):
                reasons.append(
                    f"the premium re-check read {item['_premium_mismatch']}, which the first readings "
                    f"({', '.join(item.get('_qty_readings', []))}) did not - it may be another row's mark, please check the photo"
                )
            if reads_as_seven(item.get("handwritten_number")):
                reasons.append("Qty read as 7 - easily confused with 1, please verify")
            catalog_reason = resolve_against_catalog(item, item_catalog, learned_associations)
            if catalog_reason:
                reasons.append(catalog_reason)
            strong_code = normalize_catalog_text(item.get("item_no"))
            if not catalog_reason and strong_code and strong_code in item_catalog.get("by_code", {}):
                item["_catalog_strong"] = strong_code  # a real catalog item whose description checked out
            else:
                item.pop("_catalog_strong", None)
            if item.get("_reconcile_flag"):
                # this flag type questions whether a mark is real at all - the one kind of
                # uncertainty it's safe to auto-resolve from history (see is_known_artifact)
                if is_known_artifact(item.get("item_no", ""), item_memory):
                    item["_drop"] = True
                    item["_auto_suppressed"] = True
                else:
                    reasons.append(item["_reconcile_flag"])
            item["needs_review"] = bool(reasons)
            item["review_reason"] = "; ".join(reasons)

    items = dedupe_items(raw_items)
    items = merge_overlap_duplicates(items)
    flag_review(items)

    escalated_count = 0
    premium_model_calls = 0
    disagreements_to_premium = disagreements_resolved = 0
    for item in items:
        if item["needs_review"]:
            escalate_uncertain_item(item)
            if item.get("_premium_called"):
                premium_model_calls += 1
                if item.get("_premium_disagreement"):
                    disagreements_to_premium += 1
                    if item.get("_premium_outcome") == "resolved":
                        disagreements_resolved += 1
            if item.get("escalated"):
                escalated_count += 1

    auto_suppressed_count = sum(1 for item in items if item.get("_auto_suppressed"))
    dropped_count = sum(1 for item in items if item.get("_drop") and not item.get("_auto_suppressed"))
    items = [item for item in items if not item.get("_drop")]

    # cheap-model uncertainty may have been resolved by escalation (e.g. two overlap-crop
    # reads that disagreed now agree) - re-dedupe and re-flag with the corrected values
    items = dedupe_items(items)
    flag_review(items)

    # precise counts for the usage report - computed here, before "escalated" gets stripped below
    no_escalation_needed = sum(1 for item in items if not item.get("escalated") and not item["needs_review"])
    resolved_by_premium = sum(1 for item in items if item.get("escalated") and not item["needs_review"])

    review_crops = {}
    for idx, item in enumerate(items):
        item["source_image"] = file_name
        review_id = f"{file_name}::{idx}"
        item["review_id"] = review_id
        # every row gets its review images, not just the rows flagged so far: the order-wide duplicate
        # check runs after all photos are read and can flag a row that looked fine here - it must not
        # reach the reviewer with "(no preview available)". The job worker deletes the unneeded ones.
        if True:
            crop_img = item.get("_crop_image")
            preview = crop_region(crop_img, item.get("row_bbox")) if crop_img is not None else None
            # cropped from the FULL original photo using the row's actual known position, not
            # from whichever top/bottom half it was detected in - so it can't get cut off at a
            # crop seam the way re-showing the source half could
            context = crop_context_region(image, item.get("_abs_bbox"))
            if preview is not None or context is not None or crop_img is not None:
                review_crops[review_id] = {
                    "small": preview if preview is not None else (context or crop_img),
                    "full": context if context is not None else crop_img,
                }
        item.pop("_crop_image", None)
        item.pop("row_bbox", None)
        item.pop("escalated", None)
        item.pop("_reconcile_flag", None)
        item.pop("_code_conflict", None)
        item.pop("_alt_code", None)
        item.pop("_qty_readings", None)
        item.pop("_premium_mismatch", None)
        item.pop("_premium_disagreement", None)
        item.pop("_premium_outcome", None)
        item.pop("_drop", None)
        item.pop("_crop_side", None)
        item.pop("_abs_bbox", None)
        item.pop("_edge_distance", None)
        item.pop("_auto_suppressed", None)

    debug_info = {
        "file": file_name,
        "layout": "handwritten photo",
        "deskew": orientation_info["deskew"],
        "rotation_applied_degrees": orientation_info["rotation_applied_degrees"],
        "rows_seen_across_crops": rows_seen_total,
        "escalated_to_premium": escalated_count,
        "dropped_as_false_detection": dropped_count,
        "auto_suppressed_known_artifact": auto_suppressed_count,
        "no_escalation_needed": no_escalation_needed,
        "resolved_by_premium": resolved_by_premium,
        "items_before_dedupe": len(raw_items),
        "items_returned": len(items),
        "flagged_for_review": sum(1 for item in items if item["needs_review"]),
        "cheap_model_calls": cheap_model_calls,
        "premium_model_calls": premium_model_calls,
        "disagreements_to_premium": disagreements_to_premium,
        "disagreements_resolved": disagreements_resolved,
        "disagreements_unresolved": disagreements_to_premium - disagreements_resolved,
    }
    return items, debug_info, review_crops


# --- shared review-UI helpers (used by both the manual-upload flow and the Review Queue) ---


def review_edit(review_id: str) -> tuple[bool, str | None, str | None]:
    """(ignored, handwritten value, item #) the user chose for a flagged row. Once the review is
    committed the values are frozen in session state: Streamlit drops a widget's state on the first
    run that doesn't draw it, so reading the widget keys later would silently revert every edit."""
    frozen = st.session_state.get("review_overrides")
    if frozen is not None:
        entry = frozen.get(review_id, {})
        return bool(entry.get("ignore")), entry.get("hw"), entry.get("item_no")
    return (
        bool(st.session_state.get(f"ignore_{review_id}")),
        st.session_state.get(f"hw_{review_id}"),
        st.session_state.get(f"itemno_{review_id}"),
    )


def collect_review_draft(flagged: list[dict]) -> dict:
    draft = {}
    for item in flagged:
        rid = item.get("review_id")
        if not rid:
            continue
        ignore, hw, item_no = review_edit(rid)
        entry = {"ignore": ignore}
        if hw is not None:
            entry["hw"] = hw
        if item_no is not None:
            entry["item_no"] = item_no
        draft[rid] = entry
    return draft


def review_draft_path(job_id: str) -> Path:
    return job_dir_for(job_id) / "review_draft.json"


def save_review_draft(job_id: str | None, draft: dict) -> None:
    """Review edits live in the browser session, which a server restart or a dropped connection
    wipes - so they're mirrored to the job's folder and restored when the order is reopened."""
    if not job_id or not job_dir_for(job_id).exists():
        return
    payload = json.dumps(draft, sort_keys=True)
    if st.session_state.get("_draft_saved") == (job_id, payload):
        return
    try:
        review_draft_path(job_id).write_text(payload)
        st.session_state["_draft_saved"] = (job_id, payload)
    except OSError:
        pass


def load_review_draft(job_id: str) -> dict:
    try:
        return json.loads(review_draft_path(job_id).read_text())
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        return {}


def shown_code(item: dict) -> str:
    """The code exactly as it is printed on the sheet, which is what a human reviewer can check
    against the photo: the UPC when the row was identified by one, else the item number. (Behind
    the scenes item_no already holds the catalog item number for a UPC row.)"""
    return str(item.get("UPC") or item.get("item_no", ""))


@st.cache_resource
def _catalog_and_learned(catalog_signature: tuple, learned_mtime: float):
    return load_item_catalog(), load_learned_associations()


def cached_catalog_and_learned():
    """The catalogs take seconds to load; the review screen re-checks on every edit, so reuse them until
    a catalog file or the learned file actually changes."""
    learned_mtime = LEARNED_ASSOCIATIONS_PATH.stat().st_mtime if LEARNED_ASSOCIATIONS_PATH.exists() else 0.0
    return _catalog_and_learned(catalogs_signature(), learned_mtime)


_CATALOG_MARKERS = ("_catalog_new_item", "_catalog_desc_mismatch", "_catalog_corrected_from", "_catalog_resolved", "_catalog_strong")
_CATALOG_REASON_PARTS = (
    "item code not found in the catalog",
    "item code's description doesn't match the catalog",
    "item code could not be read",
    "two independent readings disagree on the item code",
    "is shared by rows with different descriptions",
)


def reresolve_reviewed_code(item: dict, edited: str) -> tuple[dict, str]:
    """The human typed a different code in review: treat it as the code read from the sheet and run
    it through the same catalog check as any freshly read code. Returns (updated row, catalog reason
    or ''). A code that turns out to be in the catalog was just a misread; one that isn't is flagged
    as a possible new item for the existing new-item learning."""
    fixed = {k: v for k, v in item.items() if k not in _CATALOG_MARKERS and k != "UPC"}
    fixed["item_no"] = edited
    catalog, learned = cached_catalog_and_learned()
    if item.get("_no_printed_description"):
        # a handwritten pair list has no description to compare with: the only question is whether the code
        # the person typed is in the catalogs, and if it is, its description is simply shown
        known = catalog.get("by_code", {}).get(normalize_catalog_text(edited))
        fixed["description"] = known["description"] if known else ""
        fixed["brand"] = (known or {}).get("brand", "") or ""
        return fixed, ""
    reason = resolve_against_catalog(fixed, catalog, learned)
    if not fixed.get("UPC"):
        fixed.pop("UPC", None)
    return fixed, reason


def strip_catalog_reasons(reason_text: str) -> str:
    """The original catalog complaints were about the code as first read; once the human has typed a
    different code they no longer apply (the re-check below replaces them)."""
    parts = [p for p in (reason_text or "").split("; ") if p and not any(p.startswith(c) or c in p for c in _CATALOG_REASON_PARTS)]
    return "; ".join(parts)


def render_review_row(item: dict, review_id: str, crop_img, full_img=None) -> None:
    saved = st.session_state.get("review_draft", {}).get(review_id, {})
    if crop_img is not None:
        st.image(crop_img, use_container_width=True)
    else:
        st.caption(t("no_preview"))

    if full_img is not None:
        with st.expander(t("cant_find", item=shown_code(item))):
            st.image(full_img, use_container_width=True)

    # the code box as of this run (Streamlit has already applied any edit + Enter before rerunning)
    edited_code = str(st.session_state.get(f"itemno_{review_id}", saved.get("item_no", shown_code(item)))).strip()
    code_changed = bool(edited_code) and edited_code != shown_code(item).strip()
    recheck = None
    if code_changed:
        catalog, _ = cached_catalog_and_learned()
        if catalog.get("by_code"):
            fixed, reason = reresolve_reviewed_code(item, edited_code)
            entry = catalog["by_code"].get(normalize_catalog_text(fixed.get("item_no")), {})
            recheck = (fixed, reason, entry)

    cols = st.columns([1.6, 1, 1, 1])
    with cols[0]:
        shown_description = recheck[0].get("description", "") if recheck and item.get("_no_printed_description") else item.get("description", "")
        st.markdown(f"**{item.get('source_image', '')}**  \n{shown_description}")
        st.caption(translate_reason(strip_catalog_reasons(item.get("review_reason", "")) if code_changed else item.get("review_reason", "")))
        if recheck:
            fixed, reason, entry = recheck
            if not reason and item.get("_no_printed_description") and not entry:
                st.info(t("recheck_not_in_catalog", code=edited_code))
            elif not reason and item.get("_no_printed_description"):
                st.success(t("recheck_in_catalog", code=edited_code, desc=entry.get("description", "")))
            elif not reason:
                st.success(t("recheck_ok", code=edited_code, item=fixed.get("item_no"), desc=entry.get("description", "")))
            elif fixed.get("_catalog_new_item"):
                st.info(t("recheck_new", code=edited_code))
            else:
                st.warning(t("recheck_mismatch", code=edited_code, item=fixed.get("item_no"), desc=entry.get("description", "")))
        elif item.get("UPC") and item.get("item_no") and item.get("UPC") != item.get("item_no"):
            st.caption(t("catalog_item_for_upc", code=item.get("item_no")))
    with cols[1]:
        st.text_input(
            t("item_num"),
            value=str(saved.get("item_no", shown_code(item))),
            key=f"itemno_{review_id}",
        )
    with cols[2]:
        st.text_input(
            t("hw_value"),
            value=str(saved.get("hw", item.get("handwritten_number", ""))),
            key=f"hw_{review_id}",
        )
    with cols[3]:
        st.checkbox(t("ignore_row"), value=bool(saved.get("ignore", False)), key=f"ignore_{review_id}")
    st.divider()


def apply_review_overrides(items: list[dict]) -> list[dict]:
    resolved = []
    for item in items:
        review_id = item.get("review_id")
        if item.get("needs_review") and review_id:
            ignored, edited_value, edited_item_no = review_edit(review_id)
            if ignored:
                continue
            overrides = {}
            if edited_value is not None:
                overrides["handwritten_number"] = edited_value
            recoded = None
            if edited_item_no is not None and str(edited_item_no).strip() and str(edited_item_no).strip() != shown_code(item).strip():
                recoded, new_reason = reresolve_reviewed_code(item, str(edited_item_no).strip())
                # the exported reason should describe the code that was kept, not the misread one
                kept_reasons = [r for r in (strip_catalog_reasons(item.get("review_reason", "")), new_reason) if r]
                recoded["review_reason"] = "; ".join(kept_reasons)
            if recoded is not None:
                item = {**recoded, **overrides}
            elif overrides:
                item = {**item, **overrides}
        resolved.append(item)
    return resolved


def find_high_value_items(items: list[dict]) -> list[dict]:
    return [item for item in items if is_suspiciously_high(item.get("handwritten_number"))]


def render_qty_confirmation_gate(high_items: list[dict], key_prefix: str, persist: bool = False, crop_for=None) -> bool:
    """Safety net for a suspiciously high quantity that was NOT already put in front of the reviewer. High
    quantities are now flagged during extraction and checked in the one review step together with every
    other issue, so this only triggers for a row the review never showed.
    Renders a red confirm-or-correct gate for those specific rows, mutating them in place so a
    correction here is reflected in what gets committed. Returns True once the user clicks through.

    persist=True remembers the confirmation across reruns. A bare st.button is only True during
    the single run in which it was clicked, so without this ANY later interaction (a download,
    closing the order, editing the table, switching language) would re-hide the results and put
    the gate back. The quantity inputs stay rendered (folded into an expander once confirmed) so
    a correction keeps applying on every rerun instead of silently reverting.

    crop_for(item) -> the row's photo (or None), shown above each quantity so it can be checked against the sheet."""
    confirmed_key = f"{key_prefix}_qty_confirmed"
    confirmed = persist and st.session_state.get(confirmed_key, False)
    if confirmed:
        st.success(t("qty_confirmed", n=len(high_items), threshold=HIGH_QTY_THRESHOLD))
        holder = st.expander(t("qty_edit"))
    else:
        st.markdown(
            '<div style="background-color:#f8d7da;color:#842029;padding:10px 16px;border-radius:6px;'
            f'font-weight:600;margin-bottom:8px;">{t("qty_gate", n=len(high_items), threshold=HIGH_QTY_THRESHOLD)}</div>',
            unsafe_allow_html=True,
        )
        holder = st.container()
    with holder:
        for idx, item in enumerate(high_items):
            photo = crop_for(item) if crop_for else None
            if photo is not None:
                st.image(photo, use_container_width=True)  # the row as it appears on the sheet, right where it is confirmed
            cols = st.columns([2, 1])
            with cols[0]:
                st.markdown(f"**{item.get('item_no', '')}** — {item.get('description', '')}")
            with cols[1]:
                item["handwritten_number"] = st.text_input(
                    t("quantity"),
                    value=str(item.get("handwritten_number", "")),
                    key=f"{key_prefix}_qty_{idx}",
                )
    if confirmed:
        return True
    clicked = st.button(t("confirm_qty"), key=f"{key_prefix}_confirm_qty")
    if clicked and persist:
        st.session_state[confirmed_key] = True
        st.rerun()  # redraw straight into the confirmed state instead of leaving the red prompt up
    return clicked


# --- learned item memory (persists across runs; scoped to "is this even a real mark",
# never to a specific handwritten value - values are quantities and legitimately change
# order to order, so trusting history there could reinforce a wrong reading) ---

ITEM_MEMORY_PATH = DATA_DIR / "item_memory.json"
ARTIFACT_CONFIRMATION_THRESHOLD = 3


def load_item_memory() -> dict:
    try:
        return json.loads(ITEM_MEMORY_PATH.read_text())
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        return {}


def save_item_memory(memory: dict) -> None:
    try:
        ITEM_MEMORY_PATH.parent.mkdir(parents=True, exist_ok=True)
        ITEM_MEMORY_PATH.write_text(json.dumps(memory, indent=2))
    except OSError:
        pass


def is_known_artifact(item_no: str, memory: dict, threshold: int = ARTIFACT_CONFIRMATION_THRESHOLD) -> bool:
    key = str(item_no).strip().lower()
    if not key:
        return False
    return memory.get(key, {}).get("artifact_confirmations", 0) >= threshold


def record_review_outcomes(flagged_items: list[dict]) -> None:
    """Call once at commit time. A row the user checked 'Ignore' is evidence the mark at that
    item code isn't real; a row they kept (edited or not) is evidence it is - which resets any
    prior artifact streak, since that proves the item CAN carry a genuine mark."""
    memory = load_item_memory()
    changed = False
    for item in flagged_items:
        item_no = str(item.get("item_no", "")).strip().lower()
        review_id = item.get("review_id")
        if not item_no or not review_id:
            continue
        entry = memory.setdefault(item_no, {"artifact_confirmations": 0})
        if review_edit(review_id)[0]:
            entry["artifact_confirmations"] = entry.get("artifact_confirmations", 0) + 1
        else:
            entry["artifact_confirmations"] = 0
        changed = True
    if changed:
        save_item_memory(memory)


def tally_human_agreement(flagged_items: list[dict]) -> tuple[int, int]:
    """Call at commit time, on the items that were actually shown to the human for review.
    'Agreed' = committed with no edit and not ignored (the app's guess stood as-is).
    'Disagreed' = the human corrected the value/item#, or marked it ignore."""
    agreed = disagreed = 0
    for item in flagged_items:
        review_id = item.get("review_id")
        if not review_id:
            continue
        ignored, edited_hw, edited_item_no = review_edit(review_id)
        if ignored:
            disagreed += 1
            continue
        changed_hw = edited_hw is not None and str(edited_hw) != str(item.get("handwritten_number", ""))
        changed_item_no = edited_item_no is not None and str(edited_item_no).strip() != shown_code(item).strip()
        if changed_hw or changed_item_no:
            disagreed += 1
        else:
            agreed += 1
    return agreed, disagreed


# --- item catalog cross-check (a master Item Number/Brand/Description reference the user
# uploads) - catches printed-code misreads by checking a row's item_no against what that
# code's description has always been, and auto-corrects only the narrow, high-confidence
# cases: a single confusable-digit swap or a stray/missing 0 or 1, with an exact description
# match, or (regardless of digit-diff size) an exact match on BOTH description and a
# separately-learned old_item pairing. Anything less certain is a flag, never a guess. ---

ITEM_CATALOG_PATH = DATA_DIR / "item_catalog.xlsx"
ITEM_CATALOG_META_PATH = DATA_DIR / "item_catalog_meta.json"  # legacy single-catalog layout, migrated by migrate_legacy_catalog
CATALOGS_DIR = DATA_DIR / "catalogs"  # one flat sheet + one meta file per active catalog
CATALOG_STALE_DAYS = 10
NO_CATALOG_LABEL = "No Catalog"
CATALOG_COLUMNS = ["Tab", "Category", "Brand", "Pack", "Size", "Item Number", "Item Description", "UPC", "Case UPC"]
LEARNED_ASSOCIATIONS_PATH = DATA_DIR / "learned_item_associations.json"
CUSTOM_CUSTOMERS_PATH = DATA_DIR / "learned_pdf_customers.json"
NEW_ITEM_CONFIRMATION_THRESHOLD = 2
OLD_ITEM_CONFIRMATION_THRESHOLD = 2
DESCRIPTION_ALIAS_CONFIRMATION_THRESHOLD = 2  # times a human must keep a wording difference before it stops being flagged
DESCRIPTION_SIMILARITY_THRESHOLD = 0.75  # sheet vs catalog description, for a row whose code is already pinned down
ALIAS_SIMILARITY_THRESHOLD = 0.85  # a new wording this close to one a human already approved is accepted too

# digit pairs a human (or a blurry scan) commonly confuses for one another
CONFUSABLE_DIGIT_PAIRS = {frozenset(p) for p in [("1", "7"), ("6", "0"), ("3", "8"), ("5", "6"), ("4", "9")]}
# digits known to occasionally get spuriously duplicated or dropped in a printed code
INSERTABLE_DIGITS = {"0", "1"}


def normalize_catalog_text(value) -> str:
    # the catalog file uses a stray "*" (leading, trailing, or crammed against the text with
    # no space) as some kind of internal marker unrelated to the product's identity - drop it
    return " ".join(str(value or "").replace("*", " ").strip().upper().split())


def is_single_digit_substitution(a: str, b: str) -> bool:
    if len(a) != len(b) or a == b:
        return False
    diffs = [(x, y) for x, y in zip(a, b) if x != y]
    return len(diffs) == 1 and frozenset(diffs[0]) in CONFUSABLE_DIGIT_PAIRS


def is_single_stray_digit(a: str, b: str) -> bool:
    if abs(len(a) - len(b)) != 1:
        return False
    longer, shorter = (a, b) if len(a) > len(b) else (b, a)
    for i, ch in enumerate(longer):
        if ch in INSERTABLE_DIGITS and longer[:i] + longer[i + 1:] == shorter:
            return True
    return False


def is_plausible_code_misread(extracted_code: str, candidate_code: str) -> bool:
    return is_single_digit_substitution(extracted_code, candidate_code) or is_single_stray_digit(extracted_code, candidate_code)


def load_learned_associations() -> dict:
    try:
        data = json.loads(LEARNED_ASSOCIATIONS_PATH.read_text())
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        data = {}
    data.setdefault("new_items", {})
    data.setdefault("old_item_map", {})
    data.setdefault("correction_log", [])
    data.setdefault("accepted_descriptions", {})  # code -> {sheet wording -> times a human kept it}
    return data


def save_learned_associations(data: dict) -> None:
    try:
        LEARNED_ASSOCIATIONS_PATH.parent.mkdir(parents=True, exist_ok=True)
        LEARNED_ASSOCIATIONS_PATH.write_text(json.dumps(data, indent=2))
    except OSError:
        pass


def reset_learned_associations() -> None:
    """Wipes every learned auto-correction assumption (confirmed new items, accepted description
    wordings, old-item pairings, and the correction history) back to empty - for when a new master
    catalog makes the old learning stale and the operator wants a clean slate."""
    save_learned_associations({"new_items": {}, "old_item_map": {}, "correction_log": [], "accepted_descriptions": {}})


def descriptions_compatible(sheet: str, catalog: str) -> bool:
    """For a row already identified by its UPC: the same product text, allowing for the photo
    cutting off the start of the line (catalog '90 YOG STRWB BAN BLU 12CT' vs sheet 'YOG STRWB
    BAN BLU 12CT') or a catalog prefix the sheet doesn't print. Both inputs are normalized."""
    if not sheet or not catalog:
        return False
    if sheet == catalog:
        return True
    short, long_ = sorted((sheet, catalog), key=len)
    short_tokens, long_tokens = short.split(), long_.split()
    return len(short_tokens) >= 2 and long_.endswith(short) or (
        len(short_tokens) >= 2 and set(short_tokens) <= set(long_tokens)
    )


def description_similarity(sheet: str, catalog: str) -> float:
    """0-1 similarity of two normalized descriptions, tolerant of the photo cutting off the start
    of either line (tries dropping up to 4 leading characters from each side)."""
    if not sheet or not catalog:
        return 0.0
    best = 0.0
    for k in range(5):
        best = max(
            best,
            difflib.SequenceMatcher(None, sheet, catalog[k:]).ratio(),
            difflib.SequenceMatcher(None, sheet[k:], catalog).ratio(),
        )
    return best


def token_similarity(sheet: str, catalog: str) -> float:
    """Word-by-word similarity: same number of words (after the photo/catalog drops up to 3 leading
    ones), each word close to its counterpart. Spelling/abbreviation differences inside a word
    ('HILLDALE' vs 'HILLDLE', 'STRW' vs 'STRWB') score high; a different word ('COLBY' vs 'MONT',
    'FNCY' vs 'CHS') scores 0 - which is what separates the same product from a sibling flavour."""
    ta, tb = sheet.split(), catalog.split()
    best = 0.0
    for i in range(4):
        for j in range(4):
            if i and j:
                continue
            a, b = ta[i:], tb[j:]
            if len(a) < 2 or len(a) != len(b):
                continue
            ratios = [difflib.SequenceMatcher(None, x, y).ratio() for x, y in zip(a, b)]
            if min(ratios) >= 0.6:
                best = max(best, sum(ratios) / len(ratios))
    return best


def descriptions_near_identical(sheet: str, catalog: str) -> bool:
    """Strict-but-fuzzy: for a row whose code is exact but not otherwise corroborated."""
    return bool(sheet and catalog) and (
        sheet == catalog or token_similarity(sheet, catalog) >= 0.85 or description_similarity(sheet, catalog) >= 0.95
    )


def descriptions_close(sheet: str, catalog: str) -> bool:
    """Looser: for a row whose code is pinned down by a UPC or a unique partial code."""
    return (
        descriptions_compatible(sheet, catalog)
        or description_similarity(sheet, catalog) >= DESCRIPTION_SIMILARITY_THRESHOLD
        or descriptions_near_identical(sheet, catalog)
    )


def alias_accepted(learned: dict, code: str, description: str) -> bool:
    """True once a human has kept this code with this wording (or one very close to it) enough times."""
    for wording, count in learned.get("accepted_descriptions", {}).get(code, {}).items():
        if count >= DESCRIPTION_ALIAS_CONFIRMATION_THRESHOLD and (
            wording == description or description_similarity(description, wording) >= ALIAS_SIMILARITY_THRESHOLD
        ):
            return True
    return False


def upc_key(value) -> str:
    """Digits only, leading zeros dropped, so '041383090714' and '41383090714' are the same UPC.
    Anything shorter than a real UPC is not treated as one."""
    digits = "".join(ch for ch in str(value if value is not None else "") if ch.isdigit()).lstrip("0")
    return digits if len(digits) >= 9 else ""


def _catalog_cell_text(value) -> str:
    if isinstance(value, float) and value.is_integer():
        value = int(value)  # a numeric Item Number/UPC cell must not become "336672.0"
    return "" if value is None else str(value).strip()


def _catalog_sheets(file_bytes: bytes, filename: str):
    """Yields (sheet name, list of row-value lists) for each tab, for either an old .xls or a .xlsx."""
    if filename.lower().endswith(".xls"):
        import xlrd  # only needed for the legacy .xls format
        book = xlrd.open_workbook(file_contents=file_bytes, on_demand=True)
        try:
            for name in book.sheet_names():
                sheet = book.sheet_by_name(name)
                yield name, [sheet.row_values(r) for r in range(sheet.nrows)]
                book.unload_sheet(name)
        finally:
            book.release_resources()
    else:
        from openpyxl import load_workbook
        book = load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
        try:
            for sheet in book.worksheets:
                yield sheet.title, [list(row) for row in sheet.iter_rows(values_only=True)]
        finally:
            book.close()


def parse_catalog_workbook(file_bytes: bytes, filename: str) -> pd.DataFrame:
    """The catalog is a workbook with one tab per department (Dairy, Supplies, ...). Each tab has its
    own banner rows above the real header, so the header row is found by its 'Item Number' and
    'Item Description' cells rather than by position; a tab without them (e.g. an empty Deals tab)
    contributes nothing. Every item keeps the name of the tab it came from."""
    records = []
    for tab_name, rows in _catalog_sheets(file_bytes, filename):
        header_idx, columns = None, {}
        for idx, row in enumerate(rows[:30]):
            names = {str(v).strip().lower(): i for i, v in enumerate(row) if v not in (None, "")}
            if "item number" in names and "item description" in names:
                header_idx, columns = idx, names
                break
        if header_idx is None:
            continue

        def cell(row, header):
            col = columns.get(header.lower())
            return _catalog_cell_text(row[col]) if col is not None and col < len(row) else ""

        for row in rows[header_idx + 1:]:
            code = cell(row, "Item Number")
            if not code:
                continue
            records.append({
                "Tab": tab_name.strip(), **{h: cell(row, h) for h in CATALOG_COLUMNS[1:]},
            })
    if not records:
        raise ValueError("no tab with 'Item Number' and 'Item Description' columns was found")
    return pd.DataFrame(records, columns=CATALOG_COLUMNS)


# The three catalogs the business works from, each with its own box on the Catalogs tab. Dropping a file on a box
# replaces what that box held, so there is never any guessing about which catalog a file belongs to.
CATALOG_SLOTS = [
    ("master", "catalog_slot_master"),
    ("sal_grocery", "catalog_slot_sal_grocery"),
    ("sal_dairy_deli", "catalog_slot_sal_dairy_deli"),
]


def _slot_for_filename(filename: str) -> str:
    """Only used to move catalogs saved before the fixed boxes existed into the right one."""
    name = filename.lower()
    if "save a lot" in name or "savealot" in name:
        if "grocery" in name:
            return "sal_grocery"
        if "dairy" in name or "deli" in name:
            return "sal_dairy_deli"
    return "master"


def migrate_legacy_catalog() -> None:
    """Catalogs saved by earlier versions (one flat file, or free-form ones named after the upload) are
    moved into the fixed box they belong to."""
    CATALOGS_DIR.mkdir(parents=True, exist_ok=True)
    slot_ids = {slot for slot, _ in CATALOG_SLOTS}
    if ITEM_CATALOG_PATH.exists():
        try:
            filename = json.loads(ITEM_CATALOG_META_PATH.read_text()).get("filename", "")
        except (FileNotFoundError, json.JSONDecodeError, OSError):
            filename = ""
        slot = _slot_for_filename(filename)
        if not (CATALOGS_DIR / f"{slot}.csv").exists():
            df = pd.read_excel(ITEM_CATALOG_PATH, dtype=str, keep_default_na=False)
            tabs = df["Tab"].value_counts(sort=False).to_dict() if "Tab" in df.columns else {"Catalog": len(df)}
            df.to_csv(CATALOGS_DIR / f"{slot}.csv", index=False, encoding="utf-8")
            (CATALOGS_DIR / f"{slot}.json").write_text(json.dumps({
                "filename": filename, "uploaded": ITEM_CATALOG_PATH.stat().st_mtime, "items": len(df), "tabs": tabs,
            }))
        ITEM_CATALOG_PATH.unlink(missing_ok=True)
        ITEM_CATALOG_META_PATH.unlink(missing_ok=True)
    for meta_path in list(CATALOGS_DIR.glob("*.json")):
        if meta_path.stem in slot_ids:
            continue
        try:
            filename = json.loads(meta_path.read_text()).get("filename", "")
        except (json.JSONDecodeError, OSError):
            filename = ""
        slot = _slot_for_filename(filename)
        if (CATALOGS_DIR / f"{slot}.csv").exists():
            meta_path.with_suffix(".csv").unlink(missing_ok=True)
            meta_path.unlink(missing_ok=True)
        else:
            meta_path.with_suffix(".csv").replace(CATALOGS_DIR / f"{slot}.csv")
            meta_path.replace(CATALOGS_DIR / f"{slot}.json")


def list_catalogs() -> list[dict]:
    """Every catalog that has a file in its box: {id, filename, uploaded (epoch), items, tabs, path}."""
    try:
        migrate_legacy_catalog()
    except (ValueError, KeyError, OSError):
        pass
    catalogs = []
    for slot, _label in CATALOG_SLOTS:
        meta_path, path = CATALOGS_DIR / f"{slot}.json", CATALOGS_DIR / f"{slot}.csv"
        if not (meta_path.exists() and path.exists()):
            continue
        try:
            catalogs.append({**json.loads(meta_path.read_text()), "id": slot, "path": path})
        except (json.JSONDecodeError, OSError):
            continue
    return catalogs


def catalogs_signature() -> tuple:
    return tuple((c["id"], c["path"].stat().st_mtime_ns) for c in list_catalogs())


def save_item_catalog(file_bytes: bytes, filename: str, slot: str) -> int:
    """Parses an uploaded workbook and stores it as one flat CSV (seconds faster to reload than the workbook,
    the same format whether the upload was .xls or .xlsx) in the given box, replacing what it held.
    Returns the item count."""
    df = parse_catalog_workbook(file_bytes, filename)
    CATALOGS_DIR.mkdir(parents=True, exist_ok=True)
    df.to_csv(CATALOGS_DIR / f"{slot}.csv", index=False, encoding="utf-8")
    (CATALOGS_DIR / f"{slot}.json").write_text(json.dumps({
        "filename": filename, "uploaded": time.time(), "items": len(df),
        "tabs": df["Tab"].value_counts(sort=False).to_dict(),
    }))
    return len(df)


def remove_catalog(slot: str) -> None:
    for suffix in (".csv", ".json"):
        (CATALOGS_DIR / f"{slot}{suffix}").unlink(missing_ok=True)


def catalog_tab_for(item_no, catalog: dict) -> str:
    """Which catalog tab an item was found on, for the order detail file; NO_CATALOG_LABEL when the
    code isn't one of the uploaded catalog's items (including ones only learned from past reviews)."""
    entry = catalog.get("by_code", {}).get(normalize_catalog_text(item_no))
    return (entry or {}).get("tab") or NO_CATALOG_LABEL


def catalog_descriptions(entry: dict) -> list[str]:
    """Every wording the active catalogs use for this item (the same code can be worded differently in each)."""
    return [entry["description"], *entry.get("alt_descriptions", [])]


def load_item_catalog() -> dict:
    """Builds {"by_code": {code: {description, brand, tab}}, "by_description": {desc: [candidates]}} from ALL
    the active catalogs, merged with any confirmed-twice new items learned from review - those behave
    identically to a real catalog entry from then on. A code found in several catalogs is one entry that
    lists every tab it appears on and keeps each catalog's wording of the description."""
    by_code: dict[str, dict] = {}
    by_description: dict[str, list] = {}
    by_upc: dict[str, dict] = {}  # printed long codes on some sheets are the catalog's UPCs

    def add_entry(code: str, description: str, brand: str, tab: str = "") -> None:
        if not code or not description:
            return
        entry = by_code.get(code)
        if entry is None:
            by_code[code] = {"description": description, "brand": brand, "tab": tab, "tabs": [tab] if tab else []}
        else:
            if tab and tab.lower() not in [t.lower() for t in entry["tabs"]]:
                entry["tabs"].append(tab)
                entry["tab"] = ", ".join(entry["tabs"])
            if description != entry["description"] and description not in entry.setdefault("alt_descriptions", []):
                entry["alt_descriptions"].append(description)
        by_description.setdefault(description, [])
        if not any(c["item_no"] == code for c in by_description[description]):
            by_description[description].append({"item_no": code, "brand": brand})

    for catalog in list_catalogs():
        try:
            df = pd.read_csv(catalog["path"], dtype=str, keep_default_na=False, encoding="utf-8")
        except (ValueError, KeyError, OSError):
            continue
        has_tabs = "Tab" in df.columns  # a catalog saved before tabs existed has none
        for _, row in df.iterrows():
            code = normalize_catalog_text(row.get("Item Number"))
            description = normalize_catalog_text(row.get("Item Description"))
            tab = str(row.get("Tab") or "").strip() if has_tabs else "Catalog"
            add_entry(code, description, normalize_catalog_text(row.get("Brand")), tab)
            for upc_column in ("UPC", "Case UPC"):
                upc = upc_key(row.get(upc_column))
                if upc and code and description:
                    by_upc.setdefault(upc, {
                        "item_no": code, "description": description,
                        "upc": str(row.get(upc_column)).strip(),  # as the catalog writes it, leading zero kept
                    })

    learned = load_learned_associations()
    for code, entry in learned.get("new_items", {}).items():
        # the catalog files always win - a learned "new item" must never overwrite a real entry
        if entry.get("confirmed_count", 0) >= NEW_ITEM_CONFIRMATION_THRESHOLD and code not in by_code:
            add_entry(code, normalize_catalog_text(entry.get("description")), normalize_catalog_text(entry.get("brand")))

    return {"by_code": by_code, "by_description": by_description, "by_upc": by_upc}


def resolve_against_catalog(item: dict, catalog: dict, learned: dict) -> str:
    """Checks item_no against the catalog; auto-corrects it in place when a correction is
    unambiguous and high-confidence (see module note above), and always returns a review
    reason string ("" when there's nothing to flag)."""
    by_code = catalog.get("by_code", {})
    by_description = catalog.get("by_description", {})

    code = normalize_catalog_text(item.get("item_no"))
    description = normalize_catalog_text(item.get("description"))
    if upc_key(code):
        # the code identified on the photo is a UPC: it gets its own export column, whether or
        # not the catalog knows it (a catalog match below swaps item_no for the item number)
        item["UPC"] = code
    if not by_code or not code or not description:
        return ""

    def mismatch(for_code: str) -> str:
        item["_catalog_desc_mismatch"] = for_code
        return "item code's description doesn't match the catalog - please verify"

    def description_ok(for_code: str) -> bool:
        return any(descriptions_close(description, d) for d in catalog_descriptions(by_code[for_code])) or alias_accepted(learned, for_code, description)

    # This function runs twice per row (before and after the premium re-check). A row whose code
    # was pinned down on the first pass - by its UPC or by a partial code - must stay pinned down,
    # otherwise the second pass would judge the swapped-in item number by the strict rule below.
    if item.get("_catalog_resolved") == code and code in by_code:
        return "" if description_ok(code) else mismatch(code)

    known = by_code.get(code)
    if known and description in catalog_descriptions(known):
        return ""  # exact match - nothing to do
    if known and any(descriptions_near_identical(description, d) for d in catalog_descriptions(known)):
        return ""  # same product, just spelled/abbreviated slightly differently

    if not known:
        # a long printed code (12-digit) that is a UPC in the catalog identifies exactly one item, so
        # it is swapped for that item's number (the original is logged in the correction log at
        # commit). The code is what identifies the row; the description is only a similarity check.
        upc_hit = catalog.get("by_upc", {}).get(upc_key(code))
        if upc_hit and upc_hit["item_no"] in by_code:
            full = upc_hit["item_no"]
            item.update({"item_no": full, "UPC": upc_hit["upc"], "_catalog_corrected_from": code, "_catalog_resolved": full})
            return "" if description_ok(full) else mismatch(full)

        # a short code whose leading digits the photo cut off (e.g. '8581' for 278581): accept only if
        # exactly one catalog code ends with those digits AND its description is close to the sheet's
        if code.isdigit() and len(code) >= 3 and not upc_key(code):
            partial = [
                c for c in by_code
                if len(c) > len(code) and c.endswith(code) and any(descriptions_close(description, d) for d in catalog_descriptions(by_code[c]))
            ]
            if len(partial) == 1:
                full = partial[0]
                item.update({"item_no": full, "_catalog_corrected_from": code, "_catalog_resolved": full})
                return ""
    if not known and upc_key(code):
        # a long code the catalog has never seen: the single-digit-misread correction below is
        # meant for short item numbers, so treat it as a possible new item - kept twice by a human,
        # the code + description are learned as a pair and it stops being flagged
        item["_catalog_new_item"] = code
        return "item code not found in the catalog (may be a new item) - please verify"

    candidates = [c for c in by_description.get(description, []) if c["item_no"] != code]
    if not candidates:
        # the flags record WHICH code they were about, so a later human correction of the code
        # can't be mistaken for a confirmation of the original one
        if not known:
            item["_catalog_new_item"] = code
            return "item code not found in the catalog (may be a new item) - please verify"
        # a real catalog code whose sheet wording matches no other product: usually the catalog
        # and the printed sheet just word the same product differently. Once a human has kept
        # this exact wording enough times, stop asking.
        if alias_accepted(learned, code, description):
            return ""
        return mismatch(code)

    read_brand = normalize_catalog_text(item.get("brand"))
    if len(candidates) > 1 and read_brand:
        narrowed = [c for c in candidates if c.get("brand") == read_brand]
        if narrowed:
            candidates = narrowed

    single_edit_matches = [c for c in candidates if is_plausible_code_misread(code, c["item_no"])]

    read_old_item = normalize_catalog_text(item.get("old_item"))
    old_item_map = learned.get("old_item_map", {})
    corroborated_matches = []
    if read_old_item:
        for c in candidates:
            entry = old_item_map.get(c["item_no"], {})
            if entry.get("old_item") == read_old_item and entry.get("confirmed_count", 0) >= OLD_ITEM_CONFIRMATION_THRESHOLD:
                corroborated_matches.append(c)

    resolved = single_edit_matches if len(single_edit_matches) == 1 else (
        corroborated_matches if len(corroborated_matches) == 1 else []
    )
    if len(resolved) == 1:
        item["item_no"] = resolved[0]["item_no"]
        item["_catalog_corrected_from"] = code
        return ""

    return "item code's description doesn't match the catalog - please verify"


def record_catalog_learning(items: list[dict]) -> None:
    """Call once at commit time, on the final (post-review) items. Grows the new-items list
    (an item flagged as an unrecognized code that the human kept as-is, not retyped, counts as
    a confirmation) and the item_no -> old_item association, independent of the uploaded
    catalog file so neither resets when that file gets replaced."""
    learned = load_learned_associations()
    changed = False
    seen_alias_codes: set[str] = set()
    for item in items:
        code = normalize_catalog_text(item.get("item_no"))
        if not code:
            continue
        corrected_from = item.get("_catalog_corrected_from")
        if corrected_from:
            learned["correction_log"].append({
                "from": corrected_from, "to": code,
                "description": normalize_catalog_text(item.get("description")),
                "timestamp": now_est().strftime("%Y-%m-%d %H:%M:%S"),
            })
            changed = True
        flagged_new = item.get("_catalog_new_item")
        # counts only if the human kept the code as-is (True = a flag from before flags carried the code)
        if flagged_new and (flagged_new is True or flagged_new == code):
            entry = learned["new_items"].setdefault(code, {
                "description": normalize_catalog_text(item.get("description")),
                "brand": normalize_catalog_text(item.get("brand")),
                "confirmed_count": 0,
            })
            entry["confirmed_count"] = entry.get("confirmed_count", 0) + 1
            changed = True
        # a wording difference the human reviewed and kept (rows they ignored never reach here;
        # a retyped code doesn't count). At most one confirmation per code per commit.
        if item.get("_catalog_desc_mismatch") == code and code not in seen_alias_codes:
            seen_alias_codes.add(code)
            wording = normalize_catalog_text(item.get("description"))
            aliases = learned["accepted_descriptions"].setdefault(code, {})
            # a wording very close to one already recorded counts toward that one, so the small
            # per-photo reading differences ('STRW' vs 'STRWB') add up instead of starting over
            wording = next((w for w in aliases if w == wording or description_similarity(wording, w) >= ALIAS_SIMILARITY_THRESHOLD), wording)
            aliases[wording] = aliases.get(wording, 0) + 1
            changed = True
        old_item = normalize_catalog_text(item.get("old_item"))
        if old_item:
            entry = learned["old_item_map"].setdefault(code, {"old_item": old_item, "confirmed_count": 0})
            if entry.get("old_item") == old_item:
                entry["confirmed_count"] = entry.get("confirmed_count", 0) + 1
            else:
                entry["old_item"] = old_item
                entry["confirmed_count"] = 1
            changed = True
    if changed:
        save_learned_associations(learned)


# --- monthly usage report (cumulative CSV, one row per committed batch) ---

REPORTS_DIR = DATA_DIR / "reports"
REPORT_COLUMNS = [
    "timestamp", "customer", "batch_id", "num_photos",
    "items_no_escalation", "items_resolved_by_premium", "items_reached_human_review",
    "items_human_agreed", "items_human_disagreed",
    "rows_found", "cheap_model_calls", "disagreements_to_premium", "disagreements_resolved", "disagreements_unresolved",
]


def report_path_for(month_str: str) -> Path:
    REPORTS_DIR.mkdir(parents=True, exist_ok=True)
    return REPORTS_DIR / f"usage_report_{month_str}.csv"


def log_batch_report(
    customer: str,
    batch_id: str,
    num_photos: int,
    no_escalation: int,
    resolved_by_premium: int,
    reached_human_review: int,
    agreed: int,
    disagreed: int,
    rows_found: int = 0,
    cheap_model_calls: int = 0,
    disagreements_to_premium: int = 0,
    disagreements_resolved: int = 0,
) -> None:
    """The AI-usage columns: every paid cheap-model call, and - only for rows where the two cheap readings
    DISAGREED - how many were sent to the premium model and how many of those it could settle (sided with
    one of the two readings, or showed there was no mark) versus could not."""
    path = report_path_for(today_est().strftime("%Y%m"))
    is_new = not path.exists()
    row = {
        "timestamp": now_est().strftime("%Y-%m-%d %H:%M:%S"),
        "customer": customer,
        "batch_id": batch_id,
        "num_photos": num_photos,
        "items_no_escalation": no_escalation,
        "items_resolved_by_premium": resolved_by_premium,
        "items_reached_human_review": reached_human_review,
        "items_human_agreed": agreed,
        "items_human_disagreed": disagreed,
        "rows_found": rows_found,
        "cheap_model_calls": cheap_model_calls,
        "disagreements_to_premium": disagreements_to_premium,
        "disagreements_resolved": disagreements_resolved,
        "disagreements_unresolved": max(disagreements_to_premium - disagreements_resolved, 0),
    }
    new_row = pd.DataFrame([row], columns=REPORT_COLUMNS)
    if not is_new:
        existing = pd.read_csv(path)
        if list(existing.columns) != REPORT_COLUMNS:
            # a report file from before the AI-usage columns existed: add them (blank for old orders)
            # instead of appending a longer row under the old, shorter header
            upgraded = pd.concat([existing.reindex(columns=REPORT_COLUMNS), new_row], ignore_index=True)
            for col in ("rows_found", "cheap_model_calls", "disagreements_to_premium", "disagreements_resolved", "disagreements_unresolved"):
                upgraded[col] = pd.to_numeric(upgraded[col], errors="coerce").astype("Int64")
            upgraded.to_csv(path, index=False)
            return
    new_row.to_csv(path, mode="a", header=is_new, index=False)


def summarize_ai_usage(report_df: pd.DataFrame) -> dict:
    """Totals for the Reports tab. Each statistic only uses the orders that actually recorded it (older
    orders have blanks), so percentages are never computed from a mix of tracked and untracked orders."""
    num = lambda df, col: pd.to_numeric(df[col], errors="coerce") if col in df.columns else pd.Series(dtype=float)
    tracked_calls = report_df[num(report_df, "cheap_model_calls").notna()] if "cheap_model_calls" in report_df.columns else report_df.iloc[0:0]
    tracked_dis = report_df[num(report_df, "disagreements_to_premium").notna()] if "disagreements_to_premium" in report_df.columns else report_df.iloc[0:0]
    total = lambda df, col: int(num(df, col).fillna(0).sum()) if len(df) else 0
    return {
        "orders": len(tracked_calls),
        "photos": total(tracked_calls, "num_photos"),
        "cheap_calls": total(tracked_calls, "cheap_model_calls"),
        "disagreement_orders": len(tracked_dis),
        "rows_found": total(tracked_dis, "rows_found"),
        "disagreements": total(tracked_dis, "disagreements_to_premium"),
        "resolved": total(tracked_dis, "disagreements_resolved"),
        "unresolved": total(tracked_dis, "disagreements_unresolved"),
    }


def list_available_reports() -> list[str]:
    if not REPORTS_DIR.exists():
        return []
    return sorted((p.stem.replace("usage_report_", "") for p in REPORTS_DIR.glob("usage_report_*.csv")), reverse=True)


def format_month_label(month_str: str) -> str:
    try:
        year, month = int(month_str[:4]), int(month_str[4:6])
        return f"{month_name(month)} {year}"
    except (ValueError, IndexError):
        return month_str


# --- folder-watch config persistence ---


def load_saved_parent_folder() -> str:
    try:
        return json.loads(WATCH_CONFIG_PATH.read_text()).get("parent_folder_path", "")
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        return ""


def save_parent_folder():
    try:
        WATCH_CONFIG_PATH.write_text(json.dumps({"parent_folder_path": st.session_state.get("parent_folder_path", "")}))
    except OSError:
        pass


def sv_paths(parent: Path, sv_code: str) -> dict:
    # SVn itself is the drop-in input folder (one less step for the user), Output is shared
    # across all customers (output filenames already carry the customer code), and Processed
    # keeps a per-customer subfolder so processed photos from different customers don't mix.
    processed = parent / "Processed" / sv_code
    return {
        "input": parent / sv_code,
        "processed": processed,
        "output": parent / "Output",
        "base": processed,  # pending-review staging lives alongside this customer's processed history
    }


# --- pending-review staging (disk-backed so exceptions survive an app restart) ---


def get_pending_dir(base: Path) -> Path:
    d = base / PENDING_DIRNAME
    d.mkdir(parents=True, exist_ok=True)
    return d


def safe_filename(text: str) -> str:
    return "".join(c if c.isalnum() or c in "-_." else "_" for c in text)


def save_pending_batch(
    base: Path, batch_id: str, items: list[dict], review_crops: dict, stats: dict | None = None
) -> None:
    pending_dir = get_pending_dir(base)
    payload = {"items": items, "stats": stats or {}}
    (pending_dir / f"{batch_id}.json").write_text(json.dumps(payload))
    save_review_crops(base, batch_id, review_crops)


def save_review_crops(base: Path, batch_id: str, review_crops: dict) -> None:
    if not review_crops:
        return
    crops_dir = get_pending_dir(base) / f"{batch_id}_crops"
    crops_dir.mkdir(parents=True, exist_ok=True)
    for review_id, images in review_crops.items():
        images["small"].save(crops_dir / f"{safe_filename(review_id)}.png")
        images["full"].save(crops_dir / f"{safe_filename(review_id)}_full.png")


def prune_review_crops(base: Path, batch_id: str, items: list[dict]) -> None:
    """Keep only the crops of rows that still need a human look (see the note in extract_from_image)."""
    crops_dir = get_pending_dir(base) / f"{batch_id}_crops"
    if not crops_dir.exists():
        return
    keep = set()
    for item in items:
        # rows with a high quantity are shown again, with their photo, at the quantity confirmation
        if (item.get("needs_review") or is_suspiciously_high(item.get("handwritten_number"))) and item.get("review_id"):
            stem = safe_filename(item["review_id"])
            keep.update({f"{stem}.png", f"{stem}_full.png"})
    for f in crops_dir.iterdir():
        if f.name not in keep:
            f.unlink(missing_ok=True)


def list_pending_batches(base: Path) -> list[dict]:
    pending_dir = get_pending_dir(base)
    batches = []
    for json_path in sorted(pending_dir.glob("*.json")):
        try:
            data = json.loads(json_path.read_text())
        except (json.JSONDecodeError, OSError):
            continue
        if isinstance(data, list):
            items, stats = data, {}  # backward compat with the pre-stats format
        else:
            items, stats = data.get("items", []), data.get("stats", {})
        batches.append({"batch_id": json_path.stem, "items": items, "stats": stats})
    return batches


def load_pending_crop(base: Path, batch_id: str, review_id: str, variant: str = "small"):
    suffix = "_full" if variant == "full" else ""
    crop_path = get_pending_dir(base) / f"{batch_id}_crops" / f"{safe_filename(review_id)}{suffix}.png"
    if crop_path.exists():
        return Image.open(crop_path)
    return None


def delete_pending_batch(base: Path, batch_id: str) -> None:
    pending_dir = get_pending_dir(base)
    (pending_dir / f"{batch_id}.json").unlink(missing_ok=True)
    crops_dir = pending_dir / f"{batch_id}_crops"
    if crops_dir.exists():
        shutil.rmtree(crops_dir, ignore_errors=True)


def count_pending_flagged(base: Path) -> int:
    return sum(
        1
        for batch in list_pending_batches(base)
        for item in batch["items"]
        if item.get("needs_review")
    )


# --- PDF purchase-order extraction (a customer's TYPED order, no handwriting involved) ---
# A typed purchase order has none of the ambiguity a photo of handwriting has: the same text reads
# the same way every time, so there is no value in reading it twice and reconciling, and nothing for
# a "premium" re-check to settle. One cheap, text-only reading is enough. What still applies unchanged
# is the catalog cross-check (a supplier's own item code/UPC still needs matching to the AGS item
# number) and the export/review machinery, both reused as-is by returning the same item-dict shape
# extract_from_image does. This never runs any part of the photo pipeline.

PDF_SYSTEM_PROMPT = """You are extracting the line items from a customer's TYPED purchase order (this is a
PDF - printed/typed text, not handwriting). The document lists products the customer wants to order from AGS
(a food distributor).

Find the line-items table (its columns are labeled things like Quantity, Code No., Item ID, Description,
Pack, Size, Unit, Order Qty - the exact names vary by customer/supplier system). Ignore everything else:
addresses, phone/fax numbers, terms, notes, and signature blocks are not items.

For each line item in the table, return:
- item_no: the item's code/number/ID exactly as printed (digits and letters, no spaces added or removed)
- description: the product description exactly as printed
- qty: the ordered quantity for that line, as plain text (e.g. "12")

Also find the document's own PURCHASE ORDER NUMBER (labeled something like "P O #", "PO Number", "PO#") -
report it as po_number, exactly as printed (digits/letters only, no spaces or punctuation such as "#" or
":"). Leave it as "" if the document does not clearly print one - never guess.

Many of these documents print their own total(s) near the bottom of the item table (for example
"248  1,971.60", or "Number of Items  10" and "Number of Units  89.000"). If you can clearly find such a
total, report it so it can be checked against what was extracted:
- printed_total_qty: the printed total that equals the SUM of every line's qty column, if the document
  shows one (as plain text)
- printed_item_count: the printed count of how many line items/rows are in the table, if the document
  shows one (as plain text)
Leave either one as "" if the document does not clearly print it - never guess a number that is not printed.

Respond ONLY with JSON in this exact shape:
{"items": [{"item_no": "", "description": "", "qty": ""}], "po_number": "", "printed_total_qty": "", "printed_item_count": ""}
"""

PDF_SCAN_SYSTEM_PROMPT = """You are extracting the line items from a customer's purchase order. This is a
scanned or faxed image of a PRINTED/TYPED document - every character is machine-printed text, not
handwriting, so there is no handwriting-legibility ambiguity to resolve; just read exactly what is printed.
The document may span multiple page images given in order - treat them as one continuous document.

Find the line-items table (its columns are labeled things like Quantity, Code No., Item ID, Description,
Pack, Size, Unit, Order Qty - the exact names vary by customer/supplier system). Ignore everything else:
addresses, phone/fax numbers, terms, notes, and signature blocks are not items.

For each line item in the table, return:
- item_no: the item's code/number/ID exactly as printed (digits and letters, no spaces added or removed)
- description: the product description exactly as printed
- qty: the ordered quantity for that line, as plain text (e.g. "12")

Also find the document's own PURCHASE ORDER NUMBER (labeled something like "P O #", "PO Number", "PO#") -
report it as po_number, exactly as printed (digits/letters only, no spaces or punctuation such as "#" or
":"). Leave it as "" if the document does not clearly print one - never guess.

Many of these documents print their own total(s) near the bottom of the item table (for example
"248  1,971.60", or "Number of Items  10" and "Number of Units  89.000"). If you can clearly find such a
total, report it so it can be checked against what was extracted:
- printed_total_qty: the printed total that equals the SUM of every line's qty column, if the document
  shows one (as plain text)
- printed_item_count: the printed count of how many line items/rows are in the table, if the document
  shows one (as plain text)
Leave either one as "" if the document does not clearly print it - never guess a number that is not printed.

Respond ONLY with JSON in this exact shape:
{"items": [{"item_no": "", "description": "", "qty": ""}], "po_number": "", "printed_total_qty": "", "printed_item_count": ""}
"""

PDF_CUSTOMER_SYSTEM_PROMPT = """You are looking at the text of a purchase order sent TO AGS (Atlantic Grocery
Supply), a food distributor. Identify the name of the CUSTOMER COMPANY placing this order - the one buying
FROM AGS - not AGS itself, and not a bank, courier, or unrelated contact name.
The customer's name is usually the document's own letterhead/header company (whoever's purchase-order form
this is), or is given after a label such as "Ordered From:", "Sold To:", "Customer:", "Bill To:" - or, when
AGS is explicitly named as the "To:" recipient, the customer is the OTHER company named on the document
(often the "Ship To" company or the page header).
Respond ONLY with JSON: {"customer_name": ""} - an empty string if you cannot confidently identify one.
"""


def load_custom_customers() -> list[str]:
    """Real company names typed on a PDF (e.g. "DELVI, INC.") aren't one of the fixed SV1-SV13 codes -
    this app has never stored a real name anywhere before. Once a human explicitly confirms adding one,
    it becomes its own permanent option in the customer dropdown, in the order it was added."""
    try:
        names = json.loads(CUSTOM_CUSTOMERS_PATH.read_text())
        return names if isinstance(names, list) else []
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        return []


def save_custom_customers(names: list[str]) -> None:
    try:
        CUSTOM_CUSTOMERS_PATH.parent.mkdir(parents=True, exist_ok=True)
        CUSTOM_CUSTOMERS_PATH.write_text(json.dumps(names, indent=2))
    except OSError:
        pass


def find_custom_customer(detected_name: str, known: list[str]) -> str | None:
    """Matches a freshly-detected PDF name against ones already added, ignoring case/spacing/punctuation
    differences - returns the ALREADY-STORED spelling (so the dropdown shows one consistent value)."""
    key = normalize_catalog_text(detected_name)
    return next((c for c in known if normalize_catalog_text(c) == key), None) if key else None


def add_custom_customer(name: str) -> None:
    """Called only when a human clicks 'Add' on a newly-detected name - never silently. From then on
    that exact company always shows up as its own dropdown option and pre-selects itself."""
    known = load_custom_customers()
    if not find_custom_customer(name, known):
        known.append(name)
        save_custom_customers(known)


def extract_pdf_text(file_bytes: bytes) -> str:
    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        return "\n".join((page.extract_text() or "") for page in pdf.pages)


def render_pdf_pages_to_images(file_bytes: bytes, resolution: int = 200) -> list[Image.Image]:
    """For a PDF with no selectable text layer (a scanned or faxed paper order saved as PDF) - renders
    every page to a plain image so it can be read the same way a photo is. Uses pdfplumber's own
    to_image() (backed by pypdfium2, a pure-Python/no-system-dependency PDF renderer already pulled in
    by pdfplumber) - no poppler/pdftoppm install needed, which matters since this runs on Railway too."""
    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        return [page.to_image(resolution=resolution).original for page in pdf.pages]


def _pdf_model_call(system_prompt: str, text: str, max_completion_tokens: int) -> dict:
    """Same empty-response-on-length retry pattern used elsewhere for vision calls - a long order's table
    can push a text reading against its budget too, and silently returning nothing would be worse than
    the sideways-photo bug already found and fixed for the same underlying failure mode."""
    response = client.chat.completions.create(
        model=CHEAP_MODEL,
        reasoning_effort="low",
        max_completion_tokens=max_completion_tokens,
        response_format={"type": "json_object"},
        messages=[
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": text},
        ],
    )
    choice = response.choices[0]
    if not choice.message.content:
        if choice.finish_reason == "length" and max_completion_tokens < 32000:
            return _pdf_model_call(system_prompt, text, max_completion_tokens * 2)
        raise RuntimeError(f"PDF reading model returned an empty response (finish_reason={choice.finish_reason})")
    return json.loads(choice.message.content)


def _pdf_scan_vision_call(images: list[Image.Image], max_completion_tokens: int) -> dict:
    """Same shape as _pdf_model_call but for a scanned PDF's rendered page images instead of extracted
    text - one call covers every page of the document. A single simple read, deliberately without any
    of the handwritten-photo pipeline's machinery (no dual reads, no premium escalation, no
    rotation/deskew cascade): this is printed/typed text, not handwriting, so there is no legibility
    ambiguity for that machinery to resolve."""
    content = [
        {"type": "image_url", "image_url": {"url": encode_pil_image(image), "detail": "high"}}
        for image in images
    ]
    response = client.chat.completions.create(
        model=CHEAP_MODEL,
        reasoning_effort="low",
        max_completion_tokens=max_completion_tokens,
        response_format={"type": "json_object"},
        messages=[
            {"role": "system", "content": PDF_SCAN_SYSTEM_PROMPT},
            {"role": "user", "content": content},
        ],
    )
    choice = response.choices[0]
    if not choice.message.content:
        if choice.finish_reason == "length" and max_completion_tokens < 32000:
            return _pdf_scan_vision_call(images, max_completion_tokens * 2)
        raise RuntimeError(f"Scanned PDF reading model returned an empty response (finish_reason={choice.finish_reason})")
    return json.loads(choice.message.content)


def detect_pdf_customer_name(text: str) -> str:
    """Quick, cheap call used right after upload (main thread, before a job is even created) purely to
    pre-fill the customer dropdown. Never raises - a failed guess just leaves the dropdown for the human,
    same as it works today."""
    try:
        parsed = _pdf_model_call(PDF_CUSTOMER_SYSTEM_PROMPT, text[:4000], 300)
        return str(parsed.get("customer_name") or "").strip()
    except Exception:
        return ""


def _finish_pdf_extraction(file_name: str, parsed: dict, item_catalog: dict, learned: dict) -> tuple[list[dict], dict]:
    """Shared between extract_from_pdf (typed PDF text) and extract_from_scanned_pdf (vision-read scanned
    PDF): turns the model's raw {"items": [...], ...} response into the same (items, debug_info) shape
    extract_from_image produces, including catalog resolution and the PDF-only printed-totals integrity
    check."""
    raw_items = parsed.get("items", []) if isinstance(parsed, dict) else []

    items = []
    for idx, raw in enumerate(raw_items):
        item_no = str(raw.get("item_no", "")).strip()
        description = str(raw.get("description", "")).strip()
        qty = str(raw.get("qty", "")).strip()
        if not item_no and not description:
            continue
        item = {
            "item_no": item_no,
            "description": description,
            "handwritten_number": qty,
            "brand": "",
            "old_item": "",
            "confidence": "high",  # typed/printed text has no legibility uncertainty to flag
            "source_image": file_name,
        }
        reasons = []
        if not item_no:
            reasons.append("item code could not be read - please enter it from the sheet")
        else:
            catalog_reason = resolve_against_catalog(item, item_catalog, learned)
            if item.get("_catalog_desc_mismatch"):
                # This code was typed/extracted exactly, not read off a handwritten mark, so there is no
                # "was the CODE itself misread" risk for the description check to guard against - only a
                # wording difference between the customer's own PO and the catalog's (often heavily
                # abbreviated) text, e.g. "RICH&CREAMY BLUEBERRY" printed where the catalog says "R&C BB".
                # A code that IS a real catalog entry is trusted outright; a human isn't asked to confirm
                # wording alone. Any OTHER catalog complaint (code not found, ambiguous, etc.) is unaffected.
                item.pop("_catalog_desc_mismatch", None)
            elif catalog_reason:
                reasons.append(catalog_reason)
        if is_suspiciously_high(qty):
            reasons.append(f"Qty is {HIGH_QTY_THRESHOLD} or higher - please verify")  # reviewed with everything else, in one step
        item["needs_review"] = bool(reasons)
        item["review_reason"] = "; ".join(reasons)
        item["review_id"] = f"{file_name}::{idx}"
        items.append(item)

    def as_number(text_value: str):
        try:
            return float(str(text_value).replace(",", "").strip())
        except (ValueError, TypeError):
            return None

    # a free, PDF-only integrity check: the document's own printed total(s), if it prints any, must match
    # what was actually extracted - this is stronger proof of a complete/correct read than any AI re-check
    printed_qty = as_number(parsed.get("printed_total_qty")) if isinstance(parsed, dict) else None
    printed_count = as_number(parsed.get("printed_item_count")) if isinstance(parsed, dict) else None
    found_qty = sum(n for n in (as_number(i["handwritten_number"]) for i in items) if n is not None)
    mismatches = []
    if printed_qty is not None and abs(printed_qty - found_qty) > 0.01:
        mismatches.append(("printed total quantity", printed_qty, found_qty))
    if printed_count is not None and int(printed_count) != len(items):
        mismatches.append(("printed item count", printed_count, len(items)))
    if mismatches:
        label, printed, found = mismatches[0]
        reason = (
            f"the PDF's own printed total ({label} {printed:g}) doesn't match what was extracted ({found:g}) - "
            "please check every row against the document"
        )
        for item in items:
            reasons = [r for r in [item.get("review_reason", ""), reason] if r]
            item["review_reason"] = "; ".join(reasons)
            item["needs_review"] = True

    debug_info = {
        "file": file_name,
        "items_returned": len(items),
        "flagged_for_review": sum(1 for i in items if i["needs_review"]),
        "no_escalation_needed": sum(1 for i in items if not i["needs_review"]),
        "resolved_by_premium": 0,
        "cheap_model_calls": 1,
        "premium_model_calls": 0,
        "disagreements_to_premium": 0,
        "disagreements_resolved": 0,
        "disagreements_unresolved": 0,
        "po_number": str(parsed.get("po_number") or "").strip() if isinstance(parsed, dict) else "",
    }
    return items, debug_info


def extract_from_pdf(file_name: str, file_bytes: bytes, item_catalog: dict, learned: dict) -> tuple[list[dict], dict, dict]:
    """Same return shape as extract_from_image (items, debug_info, review_crops) so every downstream
    function - catalog matching, export, the review screen, duplicate resolution, reports - is reused
    unchanged. review_crops is always empty: there is no photo to show a human, only the PDF's own text,
    which is exactly what was read, so there is nothing to visually double-check."""
    text = extract_pdf_text(file_bytes)
    if len(text.strip()) < 20:
        # No selectable text layer - this is a scanned/faxed paper order saved as a PDF, not a typed one.
        return extract_from_scanned_pdf(file_name, file_bytes, item_catalog, learned)

    parsed = _pdf_model_call(PDF_SYSTEM_PROMPT, text, 8000)
    items, debug_info = _finish_pdf_extraction(file_name, parsed, item_catalog, learned)
    return items, debug_info, {}


def extract_from_scanned_pdf(file_name: str, file_bytes: bytes, item_catalog: dict, learned: dict) -> tuple[list[dict], dict, dict]:
    """A PDF with no selectable text layer (a scanned or faxed paper order saved as PDF). Rendered to
    plain page images and read with a single, simple vision call - printed/typed text has none of the
    legibility ambiguity handwriting has, so this deliberately skips the whole handwritten-photo
    pipeline (no dual reads, no premium escalation, no rotation/deskew cascade, no artifact-learning
    memory). Same return shape as extract_from_pdf; review_crops is empty for the same reason it is
    there - nothing a human needs to visually double-check beyond what the extracted row already says."""
    images = render_pdf_pages_to_images(file_bytes)
    parsed = _pdf_scan_vision_call(images, 8000)
    items, debug_info = _finish_pdf_extraction(file_name, parsed, item_catalog, learned)
    return items, debug_info, {}


PDF_EXTENSIONS = (".pdf",)


def pdf_filename_suffix(debug_rows: list[dict]) -> str:
    """A PO number is on the customer's own document (and usually its filename too) - carrying it into
    OUR export filename makes it easy to match one against the other later. Distinct PO numbers across
    more than one PDF in the same order are all included; photos (no po_number key) contribute nothing."""
    seen = []
    for row in debug_rows:
        po = safe_filename(str(row.get("po_number", "")).strip())
        if po and po not in seen:
            seen.append(po)
    return f"_PO{'-'.join(seen)}" if seen else ""


# --- Expiration Date Updater (a separate, self-contained tool sharing this window) ---
# This does NOT interact with the extractor above: no item_catalog.xlsx, no to_export_df, no
# vision model, no job system, no customer batches. It borrows only a tab, t(), and
# trigger_browser_download. See expiration_matcher.py (ported essentially verbatim from the
# standalone Expiration Date Updater app) for the actual matching logic - not touched here.

EXPIRATION_LIST_PATH = DATA_DIR / "expiration_list.xlsx"
EXP_LIST_STALE_DAYS = 7


def _expiration_safe_filename(filename: str) -> str:
    """Ported from the standalone app's _safe_filename: keeps the operator's original file name
    (spaces, parentheses, etc.) as-is, stripping only characters Windows can't use. The extractor's
    own safe_filename() is deliberately more aggressive (it also replaces spaces) for its own
    purposes elsewhere in this file - that behavior must NOT leak into this feature's filenames."""
    name = Path(filename).name.strip()
    name = re.sub(r'[\\/:*?"<>|\x00-\x1f]', "_", name)
    name = name.strip(" .")
    return name or "file"


def _expiration_stamped_filename(filename: str) -> str:
    """The downloaded file is named after the uploaded invoice with _EXP inserted before the
    extension (e.g. 44678.xlsx -> 44678_EXP.xlsx), so it's clearly distinguishable from the
    source invoice once both are sitting in the same downloads folder."""
    safe_name = _expiration_safe_filename(filename)
    stem, dot, ext = safe_name.rpartition(".")
    return f"{stem}_EXP.{ext}" if dot else f"{safe_name}_EXP"


# Two kinds of distributor lists, each with its own box (see the Expiration Dates tab). Both boxes accept any
# workbook that has item codes and expiration dates on some tab; an upload is read once and stored as a small
# CSV of (item, closest date) plus a meta file, so reloading is instant.
EXPIRATION_LISTS_DIR = DATA_DIR / "expiration_lists"
EXPIRATION_SLOTS = [("list_1", "exp_slot_1"), ("list_2", "exp_slot_2")]


def migrate_legacy_expiration_list() -> None:
    """The single list saved by earlier versions becomes the first box's list."""
    if not EXPIRATION_LIST_PATH.exists():
        return
    EXPIRATION_LISTS_DIR.mkdir(parents=True, exist_ok=True)
    if not (EXPIRATION_LISTS_DIR / "list_1.csv").exists():
        try:
            dates, tab = expiration_matcher.load_expiration_map_any_tab(str(EXPIRATION_LIST_PATH))
        except Exception:
            return
        _write_expiration_list("list_1", dates, tab, "", EXPIRATION_LIST_PATH.stat().st_mtime)
    EXPIRATION_LIST_PATH.unlink(missing_ok=True)


def _write_expiration_list(slot: str, dates: dict, tab: str, filename: str, uploaded: float, prefix: str = "") -> None:
    EXPIRATION_LISTS_DIR.mkdir(parents=True, exist_ok=True)
    with open(EXPIRATION_LISTS_DIR / f"{slot}.csv", "w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle)
        writer.writerow(["item", "date"])
        writer.writerows((key, date.date().isoformat()) for key, date in dates.items())
    (EXPIRATION_LISTS_DIR / f"{slot}.json").write_text(json.dumps({
        "filename": filename, "uploaded": uploaded, "items": len(dates), "tab": tab, "prefix": prefix,
    }))


def list_expiration_lists() -> list[dict]:
    """Every list that has a file in its box: {id, filename, uploaded (epoch), items, tab, path}."""
    migrate_legacy_expiration_list()
    lists = []
    for slot, _label in EXPIRATION_SLOTS:
        meta_path, path = EXPIRATION_LISTS_DIR / f"{slot}.json", EXPIRATION_LISTS_DIR / f"{slot}.csv"
        if meta_path.exists() and path.exists():
            try:
                lists.append({**json.loads(meta_path.read_text()), "id": slot, "path": path})
            except (json.JSONDecodeError, OSError):
                continue
    return lists


def save_expiration_list(file_bytes: bytes, filename: str, slot: str, add_s: bool = False) -> tuple[int, str]:
    """Reads the workbook (from whichever tab has item codes + expiration dates) and stores it in the given
    box, replacing what it held. add_s: this distributor's list leaves off the S the invoices carry, so every
    code is read as S + code. Raises MatcherError for a file with no usable tab. Returns (items, tab)."""
    dates, tab = expiration_matcher.load_expiration_map_any_tab(io.BytesIO(file_bytes))
    if add_s:
        dates = expiration_matcher.add_item_prefix(dates, "S")
    _write_expiration_list(slot, dates, tab, filename, time.time(), "S" if add_s else "")
    return len(dates), tab


def remove_expiration_list(slot: str) -> None:
    for suffix in (".csv", ".json"):
        (EXPIRATION_LISTS_DIR / f"{slot}{suffix}").unlink(missing_ok=True)


@st.cache_resource
def _merged_expiration_map(signature: tuple):
    """Every active list in one map. An item in more than one list - or listed several times - keeps its
    closest expiration date."""
    maps = []
    for lst in list_expiration_lists():
        with open(lst["path"], newline="", encoding="utf-8") as handle:
            maps.append({row["item"].upper(): datetime.datetime.fromisoformat(row["date"]) for row in csv.DictReader(handle)})
    return expiration_matcher.merge_expiration_maps(maps)


def cached_expiration_map():
    """None when no list is loaded. Cached until a list file changes."""
    lists = list_expiration_lists()
    if not lists:
        return None
    return _merged_expiration_map(tuple((l["id"], l["path"].stat().st_mtime_ns) for l in lists))


# --- background extraction jobs ---
# Extraction runs in a server-side thread, NOT inside the browser session's script run - a
# dropped connection (screen saver, closed tab, laptop sleep) tears down the session and used
# to kill the run mid-flight. Each job's photos, status, and results live on disk, so a job
# survives any browser disconnect, and one interrupted by a server restart can be resumed from
# its saved photos. Progress is a small in-memory registry shared across all sessions.

JOBS_DIR = DATA_DIR / "jobs"
JOB_RETENTION_SECONDS = 7 * 24 * 3600
MAX_CONCURRENT_PHOTOS = 5  # global across ALL jobs - bounds memory/API load when batches overlap


@st.cache_resource
def get_job_runtime() -> dict:
    return {
        "executor": ThreadPoolExecutor(max_workers=MAX_CONCURRENT_PHOTOS),
        "progress": {},
        "lock": threading.Lock(),
    }


def job_dir_for(job_id: str) -> Path:
    return JOBS_DIR / job_id


def read_job_meta(job_id: str) -> dict | None:
    try:
        return json.loads((job_dir_for(job_id) / "job.json").read_text())
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        return None


def write_job_meta(job_id: str, meta: dict) -> None:
    path = job_dir_for(job_id) / "job.json"
    tmp = path.with_suffix(".json.tmp")
    tmp.write_text(json.dumps(meta))
    os.replace(tmp, path)


def run_extraction_job(job_id: str, runtime: dict, item_memory: dict, item_catalog: dict, learned: dict) -> None:
    """Worker thread body. Must never touch st.* - there is no browser session attached."""
    job_dir = job_dir_for(job_id)
    meta = read_job_meta(job_id) or {}
    all_items, debug_rows, errors = [], [], []

    def process_photo(photo: dict):
        data = (job_dir / "photos" / photo["file"]).read_bytes()
        if photo["name"].lower().endswith(PDF_EXTENSIONS):
            items, debug_info, crops = extract_from_pdf(photo["name"], data, item_catalog, learned)
        else:
            items, debug_info, crops = extract_from_image(photo["name"], data, item_memory, item_catalog, learned)
        save_review_crops(job_dir, "results", crops)  # written now, not held in memory until the whole order is done
        return items, debug_info

    try:
        futures = {runtime["executor"].submit(process_photo, p): p["name"] for p in meta["photos"]}
        for future in as_completed(futures):
            name = futures[future]
            try:
                items, debug_info = future.result()
                all_items.extend(items)
                debug_rows.append(debug_info)
            except Exception as e:
                errors.append(f"{name}: {e}")
            with runtime["lock"]:
                progress = runtime["progress"].setdefault(job_id, {"done": 0, "total": len(meta["photos"])})
                progress["done"] += 1
                progress["last"] = name
        all_items = resolve_duplicate_item_codes(all_items)
        prune_review_crops(job_dir, "results", all_items)
        save_pending_batch(
            job_dir, "results", all_items, {},
            {"debug_rows": debug_rows, "num_photos": len(meta["photos"]), "errors": errors},
        )
        meta["status"] = "done"
        meta["po_numbers"] = list(dict.fromkeys(
            po for po in (str(row.get("po_number", "")).strip() for row in debug_rows) if po
        ))
        shutil.rmtree(job_dir / "photos", ignore_errors=True)
    except Exception as e:
        meta["status"] = "failed"
        meta["error"] = str(e)
    write_job_meta(job_id, meta)


def launch_job_thread(job_id: str) -> None:
    runtime = get_job_runtime()
    meta = read_job_meta(job_id) or {}
    with runtime["lock"]:
        runtime["progress"][job_id] = {"done": 0, "total": len(meta.get("photos", []))}
    catalog, learned = cached_catalog_and_learned()  # the big multi-tab catalog takes seconds to parse - reuse it
    threading.Thread(
        target=run_extraction_job,
        args=(job_id, runtime, load_item_memory(), catalog, learned),
        daemon=True,
    ).start()


def cleanup_old_jobs() -> None:
    if not JOBS_DIR.exists():
        return
    cutoff = time.time() - JOB_RETENTION_SECONDS
    for d in JOBS_DIR.iterdir():
        meta = read_job_meta(d.name) if d.is_dir() else None
        if meta and meta.get("status") != "processing" and meta.get("created", 0) < cutoff:
            shutil.rmtree(d, ignore_errors=True)


def start_extraction_job(files_payload: list[tuple[str, bytes]], customer: str, detected_name: str = "") -> str:
    cleanup_old_jobs()
    job_id = f"{now_est().strftime('%Y%m%d_%H%M%S')}_{os.urandom(3).hex()}"
    photos_dir = job_dir_for(job_id) / "photos"
    photos_dir.mkdir(parents=True, exist_ok=True)
    photos = []
    for idx, (name, data) in enumerate(files_payload):
        saved = f"{idx:03d}_{safe_filename(name)}"
        (photos_dir / saved).write_bytes(data)
        photos.append({"file": saved, "name": name})
    write_job_meta(job_id, {
        "job_id": job_id, "customer": customer, "detected_name": detected_name, "created": time.time(),
        "created_label": now_est().strftime("%b %d %I:%M %p"), "status": "processing", "photos": photos,
    })
    launch_job_thread(job_id)
    return job_id


def list_jobs(limit: int = 10, open_only: bool = False) -> list[dict]:
    """Newest first. open_only=True hides committed jobs - those are already in the usage
    report, so the main screen only needs orders still waiting on the user."""
    if not JOBS_DIR.exists():
        return []
    jobs = []
    for d in sorted((p for p in JOBS_DIR.iterdir() if p.is_dir()), key=lambda p: p.name, reverse=True):
        meta = read_job_meta(d.name)
        if meta and not (open_only and meta.get("status") == "committed"):
            jobs.append(meta)
        if len(jobs) >= limit:
            break
    return jobs


def dismiss_job(job_id: str) -> None:
    shutil.rmtree(job_dir_for(job_id), ignore_errors=True)


def job_display_status(meta: dict) -> str:
    """'processing' only if a live worker actually exists - a job marked processing on disk
    with no in-memory progress entry was orphaned by a server restart."""
    status = meta.get("status", "failed")
    if status == "processing" and meta["job_id"] not in get_job_runtime()["progress"]:
        return "interrupted"
    return status


def reset_review_widgets() -> None:
    # review widgets are keyed by review_id, which repeats across jobs that share photo
    # filenames - clear leftovers so one job's review state can't leak into the next
    for key in [k for k in st.session_state.keys() if k.startswith(("hw_", "ignore_", "itemno_", "manual_upload"))]:
        del st.session_state[key]
    for key in ("review_overrides", "review_draft", "_draft_saved", "dismiss_pending"):
        st.session_state.pop(key, None)


def clear_loaded_order() -> None:
    reset_review_widgets()
    for key in ("results", "debug_rows", "num_photos", "job_errors", "review_crops", "review_customer",
                "loaded_job_id", "review_committed", "report_logged", "auto_downloaded"):
        st.session_state.pop(key, None)


def load_job_into_session(job_id: str) -> None:
    meta = read_job_meta(job_id) or {}
    job_dir = job_dir_for(job_id)
    batches = list_pending_batches(job_dir)
    batch = batches[0] if batches else {"items": [], "stats": {}}
    items, stats = batch["items"], batch["stats"]
    review_crops = {}
    for item in items:
        rid = item.get("review_id")
        if (item.get("needs_review") or is_suspiciously_high(item.get("handwritten_number"))) and rid:
            small = load_pending_crop(job_dir, "results", rid)
            full = load_pending_crop(job_dir, "results", rid, variant="full")
            if small and full:
                review_crops[rid] = {"small": small, "full": full}
    reset_review_widgets()
    st.session_state["review_draft"] = load_review_draft(job_id)  # edits made before a reload/restart
    st.session_state["results"] = items
    st.session_state["debug_rows"] = stats.get("debug_rows", [])
    st.session_state["num_photos"] = stats.get("num_photos", 0)
    st.session_state["job_errors"] = stats.get("errors", [])
    st.session_state["review_crops"] = review_crops
    st.session_state["review_customer"] = meta.get("customer")
    st.session_state["loaded_job_id"] = job_id
    st.session_state["review_committed"] = False
    st.session_state["report_logged"] = False
    st.session_state["auto_downloaded"] = False


def finish_job(job_id: str | None) -> None:
    """Called at commit: the export is done, so free the (large) saved crops and mark it finished."""
    meta = read_job_meta(job_id) if job_id else None
    if not meta:
        return
    meta["status"] = "committed"
    write_job_meta(job_id, meta)
    delete_pending_batch(job_dir_for(job_id), "results")


# --- folder-watch processing ---


def list_image_files(directory: Path) -> list[Path]:
    return sorted(p for p in directory.iterdir() if p.is_file() and p.suffix.lower() in (".jpg", ".jpeg", ".png"))


def folder_signature(files: list[Path]) -> tuple:
    return tuple((p.name, p.stat().st_size) for p in files)


def process_customer_batch(sv_code: str, paths: dict, area) -> None:
    input_dir, processed_dir, output_dir, base = paths["input"], paths["processed"], paths["output"], paths["base"]
    image_files = list_image_files(input_dir)

    area.info(t("detected_working", sv=sv_code, n=len(image_files)))
    progress = area.progress(0.0, text=t("starting"))

    all_items = []
    all_review_crops = {}
    all_debug_info = []
    failures = []
    total = len(image_files)
    done = 0
    item_memory = load_item_memory()
    item_catalog = load_item_catalog()
    learned_associations = load_learned_associations()
    with ThreadPoolExecutor(max_workers=min(5, total)) as executor:
        futures = {
            executor.submit(extract_from_image, p.name, p.read_bytes(), item_memory, item_catalog, learned_associations): p
            for p in image_files
        }
        for future in as_completed(futures):
            path = futures[future]
            done += 1
            try:
                items, photo_debug_info, review_crops = future.result()
            except Exception as e:
                failures.append(f"{path.name}: {e}")
                progress.progress(done / total, text=t("failed_photo", name=path.name, done=done, total=total))
                continue
            all_items.extend(items)
            all_review_crops.update(review_crops)
            all_debug_info.append(photo_debug_info)
            dest = processed_dir / path.name
            if dest.exists():
                dest = processed_dir / f"{path.stem}_{int(time.time())}{path.suffix}"
            shutil.move(str(path), str(dest))
            progress.progress(done / total, text=t("finished_photo", done=done, total=total, name=path.name))

    progress.progress(1.0, text=t("done_text"))

    succeeded = total - len(failures)
    all_items = resolve_duplicate_item_codes(all_items)
    flagged_count = sum(1 for item in all_items if item.get("needs_review"))
    timestamp = now_est().strftime("%Y%m%d_%H%M%S")
    stats = {
        "num_photos": succeeded,
        "no_escalation": sum(d.get("no_escalation_needed", 0) for d in all_debug_info),
        "resolved_by_premium": sum(d.get("resolved_by_premium", 0) for d in all_debug_info),
        "cheap_calls": sum(d.get("cheap_model_calls", 0) for d in all_debug_info),
        "disagreements": sum(d.get("disagreements_to_premium", 0) for d in all_debug_info),
        "disagreements_resolved": sum(d.get("disagreements_resolved", 0) for d in all_debug_info),
        "rows_found": len(all_items),
    }

    if all_items and flagged_count:
        batch_id = f"{sv_code}_order_{timestamp}"
        save_pending_batch(base, batch_id, all_items, all_review_crops, stats)
        area.warning(t("flagged_warning", sv=sv_code, done=succeeded, n=len(all_items), m=flagged_count))
    elif all_items:
        df = to_export_df(all_items)
        out_path = output_dir / f"{sv_code}_order_{timestamp}.csv"
        df.to_csv(out_path, index=False)
        log_batch_report(
            sv_code, f"{sv_code}_order_{timestamp}", stats["num_photos"],
            stats["no_escalation"], stats["resolved_by_premium"], 0, 0, 0,
            rows_found=stats["rows_found"], cheap_model_calls=stats["cheap_calls"],
            disagreements_to_premium=stats["disagreements"], disagreements_resolved=stats["disagreements_resolved"],
        )
        area.success(t("clean_success", sv=sv_code, done=succeeded, n=len(all_items), name=out_path.name))
    else:
        area.success(t("none_found", sv=sv_code, done=succeeded))
    if failures:
        area.error(t("photos_failed", sv=sv_code, n=len(failures), list="; ".join(failures)))


def check_and_process_customer(parent: Path, sv_code: str, area) -> None:
    """Ensures this customer's folders exist, waits for Input to settle (unchanged across one
    full poll cycle) before processing, so photos dropped a few seconds apart land in one batch."""
    paths = sv_paths(parent, sv_code)
    for d in (paths["input"], paths["processed"], paths["output"]):
        d.mkdir(parents=True, exist_ok=True)

    files = list_image_files(paths["input"])
    sig_key = f"watch_last_signature_{sv_code}"
    if not files:
        st.session_state[sig_key] = None
        return

    signature = folder_signature(files)
    if signature == st.session_state.get(sig_key):
        st.session_state[sig_key] = None
        process_customer_batch(sv_code, paths, area)
    else:
        st.session_state[sig_key] = signature
        area.caption(t("settling", sv=sv_code, n=len(files)))


SV_STATUS_STYLE = {
    "yellow": ("#fff3cd", "#664d03", "⏳"),
    "red": ("#f8d7da", "#842029", "⚠️"),
    "blue": ("#cfe2ff", "#084298", "🔵"),
    "green": ("#d4edda", "#0f5132", "✅"),
}


def get_sv_status(parent: Path, sv_code: str) -> dict:
    paths = sv_paths(parent, sv_code)
    input_files = list_image_files(paths["input"]) if paths["input"].exists() else []
    pending_flagged = count_pending_flagged(paths["base"]) if paths["base"].exists() else 0
    if input_files:
        return {"status": "yellow", "detail": t("sv_in_progress", n=len(input_files)), "pending_flagged": pending_flagged}
    if pending_flagged:
        return {"status": "red", "detail": t("sv_need_review", n=pending_flagged), "pending_flagged": pending_flagged}
    if paths["output"].exists():
        today = today_est()
        # check actual last-modified date, not the timestamp in the filename - a batch flagged
        # yesterday but reviewed/committed today should count as processed TODAY, not yesterday
        for f in paths["output"].glob(f"{sv_code}_order_*.csv"):
            if est_from_epoch(f.stat().st_mtime).date() == today:
                return {"status": "blue", "detail": t("sv_done_today"), "pending_flagged": 0}
    return {"status": "green", "detail": t("sv_up_to_date"), "pending_flagged": 0}


def render_sv_pane(parent: Path, sv_code: str, status: dict, area) -> None:
    bg, fg, icon = SV_STATUS_STYLE[status["status"]]
    area.markdown(
        f'<div style="background-color:{bg};color:{fg};padding:10px 16px;border-radius:6px;'
        f'font-weight:600;margin-top:10px;">{icon} {sv_code} — {status["detail"]}</div>',
        unsafe_allow_html=True,
    )

    if status["status"] != "red":
        return  # nothing actionable to show for yellow (still working), blue, or green

    paths = sv_paths(parent, sv_code)
    base, output_dir = paths["base"], paths["output"]
    with area.expander(t("review_sv", sv=sv_code), expanded=True):
        for batch in list_pending_batches(base):
            batch_id = batch["batch_id"]
            batch_items = batch["items"]
            batch_flagged = [item for item in batch_items if item.get("needs_review")]
            st.markdown(t("batch_line", id=batch_id, n=len(batch_items), m=len(batch_flagged)))
            for item in batch_flagged:
                review_id = item.get("review_id")
                crop_img = load_pending_crop(base, batch_id, review_id) if review_id else None
                full_img = load_pending_crop(base, batch_id, review_id, variant="full") if review_id else None
                render_review_row(item, review_id, crop_img, full_img)

            resolved_items = apply_review_overrides(batch_items)
            # a review-time item_no correction can create a NEW duplicate that didn't exist
            # at extraction time - re-check before export, not just once up front
            resolved_items = resolve_duplicate_item_codes(resolved_items)
            reviewed_ids = {item.get("review_id") for item in batch_flagged}
            high_items = [i for i in find_high_value_items(resolved_items) if i.get("review_id") not in reviewed_ids]

            if high_items:
                ready = render_qty_confirmation_gate(
                    high_items, key_prefix=f"{sv_code}_{batch_id}",
                    crop_for=lambda it, b=base, bid=batch_id: load_pending_crop(b, bid, it["review_id"]) if it.get("review_id") else None,
                )
            else:
                ready = st.button(t("commit_output"), key=f"commit_{sv_code}_{batch_id}")

            if ready:
                record_review_outcomes(batch_flagged)
                record_catalog_learning(resolved_items)
                agreed, disagreed = tally_human_agreement(batch_flagged)
                batch_stats = batch.get("stats") or {}
                output_dir.mkdir(parents=True, exist_ok=True)
                if resolved_items:
                    out_df = to_export_df(resolved_items)
                    out_path = output_dir / f"{batch_id}.csv"
                    out_df.to_csv(out_path, index=False)
                    st.success(t("saved_file", name=out_path.name, n=len(resolved_items)))
                else:
                    st.info(t("all_ignored"))
                log_batch_report(
                    sv_code, batch_id, batch_stats.get("num_photos", 0),
                    batch_stats.get("no_escalation", 0), batch_stats.get("resolved_by_premium", 0),
                    len(batch_flagged), agreed, disagreed,
                    rows_found=batch_stats.get("rows_found", 0), cheap_model_calls=batch_stats.get("cheap_calls", 0),
                    disagreements_to_premium=batch_stats.get("disagreements", 0),
                    disagreements_resolved=batch_stats.get("disagreements_resolved", 0),
                )
                delete_pending_batch(base, batch_id)
                st.rerun()


@st.fragment(run_every=WATCH_POLL_SECONDS, parallel=True)
def customer_pane(parent: Path, sv_code: str):
    """Each customer gets its OWN fragment, independently scheduled and independently rerun.
    This is what lets you review/commit SV3's exceptions while SV9 is still being processed -
    a shared/sequential loop would block all interaction until the whole pass finished.

    Active scanning is gated by the watch toggle, but the pane itself never is - existing
    pending reviews must stay visible and actionable even when watching is paused/off."""
    area = st.container()
    if st.session_state.get("watch_enabled"):
        check_and_process_customer(parent, sv_code, area)
    render_sv_pane(parent, sv_code, get_sv_status(parent, sv_code), area)


def customer_batches_section():
    if "parent_folder_path" not in st.session_state:
        st.session_state["parent_folder_path"] = load_saved_parent_folder()

    st.text_input(
        t("parent_folder"),
        key="parent_folder_path",
        placeholder=r"D:\Milagro\A G S\Proyecto AGS",
        help=t("parent_folder_help"),
        on_change=save_parent_folder,
    )
    watching = st.toggle(t("watch_toggle"), key="watch_enabled")

    if not watching:
        st.caption(t("not_watching"))

    parent_path = st.session_state.get("parent_folder_path", "").strip()
    if not parent_path:
        st.warning(t("enter_parent"))
        return

    parent = Path(parent_path)
    if not parent.exists():
        st.error(t("folder_missing", path=parent_path))
        return

    for sv_code in SV_CODES:
        customer_pane(parent, sv_code)


@st.fragment(run_every=WATCH_POLL_SECONDS)
def exception_banner():
    parent_path = st.session_state.get("parent_folder_path", "").strip()
    if not parent_path:
        return
    parent = Path(parent_path)
    if not parent.exists():
        return
    total_flagged = sum(
        count_pending_flagged(sv_paths(parent, sv_code)["base"])
        for sv_code in SV_CODES
        if sv_paths(parent, sv_code)["base"].exists()
    )
    if total_flagged:
        st.error(t("banner_flagged", n=total_flagged))


# ============================== page layout ==============================

if not CLOUD_MODE:
    if "parent_folder_path" not in st.session_state:
        st.session_state["parent_folder_path"] = load_saved_parent_folder()
    exception_banner()

if CLOUD_MODE:
    tab_upload, tab_expiration, tab_catalog, tab_reports, tab_settings = st.tabs(
        [t("tab_upload"), t("tab_expiration"), t("tab_catalog"), t("tab_reports"), t("tab_settings")],
        key="main_tabs",
    )
    tab_batches = None
else:
    tab_upload, tab_expiration, tab_catalog, tab_batches, tab_reports, tab_settings = st.tabs(
        [t("tab_upload"), t("tab_expiration"), t("tab_catalog"), t("tab_batches"), t("tab_reports"), t("tab_settings")],
        key="main_tabs",
    )


def job_card_html(
    kind: str, customer: str, n_photos: int, when: str, done: int = 0, total: int = 0,
    detected_name: str = "", po_numbers: list | None = None,
) -> str:
    # who the order is for: the dropdown choice, plus the company name printed on the PDF when it adds
    # information (i.e. the order was filed under an SV code), plus the customer's own PO number
    parts = [display_customer(customer)]
    if detected_name and normalize_catalog_text(detected_name) != normalize_catalog_text(customer):
        parts.append(detected_name)
    if po_numbers:
        parts.append(t("job_po", po=", ".join(po_numbers)))
    parts += [t("job_photos", n=n_photos), when]
    title = " · ".join(html_escape(part) for part in parts)
    if kind == "processing":
        pct = int(100 * done / max(total, 1))
        return (
            f'<div class="job-card processing"><div class="job-status">⏳ {t("status_processing")}</div>'
            f'<div class="job-title">{title}</div>'
            f'<div class="job-bar"><div class="job-bar-fill" style="width:{pct}%"></div></div>'
            f'<div class="job-sub">{t("job_progress", done=done, total=total)}</div></div>'
        )
    return (
        f'<div class="job-card ready"><div class="job-status">✅ {t("status_ready")}</div>'
        f'<div class="job-title">{title}</div></div>'
    )


def render_dismiss_control(job_id: str, scope: str) -> None:
    """Small red Dismiss button with a one-step confirmation - it deletes the order's photos and
    saved results for good, reviewed or not, so an accidental click must not be enough."""
    if st.session_state.get("dismiss_pending") != job_id:
        if st.button(t("dismiss"), key=f"dismiss_{scope}_{job_id}"):
            st.session_state["dismiss_pending"] = job_id
            st.rerun()
        return
    st.warning(t("dismiss_confirm"))
    if st.button(t("dismiss_yes"), key=f"dismiss_yes_{scope}_{job_id}"):
        dismiss_job(job_id)
        if st.session_state.get("loaded_job_id") == job_id:
            clear_loaded_order()
        st.session_state.pop("dismiss_pending", None)
        st.rerun()
    if st.button(t("dismiss_no"), key=f"keep_{scope}_{job_id}"):
        st.session_state.pop("dismiss_pending", None)
        st.rerun()


def render_jobs_panel() -> None:
    """Only orders still waiting on the user: processing (dark orange), ready to review (dark
    green), or needing attention. Committed orders are already in the usage report, and the
    order currently open for review is already on screen below, so neither is listed here."""
    loaded = st.session_state.get("loaded_job_id")
    jobs = [m for m in list_jobs(open_only=True) if m["job_id"] != loaded]
    if not jobs:
        return
    st.subheader(t("jobs_title"))
    st.caption(t("jobs_caption"))
    progress_registry = get_job_runtime()["progress"]
    for meta in jobs:
        job_id = meta["job_id"]
        status = job_display_status(meta)
        total = len(meta.get("photos", [])) or meta.get("total", 0)
        when = format_job_time(meta.get("created", time.time()))
        customer = meta.get("customer", "?")
        detected_name = meta.get("detected_name", "")
        if status == "processing":
            prog = progress_registry.get(job_id, {"done": 0, "total": total})
            st.markdown(
                job_card_html("processing", customer, total, when, prog["done"], prog["total"], detected_name),
                unsafe_allow_html=True,
            )
        elif status == "done":
            card_col, button_col = st.columns([3.2, 1.4], vertical_alignment="center")
            with card_col:
                st.markdown(
                    job_card_html("ready", customer, total, when, detected_name=detected_name, po_numbers=meta.get("po_numbers")),
                    unsafe_allow_html=True,
                )
            with button_col:
                if st.button(t("open_review"), key=f"open_{job_id}", use_container_width=True):
                    load_job_into_session(job_id)
                    st.rerun()
                render_dismiss_control(job_id, "card")
        else:  # interrupted or failed - needs the user's attention
            with st.container(border=True):
                st.markdown(f"**{display_customer(customer)}** · {t('job_photos', n=total)} · {when}")
                st.caption(
                    t("job_interrupted") if status == "interrupted"
                    else t("job_failed", error=meta.get("error", "unknown error"))
                )
                restart_col, dismiss_col = st.columns(2)
                with restart_col:
                    if (job_dir_for(job_id) / "photos").exists() and st.button(t("restart"), key=f"restart_{job_id}"):
                        meta["status"] = "processing"
                        meta.pop("error", None)
                        write_job_meta(job_id, meta)
                        launch_job_thread(job_id)
                        st.rerun()
                with dismiss_col:
                    if st.button(t("dismiss"), key=f"dismiss_{job_id}"):
                        dismiss_job(job_id)
                        st.rerun()


with tab_upload:
    nonce = st.session_state.get("uploader_nonce", 0)
    if st.session_state.get("job_started_notice"):
        st.success(st.session_state.pop("job_started_notice"))
    uploaded_files = st.file_uploader(
        t("drop_photos"),
        type=["jpg", "jpeg", "png", "pdf"],
        accept_multiple_files=True,
        key=f"uploader_{nonce}",
    )

    # A PDF is a typed purchase order, not a photo of handwriting - its own text names the customer. That
    # name is never one of the fixed SV1-SV13 codes, so it can only go in the dropdown once a human has
    # explicitly confirmed adding it (never silently) - from then on it is its own permanent option and
    # pre-selects itself. Nothing here runs the extraction itself, only a quick name lookup.
    custom_customers = load_custom_customers()
    pdf_file = next((f for f in (uploaded_files or []) if f.name.lower().endswith(".pdf")), None)
    if pdf_file is not None:
        cache_key = f"pdf_detect_{nonce}"
        sig = (pdf_file.name, pdf_file.size)
        cached = st.session_state.get(cache_key)
        if cached is None or cached.get("sig") != sig:
            try:
                pdf_text = extract_pdf_text(pdf_file.getvalue())
            except Exception:
                pdf_text = ""
            has_text = len(pdf_text.strip()) >= 20
            cached = {
                "sig": sig, "has_text": has_text,
                "name": detect_pdf_customer_name(pdf_text) if has_text else "",
            }
            st.session_state[cache_key] = cached
        if not cached["has_text"]:
            st.caption(t("pdf_no_text"))
        elif cached["name"]:
            detected_name = cached["name"]
            existing = find_custom_customer(detected_name, custom_customers)
            # The selectbox below registers its key in session_state (as None) the moment it is first
            # drawn - which happens on every page load, before any file is even uploaded - so checking
            # "not in session_state" is never a safe way to ask "has nothing been picked yet". Checking
            # for None instead means: pre-fill only while the box is still at its untouched placeholder,
            # never overwrite an actual choice the human already made.
            box_untouched = st.session_state.get(f"upload_customer_{nonce}") is None
            if existing:
                if box_untouched:
                    st.session_state[f"upload_customer_{nonce}"] = existing
                st.caption(t("pdf_customer_detected", name=existing))
            else:
                st.warning(t("pdf_customer_new", name=detected_name))
                if st.button(t("pdf_add_customer", name=detected_name), key=f"add_customer_{nonce}", use_container_width=True):
                    add_custom_customer(detected_name)
                    st.session_state[f"upload_customer_{nonce}"] = detected_name
                    st.session_state["customer_added_notice"] = t("pdf_customer_added", name=detected_name)
                    st.rerun()

    if st.session_state.get("customer_added_notice"):
        st.success(st.session_state.pop("customer_added_notice"))

    upload_customer = st.selectbox(
        t("customer"),
        SV_CODES + custom_customers + ["Other Customer"],
        key=f"upload_customer_{nonce}",
        index=None,
        placeholder=t("select_customer"),
        format_func=display_customer,
        help=t("customer_help_cloud") if CLOUD_MODE else t("customer_help_local"),
    )

    if uploaded_files and not upload_customer:
        st.warning(t("select_customer_warning"))

    ready_to_go = bool(uploaded_files and upload_customer)
    go_clicked = st.button(t("go_process"), key="go_process", disabled=not ready_to_go, use_container_width=True)
    if not ready_to_go:
        st.caption(t("go_hint"))

    if go_clicked and ready_to_go:
        if st.session_state.get("report_logged"):
            clear_loaded_order()  # the previous order is already committed - don't leave it on screen
        start_extraction_job(
            [(f.name, f.getvalue()) for f in uploaded_files], upload_customer,
            (st.session_state.get(f"pdf_detect_{nonce}") or {}).get("name", ""),
        )
        st.session_state["uploader_nonce"] = nonce + 1
        st.session_state["job_started_notice"] = t(
            "job_started", n=len(uploaded_files), customer=display_customer(upload_customer)
        )
        st.rerun()

    st.fragment(
        run_every=3 if any(job_display_status(m) == "processing" for m in list_jobs(open_only=True)) else None
    )(render_jobs_panel)()

    if "debug_rows" in st.session_state and st.session_state["debug_rows"]:
        with st.expander(t("photo_counts")):
            st.dataframe(translate_columns(pd.DataFrame(st.session_state["debug_rows"])), use_container_width=True)

    if st.session_state.get("job_errors"):
        st.warning(t("photo_problems") + "\n\n" + "\n".join(st.session_state["job_errors"]))

    if "results" in st.session_state:
        items = st.session_state["results"]
        st.subheader(t("rows_found", n=len(items)))
        st.caption(t("customer_label", name=display_customer(st.session_state.get("review_customer"))))

        flagged = [item for item in items if item.get("needs_review")]
        committed = st.session_state.get("review_committed", False) or not flagged

        if flagged and not committed:
            st.warning(t("review_needed", n=len(flagged)))
            st.caption(t("review_hint"))
            if st.session_state.get("loaded_job_id"):
                st.caption(t("draft_restored"))
            review_crops = st.session_state.get("review_crops", {})
            for item in flagged:
                review_id = item.get("review_id")
                images = review_crops.get(review_id) or {}
                render_review_row(item, review_id, images.get("small"), images.get("full"))

            loaded_job = st.session_state.get("loaded_job_id")
            save_review_draft(loaded_job, collect_review_draft(flagged))
            if st.button(t("commit_review")):
                st.session_state["review_overrides"] = collect_review_draft(flagged)
                record_review_outcomes(flagged)
                st.session_state["review_committed"] = True
                committed = True
            if loaded_job and not committed:
                render_dismiss_control(loaded_job, "review")

        if items and committed:
            resolved_items = apply_review_overrides(items)
            # a review-time item_no correction can create a NEW duplicate that didn't exist
            # at extraction time - re-check before export, not just once up front
            resolved_items = resolve_duplicate_item_codes(resolved_items)
            reviewed_ids = {item.get("review_id") for item in flagged}
            high_items = [i for i in find_high_value_items(resolved_items) if i.get("review_id") not in reviewed_ids]

            show_results = True
            if high_items:
                show_results = render_qty_confirmation_gate(
                    high_items, key_prefix="manual_upload", persist=True,
                    crop_for=lambda it: (st.session_state.get("review_crops", {}).get(it.get("review_id")) or {}).get("small"),
                )

            if not show_results:
                st.info(t("confirm_qty_first"))
            else:
                if not st.session_state.get("report_logged"):
                    agreed, disagreed = tally_human_agreement(flagged)
                    debug_rows_data = st.session_state.get("debug_rows", [])
                    chosen = st.session_state.get("review_customer")
                    log_batch_report(
                        chosen,
                        f"{chosen}_order_{now_est().strftime('%Y%m%d_%H%M%S')}",
                        st.session_state.get("num_photos", 0),
                        sum(d.get("no_escalation_needed", 0) for d in debug_rows_data),
                        sum(d.get("resolved_by_premium", 0) for d in debug_rows_data),
                        len(flagged), agreed, disagreed,
                        rows_found=len(items),
                        cheap_model_calls=sum(d.get("cheap_model_calls", 0) for d in debug_rows_data),
                        disagreements_to_premium=sum(d.get("disagreements_to_premium", 0) for d in debug_rows_data),
                        disagreements_resolved=sum(d.get("disagreements_resolved", 0) for d in debug_rows_data),
                    )
                    record_catalog_learning(resolved_items)
                    finish_job(st.session_state.get("loaded_job_id"))
                    st.session_state["report_logged"] = True

                df = to_export_df(resolved_items)
                edited_df = st.data_editor(
                    df, num_rows="dynamic", use_container_width=True,
                    column_config={c: st.column_config.Column(column_label(c)) for c in df.columns},
                )

                chosen_customer = st.session_state.get("review_customer")
                # a customer can now be a real typed company name (from a PDF), not just a fixed SV code -
                # safe_filename keeps it filesystem-safe without changing what's shown on screen
                customer_for_filename = safe_filename(chosen_customer or "")
                po_suffix = pdf_filename_suffix(st.session_state.get("debug_rows", []))
                timestamp = now_est().strftime("%Y%m%d_%H%M%S")
                base_filename = f"{customer_for_filename}{po_suffix}_order_{timestamp}"

                csv_bytes = edited_df.to_csv(index=False).encode("utf-8")
                excel_buffer = io.BytesIO()
                edited_df.to_excel(excel_buffer, index=False, engine="openpyxl")

                upload_filename = f"{customer_for_filename}{po_suffix} For Upload {today_est().strftime('%Y-%m-%d')}.xlsx"
                upload_buffer = io.BytesIO()
                build_upload_dataframe(edited_df).to_excel(upload_buffer, index=False, engine="openpyxl")

                parent_path = st.session_state.get("parent_folder_path", "").strip()
                if parent_path and Path(parent_path).exists():
                    output_dir = sv_paths(Path(parent_path), chosen_customer)["output"]
                    output_dir.mkdir(parents=True, exist_ok=True)
                    saved_path = output_dir / f"{base_filename}.csv"
                    saved_path.write_bytes(csv_bytes)
                    st.caption(t("also_saved", path=saved_path))

                if not st.session_state.get("auto_downloaded"):
                    trigger_browser_download([
                        (excel_buffer.getvalue(), f"{base_filename}.xlsx", XLSX_MIME),
                        (upload_buffer.getvalue(), upload_filename, XLSX_MIME),
                    ])
                    st.session_state["auto_downloaded"] = True

                col1, col2, col3 = st.columns(3)
                with col1:
                    st.download_button(t("dl_csv"), csv_bytes, f"{base_filename}.csv", "text/csv")
                with col2:
                    st.download_button(t("dl_excel_again"), excel_buffer.getvalue(), f"{base_filename}.xlsx", XLSX_MIME)
                with col3:
                    st.download_button(t("dl_upload_again"), upload_buffer.getvalue(), upload_filename, XLSX_MIME)

                st.success(t("order_finished", a=f"{base_filename}.xlsx", b=upload_filename))
                if st.button(t("close_order"), key="close_order"):
                    clear_loaded_order()
                    st.rerun()
        elif not items:
            st.info(t("no_rows"))
            if st.button(t("close_order"), key="close_empty_order"):
                finish_job(st.session_state.get("loaded_job_id"))  # nothing to commit, so retire it here
                clear_loaded_order()
                st.rerun()

with tab_expiration:
    # Self-contained: no item_catalog.xlsx, no to_export_df, no vision model, no job system.
    # See the "--- Expiration Date Updater ---" backend section and expiration_matcher.py.
    st.caption(t("exp_caption"))

    st.subheader(t("exp_list_header"))
    st.caption(t("exp_lists_caption"))
    exp_lists_by_slot = {lst["id"]: lst for lst in list_expiration_lists()}
    exp_slot_states = {}
    for (slot, label_key), column in zip(EXPIRATION_SLOTS, st.columns(len(EXPIRATION_SLOTS))):
        exp_list = exp_lists_by_slot.get(slot)
        age_days = (time.time() - exp_list["uploaded"]) / 86400 if exp_list else 0
        exp_slot_states[slot] = (
            "empty" if exp_list is None else ("stale" if age_days > EXP_LIST_STALE_DAYS else "fresh")
        )
        with column, st.container(border=True):
            st.markdown(f"#### {t(label_key)}")
            with st.container(key=f"exp_status_{slot}"):  # equal height, so the two boxes line up
                if exp_list is None:
                    st.info(t("exp_slot_empty"))
                else:
                    loaded_line = t(
                        "exp_list_loaded", n=exp_list["items"], when=format_job_time(exp_list["uploaded"]),
                        filename=exp_list["filename"] or t("catalog_filename_unknown"), tab=exp_list["tab"],
                    )
                    if exp_list.get("prefix"):
                        loaded_line += " " + t("exp_list_s_note")
                    if exp_slot_states[slot] == "stale":
                        st.warning(loaded_line + "\n\n" + t("exp_list_outdated_warning", days=int(age_days)))
                    else:
                        st.success(loaded_line)

            exp_nonce = st.session_state.get(f"exp_list_nonce_{slot}", 0)
            exp_list_upload = st.file_uploader(
                t("exp_list_replace_drop") if exp_list else t("exp_list_drop"), type=["xlsx"],
                key=f"exp_list_uploader_{slot}_{exp_nonce}",
            )
            exp_add_s = False
            if exp_list_upload:
                # a step before saving: some distributors' lists leave off the S the invoices carry
                exp_add_s = st.radio(
                    t("exp_list_s_question"), [False, True], horizontal=True, key=f"exp_list_s_{slot}_{exp_nonce}",
                    index=1 if (exp_list or {}).get("prefix") else 0,
                    format_func=lambda yes: t("exp_list_s_yes") if yes else t("exp_list_s_no"),
                )
            if exp_list_upload and st.button(
                t("exp_list_replace") if exp_list else t("exp_list_save"), key=f"save_exp_list_{slot}"
            ):
                try:
                    with st.spinner(t("exp_list_reading")):
                        save_expiration_list(exp_list_upload.getvalue(), exp_list_upload.name, slot, exp_add_s)
                except expiration_matcher.MatcherError:
                    st.error(t("exp_error_list_headers"))
                except Exception as e:
                    st.error(t("exp_error_generic", error=str(e)))
                else:
                    st.session_state[f"exp_list_nonce_{slot}"] = exp_nonce + 1
                    st.rerun()

            if exp_list is not None:
                if st.session_state.get("remove_exp_list_pending") == slot:
                    st.warning(t("exp_list_remove_confirm"))
                    yes_col, no_col = st.columns(2)
                    with yes_col:
                        if st.button(t("catalog_remove_yes"), key=f"dismiss_exp_list_yes_{slot}"):
                            remove_expiration_list(slot)
                            st.session_state.pop("remove_exp_list_pending", None)
                            st.rerun()
                    with no_col:
                        if st.button(t("clear_autocorrections_no"), key=f"keep_exp_list_{slot}"):
                            st.session_state.pop("remove_exp_list_pending", None)
                            st.rerun()
                elif st.button(t("catalog_remove"), key=f"dismiss_exp_list_{slot}"):
                    st.session_state["remove_exp_list_pending"] = slot
                    st.rerun()

    exp_map = cached_expiration_map()
    if exp_map is None:
        st.caption(t("exp_list_not_loaded"))
    else:
        st.caption(t("exp_lists_active", lists=len(exp_lists_by_slot), n=len(exp_map)))

    st.subheader(t("exp_invoice_header"))
    exp_invoice_nonce = st.session_state.get("exp_invoice_nonce", 0)
    exp_invoice_uploads = st.file_uploader(
        t("exp_invoice_uploader"), type=["xlsx"], key=f"exp_invoice_uploader_widget_{exp_invoice_nonce}",
        accept_multiple_files=True,
    )
    exp_invoice_box_state = "has_file" if exp_invoice_uploads else "empty"

    exp_ready = exp_map is not None and bool(exp_invoice_uploads)
    exp_go_clicked = st.button(t("exp_go_button"), key="exp_go_button", disabled=not exp_ready, use_container_width=True)
    if not exp_ready:
        st.caption(t("exp_go_hint"))

    if exp_go_clicked and exp_ready:
        exp_results = []
        for exp_invoice_upload in exp_invoice_uploads:
            try:
                exp_output_buffer = io.BytesIO()
                exp_stats = expiration_matcher.process_order_confirmation(
                    io.BytesIO(exp_invoice_upload.getvalue()), exp_map, exp_output_buffer, as_of=today_est()
                )
            except expiration_matcher.MatcherError:
                exp_results.append({"filename": exp_invoice_upload.name, "error": t("exp_error_invoice_headers")})
            except Exception as e:
                exp_results.append({"filename": exp_invoice_upload.name, "error": t("exp_error_generic", error=str(e))})
            else:
                exp_results.append({
                    "filename": exp_invoice_upload.name,
                    "stats": exp_stats,
                    "bytes": exp_output_buffer.getvalue(),
                })
        st.session_state["exp_results"] = exp_results

        exp_ok_now = [r for r in exp_results if "error" not in r]
        if exp_ok_now:
            trigger_browser_download([
                (r["bytes"], _expiration_stamped_filename(r["filename"]), XLSX_MIME) for r in exp_ok_now
            ])

    exp_results = st.session_state.get("exp_results")
    if exp_results:
        for exp_idx, exp_result in enumerate(exp_results):
            if exp_idx > 0:
                st.divider()
            st.markdown(f"**{exp_result['filename']}**")
            if "error" in exp_result:
                st.error(exp_result["error"])
            else:
                exp_stats = exp_result["stats"]
                st.success(t(
                    "exp_result_line",
                    matched=exp_stats["matched"], total=exp_stats["total"], not_found=exp_stats["not_found"],
                    not_found_value=expiration_matcher.NOT_FOUND_VALUE,
                ))
                st.download_button(
                    t("exp_download_button"),
                    exp_result["bytes"],
                    _expiration_stamped_filename(exp_result["filename"]),
                    XLSX_MIME,
                    key=f"exp_download_button_{exp_idx}",
                )

        if st.button(t("exp_finished_button"), key="exp_finished_button"):
            st.session_state.pop("exp_results", None)
            st.session_state["exp_invoice_nonce"] = exp_invoice_nonce + 1
            st.rerun()

    _EXP_BOX_COLORS = {
        "empty": ("#C62828", "#8E1B1B"),    # red - nothing uploaded yet
        "fresh": ("#1B5E20", "#124116"),    # dark green - uploaded and current
        "stale": ("#C75B00", "#8C3F00"),    # orange - uploaded but >7 days old
        "invoice_empty": ("#0B3A8F", "#082B6B"),  # blue - no invoice uploaded yet
    }
    exp_list_state_css = "".join(
        f"""[class*="st-key-exp_list_uploader_{slot}_"] [data-testid="stFileUploaderDropzone"] {{
        background:{_EXP_BOX_COLORS[state][0]} !important; border-color:{_EXP_BOX_COLORS[state][1]} !important;
    }}
    """ for slot, state in exp_slot_states.items()
    )
    exp_invoice_bg, exp_invoice_border = (
        _EXP_BOX_COLORS["fresh"] if exp_invoice_box_state == "has_file" else _EXP_BOX_COLORS["invoice_empty"]
    )
    st.markdown(f"""<style>
    [class*="st-key-exp_status_"] [data-testid="stAlert"] {{ min-height:10rem; }}
    [class*="st-key-exp_list_uploader_"] [data-testid="stFileUploaderDropzone"],
    [class*="st-key-exp_invoice_uploader_widget_"] [data-testid="stFileUploaderDropzone"] {{
        border-radius:8px; border:2px solid; transition:background .2s ease;
    }}
    {exp_list_state_css}
    [class*="st-key-exp_invoice_uploader_widget_"] [data-testid="stFileUploaderDropzone"] {{
        background:{exp_invoice_bg} !important; border-color:{exp_invoice_border} !important;
    }}
    [class*="st-key-exp_list_uploader_"] [data-testid="stFileUploaderDropzone"] *,
    [class*="st-key-exp_invoice_uploader_widget_"] [data-testid="stFileUploaderDropzone"] * {{
        color:#fff !important;
    }}
    [class*="st-key-exp_list_uploader_"] [data-testid="stFileUploaderDropzone"] p,
    [class*="st-key-exp_list_uploader_"] [data-testid="stFileUploaderDropzone"] span,
    [class*="st-key-exp_list_uploader_"] [data-testid="stFileUploaderDropzone"] small,
    [class*="st-key-exp_invoice_uploader_widget_"] [data-testid="stFileUploaderDropzone"] p,
    [class*="st-key-exp_invoice_uploader_widget_"] [data-testid="stFileUploaderDropzone"] span,
    [class*="st-key-exp_invoice_uploader_widget_"] [data-testid="stFileUploaderDropzone"] small {{
        font-weight:700 !important; font-size:0.95rem !important;
    }}
    [class*="st-key-exp_list_uploader_"] [data-testid="stFileUploaderDropzone"] button,
    [class*="st-key-exp_invoice_uploader_widget_"] [data-testid="stFileUploaderDropzone"] button {{
        background:rgba(255,255,255,.2) !important; border:1px solid rgba(255,255,255,.8) !important;
    }}
    [class*="st-key-exp_list_uploader_"] [data-testid="stFileChip"],
    [class*="st-key-exp_list_uploader_"] [data-testid="stFileChip"] *,
    [class*="st-key-exp_invoice_uploader_widget_"] [data-testid="stFileChip"],
    [class*="st-key-exp_invoice_uploader_widget_"] [data-testid="stFileChip"] * {{
        color:#1C2733 !important;
    }}
    [class*="st-key-exp_list_uploader_"] [data-testid="stFileChipName"],
    [class*="st-key-exp_invoice_uploader_widget_"] [data-testid="stFileChipName"] {{
        font-weight:700 !important;
    }}
    .st-key-exp_go_button button {{
        background:#1B5E20 !important; border:2px solid #124116 !important; color:#fff !important;
        min-height:3.4rem; box-shadow:0 2px 6px rgba(27,94,32,.35);
    }}
    .st-key-exp_go_button button p {{ color:#fff !important; font-size:1.1rem !important; font-weight:800 !important; letter-spacing:.06em; }}
    .st-key-exp_go_button button:hover {{ background:#154A19 !important; }}
    .st-key-exp_go_button button:disabled {{ background:#9AA3B2 !important; border-color:#8992A3 !important; box-shadow:none; cursor:not-allowed; }}
    .st-key-exp_go_button button:disabled p {{ color:#F1F3F6 !important; }}
    .st-key-exp_finished_button button {{
        background:#C62828 !important; border:2px solid #8E1B1B !important; color:#fff !important;
        min-height:3rem; box-shadow:0 2px 6px rgba(198,40,40,.35);
    }}
    .st-key-exp_finished_button button p {{ color:#fff !important; font-size:1.05rem !important; font-weight:800 !important; letter-spacing:.06em; }}
    .st-key-exp_finished_button button:hover {{ background:#A61E1E !important; }}
    </style>""", unsafe_allow_html=True)

with tab_catalog:
    st.subheader(t("catalog_title"))
    st.caption(t("catalog_caption"))

    active_by_slot = {c["id"]: c for c in list_catalogs()}
    if not active_by_slot:
        st.info(t("no_catalog"))
    # side by side, so all three catalogs are visible without scrolling
    for (slot, label_key), column in zip(CATALOG_SLOTS, st.columns(len(CATALOG_SLOTS))):
        cat = active_by_slot.get(slot)
        with column, st.container(border=True):
            st.markdown(f"#### {t(label_key)}")
            with st.container(key=f"catalog_status_{slot}"):  # equal height, so the three boxes line up
                if cat is None:
                    st.info(t("catalog_slot_empty"))
                else:
                    age_days = (time.time() - cat["uploaded"]) / 86400
                    loaded_line = t("catalog_loaded", n=cat["items"], when=format_job_time(cat["uploaded"]),
                                    filename=cat["filename"] or t("catalog_filename_unknown"))
                    if age_days > CATALOG_STALE_DAYS:
                        st.warning(loaded_line + "\n\n" + t("catalog_outdated_warning", days=int(age_days)))
                    else:
                        st.success(loaded_line)

            nonce = st.session_state.get(f"catalog_nonce_{slot}", 0)
            upload = st.file_uploader(
                t("catalog_replace_drop") if cat else t("catalog_drop"), type=["xlsx", "xls"],
                key=f"catalog_upload_{slot}_{nonce}",
            )
            if upload and st.button(t("catalog_replace") if cat else t("save_catalog"), key=f"save_catalog_{slot}"):
                try:
                    with st.spinner(t("catalog_reading")):
                        save_item_catalog(upload.getvalue(), upload.name, slot)
                except Exception as e:
                    st.error(t("catalog_unreadable", e=e))
                else:
                    st.session_state[f"catalog_nonce_{slot}"] = nonce + 1
                    st.rerun()

            if cat is not None:
                if st.session_state.get("remove_catalog_pending") == slot:
                    st.warning(t("catalog_remove_confirm"))
                    yes_col, no_col = st.columns(2)
                    with yes_col:
                        if st.button(t("catalog_remove_yes"), key=f"dismiss_catalog_yes_{slot}"):
                            remove_catalog(slot)
                            st.session_state.pop("remove_catalog_pending", None)
                            st.rerun()
                    with no_col:
                        if st.button(t("clear_autocorrections_no"), key=f"keep_catalog_{slot}"):
                            st.session_state.pop("remove_catalog_pending", None)
                            st.rerun()
                elif st.button(t("catalog_remove"), key=f"dismiss_catalog_{slot}"):
                    st.session_state["remove_catalog_pending"] = slot
                    st.rerun()

    learned = load_learned_associations()
    pending_new = sum(1 for e in learned["new_items"].values() if e.get("confirmed_count", 0) < NEW_ITEM_CONFIRMATION_THRESHOLD)
    confirmed_new = len(learned["new_items"]) - pending_new
    accepted_wordings = sum(
        1 for wordings in learned["accepted_descriptions"].values()
        for count in wordings.values() if count >= DESCRIPTION_ALIAS_CONFIRMATION_THRESHOLD
    )
    st.caption(t(
        "learned_caption", confirmed=confirmed_new, pending=pending_new,
        thr=NEW_ITEM_CONFIRMATION_THRESHOLD, aliases=accepted_wordings,
        corrections=len(learned["correction_log"]),
    ))
    if learned["correction_log"]:
        with st.expander(t("correction_history")):
            st.dataframe(translate_columns(pd.DataFrame(learned["correction_log"][::-1])), use_container_width=True)

    if st.session_state.get("clear_autocorrections_pending"):
        st.warning(t("clear_autocorrections_confirm"))
        col_yes, col_no = st.columns(2)
        with col_yes:
            if st.button(t("clear_autocorrections_yes"), key="dismiss_autocorrections_yes"):
                reset_learned_associations()
                st.session_state.pop("clear_autocorrections_pending", None)
                st.success(t("autocorrections_cleared"))
                st.rerun()
        with col_no:
            if st.button(t("clear_autocorrections_no"), key="keep_autocorrections"):
                st.session_state.pop("clear_autocorrections_pending", None)
                st.rerun()
    elif st.button(t("clear_autocorrections"), key="dismiss_autocorrections"):
        st.session_state["clear_autocorrections_pending"] = True
        st.rerun()

if tab_batches is not None:
    with tab_batches:
        st.subheader(t("batches_title"))
        st.caption(t("batches_caption"))
        customer_batches_section()

with tab_reports:
    st.subheader(t("reports_title"))
    st.caption(t("reports_caption"))
    available_months = list_available_reports()
    if not available_months:
        st.info(t("no_reports"))
    else:
        selected_month = st.selectbox(t("month"), available_months, format_func=format_month_label)
        report_file = report_path_for(selected_month)
        report_df = pd.read_csv(report_file)

        usage = summarize_ai_usage(report_df)
        st.markdown(f"#### {t('ai_usage_title', month=format_month_label(selected_month))}")
        if not usage["orders"]:
            st.info(t("ai_usage_none"))
        else:
            pct = lambda part, whole: f"{(100 * part / whole):.0f}%" if whole else "0%"
            m1, m2, m3, m4 = st.columns(4)
            m1.metric(t("ai_cheap_calls"), f"{usage['cheap_calls']:,}")
            m1.caption(t("ai_per_order_photo", order=f"{usage['cheap_calls'] / usage['orders']:.0f}",
                         photo=f"{usage['cheap_calls'] / max(usage['photos'], 1):.1f}"))
            if usage["disagreement_orders"]:
                m2.metric(t("ai_disagreements"), f"{usage['disagreements']:,}")
                m2.caption(t("ai_of_rows", pct=pct(usage["disagreements"], usage["rows_found"]), rows=f"{usage['rows_found']:,}"))
                m3.metric(t("ai_resolved"), f"{usage['resolved']:,}")
                m3.caption(t("ai_of_disagreements", pct=pct(usage["resolved"], usage["disagreements"])))
                m4.metric(t("ai_unresolved"), f"{usage['unresolved']:,}")
                m4.caption(t("ai_of_disagreements", pct=pct(usage["unresolved"], usage["disagreements"])))
            st.caption(t("ai_usage_note", orders=usage["disagreement_orders"] or usage["orders"]))
        st.markdown(f"#### {t('ai_orders_table')}")
        st.dataframe(translate_columns(report_df), use_container_width=True)
        st.download_button(
            t("dl_report", month=format_month_label(selected_month)),
            report_file.read_bytes(),
            report_file.name,
            "text/csv",
        )

with tab_settings:
    st.subheader(t("settings_title"))
    st.caption(t("settings_caption"))

    current_key = os.getenv("OPENAI_API_KEY", "")
    masked = f"{'•' * max(len(current_key) - 4, 4)}{current_key[-4:]}" if current_key else t("none_set")
    st.text_input(t("current_key"), value=masked, disabled=True)

    new_key = st.text_input(t("new_key"), type="password", placeholder="sk-...")
    col_save, col_test = st.columns(2)
    with col_save:
        if st.button(t("save_apply")):
            if new_key.strip():
                apply_new_api_key(new_key)
                st.success(t("key_saved"))
                st.rerun()
            else:
                st.warning(t("paste_key_first"))
    with col_test:
        if st.button(t("test_key")):
            try:
                client.chat.completions.create(
                    model=CHEAP_MODEL,
                    max_completion_tokens=5,
                    messages=[{"role": "user", "content": "Reply with: OK"}],
                )
                st.success(t("key_works"))
            except Exception as e:
                st.error(t("test_failed", e=e))
