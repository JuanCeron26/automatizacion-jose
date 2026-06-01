# downloader.py completo
import re
import os
import asyncio
import glob
from datetime import datetime
from playwright.async_api import Page

def parsear_fecha_desde_nombre(nombre: str) -> datetime | None:
    patron = r'(\d{2})_(\d{2})_(\d{4})'
    match = re.search(patron, nombre)
    if not match:
        return None
    try:
        dia, mes, anio = match.groups()
        return datetime(int(anio), int(mes), int(dia))
    except ValueError:
        return None

def encontrar_archivo_mas_reciente(titulos: list[str]) -> str | None:
    candidatos = []
    for nombre in titulos:
        fecha = parsear_fecha_desde_nombre(nombre)
        if fecha:
            candidatos.append((fecha, nombre))
    if not candidatos:
        print("[DOWNLOAD] No se encontraron archivos con fecha parseable.")
        return None
    candidatos.sort(key=lambda x: x[0], reverse=True)
    mas_reciente = candidatos[0][1]
    print(f"[DOWNLOAD] Archivo mas reciente: {mas_reciente} ({candidatos[0][0].date()})")
    return mas_reciente

def _agregar_columna_fecha(ruta_entrada: str, ruta_salida: str) -> int:
    import pandas as pd
    fecha_hoy = datetime.now().strftime("%d/%m/%Y")
    print("[MOD] Leyendo Excel...")
    df = pd.read_excel(ruta_entrada, dtype=str, engine="openpyxl")
    print(f"[MOD] {len(df):,} filas. Inyectando columna 'fecha'...")
    df["fecha"] = fecha_hoy
    with pd.ExcelWriter(ruta_salida, engine="xlsxwriter") as writer:
        df.to_excel(writer, index=False)
    return len(df)

async def esperar_archivo_en_carpeta(download_dir: str, archivos_antes: set, timeout: int = 600) -> str | None:
    print(f"[MONITOR] Vigilando '{download_dir}' por hasta {timeout}s...")
    transcurrido = 0

    while transcurrido < timeout:
        await asyncio.sleep(4)
        transcurrido += 4

        todos = set(glob.glob(os.path.join(download_dir, "*")))
        nuevos = todos - archivos_antes

        completos   = [r for r in nuevos if not r.endswith(".crdownload")]
        en_progreso = [r for r in nuevos if r.endswith(".crdownload")]

        if en_progreso and not completos:
            try:
                mb = os.path.getsize(en_progreso[0]) / (1024 * 1024)
                print(f"[MONITOR] Descargando... {mb:.1f} MB  ({transcurrido}s)", end="\r")
            except:
                pass
            continue

        for ruta in completos:
            try:
                tam = os.path.getsize(ruta)
            except:
                continue
            if tam < 1024:
                continue
            with open(ruta, "rb") as f:
                sig = f.read(2)
            if sig == b'PK':
                print(f"\n[MONITOR] ✓ Excel válido: {os.path.basename(ruta)} ({tam/1024/1024:.1f} MB)")
                return ruta
            else:
                print(f"\n[MONITOR] Archivo ignorado (no es Excel): {os.path.basename(ruta)} sig={sig.hex()}")

        if transcurrido % 20 == 0 and not nuevos:
            print(f"[MONITOR] Esperando inicio de descarga... ({transcurrido}s)")

    return None

async def descargar_desde_onedrive(nueva_pagina: Page, nombre_archivo: str) -> bool:
    """
    Dentro de OneDrive, hace hover → tres puntos → Descargar
    usando los selectores exactos del DOM que vemos en la imagen.
    """
    print("[ONEDRIVE] Esperando que cargue la lista de archivos...")
    await nueva_pagina.wait_for_load_state("networkidle", timeout=30000)
    await asyncio.sleep(3)

    print(f"[ONEDRIVE] Buscando fila del archivo '{nombre_archivo}'...")

    # El título del archivo está en el span con data-id="heroField"
    # y title que contiene el nombre del archivo
    fila_archivo = nueva_pagina.locator(
        f'span[data-id="heroField"][title*="{nombre_archivo}"]'
    ).first

    try:
        await fila_archivo.wait_for(state="visible", timeout=10000)
    except:
        # Fallback: buscar por el texto del span
        fila_archivo = nueva_pagina.get_by_text(nombre_archivo, exact=False).first
        await fila_archivo.wait_for(state="visible", timeout=10000)

    print("[ONEDRIVE] Archivo encontrado. Haciendo hover para mostrar botones...")
    await fila_archivo.hover()
    await asyncio.sleep(1.5)

    # Click en los tres puntos: data-automationid="moreActionsHeroField"
    print("[ONEDRIVE] Haciendo click en '...' (Más acciones)...")
    boton_mas = nueva_pagina.locator(
        '[data-automationid="moreActionsHeroField"]'
    ).first
    await boton_mas.wait_for(state="visible", timeout=5000)
    await boton_mas.click()
    await asyncio.sleep(1.5)

    # Click en Descargar del menú contextual
    # El DOM muestra: <i data-icon-name="download"> dentro de .ms-ContextualMenu-linkContent
    print("[ONEDRIVE] Buscando opción 'Descargar' en el menú contextual...")

    # Intentamos por el ícono primero (más específico)
    opcion_descargar = nueva_pagina.locator('i[data-icon-name="download"]').first
    try:
        await opcion_descargar.wait_for(state="visible", timeout=5000)
        print("[ONEDRIVE] Click en ícono de descarga...")
        await opcion_descargar.click()
        return True
    except:
        pass

    # Fallback: buscar por el texto del span del menú contextual
    for texto in ["Descargar", "Download"]:
        try:
            item = nueva_pagina.locator(
                f'.ms-ContextualMenu-itemText:text("{texto}")'
            ).first
            if await item.is_visible(timeout=3000):
                print(f"[ONEDRIVE] Click en texto '{texto}'...")
                await item.click()
                return True
        except:
            continue

    # Último fallback: menuitem por rol
    try:
        item = nueva_pagina.get_by_role("menuitem", name="Descargar").first
        if await item.is_visible(timeout=3000):
            await item.click()
            return True
    except:
        pass

    print("[ONEDRIVE] ERROR: No se encontró la opción Descargar en el menú.")
    return False

async def descargar_archivo(page: Page, nombre_archivo: str):
    print(f"[DOWNLOAD] Buscando '{nombre_archivo}' en Outlook...")

    download_dir = os.path.abspath(os.getenv("DOWNLOAD_DIR", "./downloads"))
    os.makedirs(download_dir, exist_ok=True)

    # Snapshot previo de la carpeta
    archivos_antes = set(glob.glob(os.path.join(download_dir, "*")))

    # CDP: forzar descarga directa a nuestra carpeta sin diálogo
    cdp = await page.context.new_cdp_session(page)
    await cdp.send("Browser.setDownloadBehavior", {
        "behavior": "allow",
        "downloadPath": download_dir,
        "eventsEnabled": True
    })

    # Localizar la fila en Outlook
    filas = await page.locator("article").all()
    fila_tarjeta = None
    for fila in filas:
        texto = await fila.inner_text()
        if nombre_archivo in texto:
            fila_tarjeta = fila
            break

    if not fila_tarjeta:
        print(f"[DOWNLOAD] ERROR: No se encontró '{nombre_archivo}' en Outlook.")
        return

    # Abrir menú de Outlook y click en "Abrir ubicación del archivo"
    print("[DOWNLOAD] Abriendo menú en Outlook...")
    boton_tres_puntos = fila_tarjeta.locator('button[aria-label="Más opciones"]')
    await boton_tres_puntos.click()
    await asyncio.sleep(1)

    print("[DOWNLOAD] Abriendo OneDrive desde 'Abrir ubicación del archivo'...")
    async with page.context.expect_page() as nueva_pagina_info:
        await page.get_by_role("menuitem", name="Abrir ubicación del archivo").click()

    nueva_pagina = await nueva_pagina_info.value
    print(f"[DOWNLOAD] OneDrive cargando: {nueva_pagina.url[:80]}...")

    # Configurar CDP también en la nueva pestaña de OneDrive
    cdp_onedrive = await page.context.new_cdp_session(nueva_pagina)
    await cdp_onedrive.send("Browser.setDownloadBehavior", {
        "behavior": "allow",
        "downloadPath": download_dir,
        "eventsEnabled": True
    })

    # Ejecutar descarga en OneDrive
    descarga_iniciada = await descargar_desde_onedrive(nueva_pagina, nombre_archivo)

    if not descarga_iniciada:
        print("[DOWNLOAD] No se pudo iniciar la descarga automática.")
        print("[DOWNLOAD] Tienes 60 segundos para descargar manualmente desde OneDrive...")
        await asyncio.sleep(60)

    # Monitorear carpeta
    ruta_descargada = await esperar_archivo_en_carpeta(download_dir, archivos_antes, timeout=600)

    await nueva_pagina.close()

    if not ruta_descargada:
        print("[DOWNLOAD] ERROR: No se detectó ningún Excel en la carpeta.")
        return

    mb = os.path.getsize(ruta_descargada) / (1024 * 1024)
    print(f"[DOWNLOAD] ✓ Descargado: {os.path.basename(ruta_descargada)} ({mb:.1f} MB)")

    ruta_temporal = ruta_descargada
    ruta_final    = os.path.join(download_dir, f"{nombre_archivo}.xlsx")

    # Procesar con pandas
    print("\n[MOD] Procesando Excel en thread secundario...")
    inicio = datetime.now()
    try:
        loop = asyncio.get_event_loop()
        total_filas = await loop.run_in_executor(
            None, _agregar_columna_fecha, ruta_temporal, ruta_final
        )
        duracion = (datetime.now() - inicio).total_seconds()
        print(f"[MOD] ✓ {total_filas:,} filas en {duracion:.1f}s")
        print(f"[DOWNLOAD] ✓ Archivo final: {ruta_final}")
    except Exception as e:
        print(f"[MOD] ERROR pandas: {e}")
        if os.path.exists(ruta_temporal) and os.path.abspath(ruta_temporal) != os.path.abspath(ruta_final):
            os.rename(ruta_temporal, ruta_final)
        print(f"[DOWNLOAD] Archivo sin procesar en: {ruta_final}")
    finally:
        if os.path.exists(ruta_temporal) and os.path.abspath(ruta_temporal) != os.path.abspath(ruta_final):
            try:
                os.remove(ruta_temporal)
                print("[DOWNLOAD] Temporal eliminado.")
            except:
                pass