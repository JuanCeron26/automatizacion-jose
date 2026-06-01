# downloader.py
import re
import os
import asyncio
import glob
import shutil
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

def _get_carpeta_descargas_windows() -> str:
    """Obtiene la carpeta Descargas real del usuario de Windows."""
    import winreg
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                            r"SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\Shell Folders") as key:
            return winreg.QueryValueEx(key, "{374DE290-123F-4565-9164-39C4925E467B}")[0]
    except:
        return os.path.join(os.path.expanduser("~"), "Downloads")

async def esperar_excel_en_carpeta_windows(carpeta: str, archivos_antes: set, timeout: int = 600) -> str | None:
    """
    Monitorea la carpeta de Descargas de Windows.
    Detecta el archivo nuevo que sea Excel válido (firma PK).
    Ignora .crdownload (descarga en progreso).
    """
    print(f"[MONITOR] Vigilando '{carpeta}' hasta {timeout}s...")
    transcurrido = 0

    while transcurrido < timeout:
        await asyncio.sleep(3)
        transcurrido += 3

        todos = set(glob.glob(os.path.join(carpeta, "*")))
        nuevos = todos - archivos_antes

        en_progreso = [r for r in nuevos if r.endswith(".crdownload")]
        candidatos  = [r for r in nuevos if not r.endswith(".crdownload")]

        if en_progreso and not candidatos:
            try:
                mb = os.path.getsize(en_progreso[0]) / (1024 * 1024)
                print(f"[MONITOR] Descargando... {mb:.1f} MB ({transcurrido}s)", end="\r")
            except:
                pass
            continue

        for ruta in candidatos:
            try:
                tam = os.path.getsize(ruta)
            except:
                continue

            if tam < 1024:
                continue

            # Esperar que el archivo no esté siendo escrito aún
            await asyncio.sleep(2)
            try:
                tam2 = os.path.getsize(ruta)
            except:
                continue

            if tam2 != tam:
                # Tamaño cambiando = aún escribiendo
                continue

            # Verificar firma Excel (ZIP = PK)
            try:
                with open(ruta, "rb") as f:
                    sig = f.read(2)
                if sig == b'PK':
                    print(f"\n[MONITOR] ✓ Excel válido: {os.path.basename(ruta)} ({tam2/1024/1024:.1f} MB)")
                    return ruta
                else:
                    print(f"\n[MONITOR] Archivo no-Excel ignorado: {os.path.basename(ruta)} (sig={sig.hex()})")
                    # Lo agregamos a "antes" para no revisarlo de nuevo
                    archivos_antes.add(ruta)
            except:
                continue

        if transcurrido % 15 == 0 and not nuevos:
            print(f"[MONITOR] Esperando descarga... ({transcurrido}s)")

    return None

async def descargar_archivo(page: Page, nombre_archivo: str):
    print(f"[DOWNLOAD] Iniciando descarga de '{nombre_archivo}'...")

    # Carpeta del proyecto para el archivo final
    download_dir = os.path.abspath(os.getenv("DOWNLOAD_DIR", "./downloads"))
    os.makedirs(download_dir, exist_ok=True)

    # Carpeta de Descargas de Windows (donde Chrome realmente descarga)
    carpeta_windows = _get_carpeta_descargas_windows()
    print(f"[DOWNLOAD] Carpeta Descargas Windows: {carpeta_windows}")

    # Snapshot ANTES de la descarga
    archivos_antes = set(glob.glob(os.path.join(carpeta_windows, "*")))

    # Localizar la fila en Outlook
    filas = await page.locator("article").all()
    fila_tarjeta = None
    for fila in filas:
        texto = await fila.inner_text()
        if nombre_archivo in texto:
            fila_tarjeta = fila
            break

    if not fila_tarjeta:
        print(f"[DOWNLOAD] ERROR: No se encontró '{nombre_archivo}'.")
        return

    # Abrir menú y click en Descargar directamente desde Outlook
    print("[DOWNLOAD] Abriendo menú de opciones...")
    boton = fila_tarjeta.locator('button[aria-label="Más opciones"]')
    await boton.click()
    await asyncio.sleep(1)

    print("[DOWNLOAD] Haciendo click en 'Descargar'...")
    # Desactivar cualquier timeout para el click
    page.set_default_timeout(0)
    await page.get_by_role("menuitem", name="Descargar").click()

    # ---------------------------------------------------------------
    # Monitorear la carpeta de Descargas de Windows directamente.
    # Chrome descarga ahí sin importar lo que diga Playwright.
    # Cuando aparezca un archivo nuevo con firma PK, lo tomamos.
    # ---------------------------------------------------------------
    ruta_en_windows = await esperar_excel_en_carpeta_windows(
        carpeta_windows, archivos_antes, timeout=600
    )

    if not ruta_en_windows:
        print("[DOWNLOAD] ERROR: No apareció ningún Excel en Descargas de Windows.")
        return

    # Mover el archivo desde Descargas de Windows a la carpeta del proyecto
    nombre_descargado = os.path.basename(ruta_en_windows)
    ruta_temporal = os.path.join(download_dir, f"_temp_{nombre_descargado}")
    ruta_final    = os.path.join(download_dir, f"{nombre_archivo}.xlsx")

    print(f"[DOWNLOAD] Moviendo archivo al proyecto...")
    shutil.move(ruta_en_windows, ruta_temporal)
    print(f"[DOWNLOAD] ✓ Archivo en proyecto: {ruta_temporal}")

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
        if os.path.exists(ruta_temporal):
            shutil.move(ruta_temporal, ruta_final)
        print(f"[DOWNLOAD] Archivo sin procesar en: {ruta_final}")
    finally:
        if os.path.exists(ruta_temporal):
            try:
                os.remove(ruta_temporal)
            except:
                pass