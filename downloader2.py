import re
import os
import asyncio
from datetime import datetime
from playwright.async_api import Page

# ──────────────────────────────────────────────────────────────────────────────
# UTILIDADES DE FECHA
# ──────────────────────────────────────────────────────────────────────────────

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

# ──────────────────────────────────────────────────────────────────────────────
# PROCESAMIENTO EXCEL CON PANDAS (Optimizado para Big Data)
# ──────────────────────────────────────────────────────────────────────────────

def _agregar_columna_fecha(ruta_entrada: str, ruta_salida: str) -> int:
    import pandas as pd
    fecha_hoy = datetime.now().strftime("%d/%m/%Y")
    print("[MOD] Leyendo Excel con Pandas (paciencia, archivo de 141 MB)...")
    
    # Cargamos todo como string para no alterar formatos de Claro (IDs, Teléfonos, etc.)
    df = pd.read_excel(ruta_entrada, dtype=str, engine="openpyxl")
    print(f"[MOD] {len(df):,} filas leídas con éxito. Inyectando columna 'fecha'...")
    df["fecha"] = fecha_hoy

    # Guardamos de golpe usando openpyxl de forma directa
    df.to_excel(ruta_salida, index=False, engine="openpyxl")
    return len(df)

# ──────────────────────────────────────────────────────────────────────────────
# FUNCIÓN PRINCIPAL DE DESCARGA (VÍA ENDPOINT DIRECTO / STREAMING RESPALDO)
# ──────────────────────────────────────────────────────────────────────────────

async def descargar_archivo(page: Page, nombre_archivo: str) -> str | None:
    """
    Estrategia "Phantom Anchor Link" (Inyección nativa de clicks):
      1. Abre el archivo en el explorador desde Outlook.
      2. Espera la carga completa y la estabilización de las credenciales en la pestaña de Excel.
      3. Extrae el SourceDoc e hila la URL nativa de descarga de SharePoint.
      4. Inyecta un tag <a> efímero en el DOM y dispara un click nativo.
      5. Intercepta el flujo binario limpio con Playwright sin alterar la sesión.
    """
    print(f"\n[DOWNLOAD] Iniciando flujo por inyección de enlace para '{nombre_archivo}'...")

    download_dir_proyecto = os.path.abspath(os.getenv("DOWNLOAD_DIR", "./downloads"))
    os.makedirs(download_dir_proyecto, exist_ok=True)

    # 1. Encontrar la fila del archivo objetivo en Outlook
    filas = await page.locator("article").all()
    fila_tarjeta = None
    for fila in filas:
        texto = await fila.inner_text()
        if nombre_archivo in texto:
            fila_tarjeta = fila
            break

    if not fila_tarjeta:
        print(f"[DOWNLOAD] ERROR: No se encontró '{nombre_archivo}' en la lista.")
        return None

    # 2. Abrir menú de opciones
    print("[DOWNLOAD] Desplegando menú de opciones de los 3 puntos...")
    boton_tres_puntos = fila_tarjeta.locator('button[aria-label="Más opciones"]')
    await boton_tres_puntos.click()
    await asyncio.sleep(1.5)

    # 3. INTERCEPTAR NUEVA PESTAÑA: Hacemos clic en "Abrir en el explorador"
    print("[DOWNLOAD] Clickeando 'Abrir en el explorador' y capturando la nueva pestaña...")
    
    context = page.context
    async with context.expect_page() as new_page_info:
        await page.get_by_role("menuitem", name="Abrir en el explorador").click()
    
    excel_page = await new_page_info.value
    await excel_page.bring_to_front()
    
    print("[EXCEL-ONLINE] Nueva pestaña detectada. Esperando carga inicial de la red...")
    excel_page.set_default_timeout(0)  
    await excel_page.wait_for_load_state("networkidle")
    
    print("[EXCEL-ONLINE] Esperando 8 segundos para la estabilización completa de la sesión...")
    await asyncio.sleep(8)

    url_excel = excel_page.url
    print(f"[SHAREPOINT] URL legítima detectada: {url_excel}")

    # ─── INGENIERÍA INVERSA EXTRACCIÓN SOURCEDOC ──────────────────────────────
    match_source = re.search(r'sourcedoc=([^&]+)', url_excel, re.IGNORECASE)
    if not match_source:
        print("[DOWNLOAD] ERROR: No se pudo extraer el identificador 'sourcedoc' de SharePoint.")
        await excel_page.close()
        return None

    id_documento = match_source.group(1)
    dominio_base = url_excel.split("/personal/")[0]
    usuario_ruta = url_excel.split("/_layouts/")[0].split(dominio_base + "/")[1]
    
    # Esta es la API nativa de descarga directa de archivos de Microsoft
    url_descarga_directa = f"{dominio_base}/{usuario_ruta}/_layouts/15/download.aspx?SourceDoc={id_documento}"
    print(f"[SHAREPOINT] URL de descarga directa generada: {url_descarga_directa}")

    # Definimos nombres y rutas finales del proyecto
    nombre_base = f"temp_{nombre_archivo}.xlsx"
    nombre_final = f"{nombre_archivo}.xlsx"
    nombre_procesado = f"{nombre_archivo}_procesado.xlsx"

    ruta_temporal = os.path.join(download_dir_proyecto, nombre_base)
    ruta_final = os.path.join(download_dir_proyecto, nombre_final)
    ruta_procesada = os.path.join(download_dir_proyecto, nombre_procesado)

    # ─── INJECCIÓN DEL ENLACE PHANTOM Y CLICK NATIVO ──────────────────────────
    print("\n[PHANTOM-CLICK] Inyectando y activando disparador nativo en el DOM...")
    
    try:
        # Script JS que crea un enlace oculto en el HTML y lo clickea nativamente
        js_injector = """
        (url) => {
            const anchor = document.createElement('a');
            anchor.href = url;
            anchor.style.display = 'none';
            anchor.setAttribute('download', '');
            document.body.appendChild(anchor);
            anchor.click();
            document.body.removeChild(anchor);
        }
        """
        
        # Le decimos a Playwright que espere un evento de descarga gatillado por el click inyectado
        async with excel_page.expect_download(timeout=90000) as download_info:
            await excel_page.evaluate(js_injector, url_descarga_directa)
            
        download = await download_info.value
        print("[PHANTOM-CLICK] ✓ ¡Playwright interceptó la descarga legítima por evento de usuario!")
        
        # Guardamos el flujo de red en el disco
        await download.save_as(ruta_temporal)
        
        tamano_descargado = os.path.getsize(ruta_temporal)
        print(f"[PHANTOM-CLICK] ✓ Archivo guardado. Tamaño real verificado en disco: {tamano_descargado / (1024*1024):.2f} MB")
        
        if tamano_descargado < 1024 * 1024:
            print("[PHANTOM-CLICK] CRÍTICO: El archivo mide menos de 1MB. Microsoft bloqueó la descarga.")
            await excel_page.close()
            return None

    except Exception as e:
        print(f"[PHANTOM-CLICK] ERROR CRÍTICO durante la simulación de descarga: {e}")
        await excel_page.close()
        return None

    # Cerramos la pestaña de Excel Online para liberar recursos
    print("[EXCEL-ONLINE] Cerrando pestaña de Excel Online...")
    await excel_page.close()

    # ─── MODIFICACIÓN CON PANDAS ───────────────────────────────────────────────
    print("\n[MOD] Iniciando el procesamiento del millón de registros con Pandas...")
    inicio = datetime.now()
    try:
        loop = asyncio.get_event_loop()
        total_filas = await loop.run_in_executor(
            None, _agregar_columna_fecha, ruta_temporal, ruta_procesada
        )
        duracion = (datetime.now() - inicio).total_seconds()
        print(f"[MOD] ✓ {total_filas:,} filas procesadas y guardadas en {duracion:.1f}s")
        
        if os.path.exists(ruta_final):
            os.remove(ruta_final)
        os.rename(ruta_temporal, ruta_final)

        print(f"[DOWNLOAD] ✓ Proceso finalizado con éxito. Archivo listo en: {ruta_procesada}")
        return ruta_procesada

    except Exception as e:
        print(f"[MOD] ERROR crítico en procesamiento Pandas: {e}")
        if os.path.exists(ruta_temporal):
            if os.path.exists(ruta_final):
                os.remove(ruta_final)
            os.rename(ruta_temporal, ruta_final)
        print(f"[DOWNLOAD] Archivo original sin modificar preservado en: {ruta_final}")
        return ruta_final