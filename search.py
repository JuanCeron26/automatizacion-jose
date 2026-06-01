import asyncio
from playwright.async_api import Page

async def ejecutar_busqueda_archivos(page: Page):
    """
    PASO 1: Hace una simulación humana completa usando clicks de mouse de hardware 
    y tipeo físico para obligar a Outlook a desplegar el menú flotante, cambia a 'Archivos'
    y finalmente presiona el botón de la lupita para ejecutar la búsqueda.
    """
    print("[SEARCH] Iniciando flujo de búsqueda con simulación humana...")

    # 1. Localizamos las coordenadas de la barra de búsqueda en la pantalla
    barra = page.locator("#topSearchInput")
    await barra.wait_for(state="visible", timeout=10000)
    
    # Obtenemos la posición exacta (X, Y) y tamaño del elemento en pantalla
    box = await barra.bounding_box()
    if not box:
        print("[SEARCH] ERROR: No se pudieron calcular las coordenadas de la barra.")
        return

    # Calculamos el punto exacto para hacer click (un poco hacia la izquierda del centro)
    click_x = box["x"] + 50
    click_y = box["y"] + (box["height"] / 2)

    # Movemos el mouse real y hacemos el click de control que tú haces manualmente
    print(f"[SEARCH] Moviendo ratón a coordenadas ({click_x}, {click_y}) y haciendo click...")
    await page.mouse.click(click_x, click_y)
    await asyncio.sleep(1)

    # Aseguramos foco y limpiamos cualquier contenido previo
    await barra.focus()
    # Seleccionamos todo el texto existente y lo borramos para que quede limpio
    await page.keyboard.press("Control+A")
    await page.keyboard.press("Backspace")
    await asyncio.sleep(0.5)

    # 2. Tipeamos la palabra usando el teclado de hardware virtual letra por letra
    print("[SEARCH] Tipeando 'Daily' con el teclado físico virtual...")
    await page.keyboard.type("Daily", delay=200)
    
    # Pausa de 2 segundos para dar tiempo a que el JavaScript de Outlook abra el menú flotante
    print("[SEARCH] Esperando renderizado del panel dinámico...")
    await asyncio.sleep(2.5)

    # 3. Hacemos un segundo click de mouse en las mismas coordenadas para asegurar que el dropdown no se cierre
    await page.mouse.click(click_x, click_y)
    await asyncio.sleep(1.5)

    # 4. Buscamos el botón de la pestaña 'Archivos' usando el rol accesible global
    print("[SEARCH] Buscando la pestaña 'Archivos' en los filtros...")
    pestana_archivos = page.get_by_role("tab", name="Archivos").first

    # Esperamos a que sea visible en pantalla antes de interactuar
    await pestana_archivos.wait_for(state="visible", timeout=15000)
    
    print("[SEARCH] ¡Pestaña encontrada! Haciendo click en 'Archivos'...")
    await pestana_archivos.click()
    await asyncio.sleep(1.5)

    # --- PASO FINAL Y DEFINITIVO: Presionar la Lupita de Buscar ---
    print("[SEARCH] Buscando el botón de la lupita...")
    # Usamos el aria-label="Buscar" o title="Buscar" que nos pasaste del HTML real
    boton_lupita = page.get_by_label("Buscar").or_(page.get_by_title("Buscar")).first
    
    print("[SEARCH] Esperando que la lupita sea interactuable...")
    await boton_lupita.wait_for(state="visible", timeout=10000)
    
    print("[SEARCH] ¡Haciendo click en la lupita para ejecutar la búsqueda!")
    await boton_lupita.click()

    # Esperamos a que la red traiga todos los archivos adjuntos y la interfaz cargue
    await page.wait_for_load_state("networkidle")
    await asyncio.sleep(5)
    print("[SEARCH] Búsqueda completada con éxito.")


async def capturar_titulos_archivos(page: Page) -> list[str]:
    """
    PASO 2: Extrae todos los títulos/nombres de archivos visibles en la lista.
    """
    print("[SEARCH] Capturando títulos de archivos...")
    
    # Selector de las tarjetas internas donde SharePoint aloja el título del archivo
    selector_titulos = "a.ms-Link .ms-TooltipHost"  

    elementos = await page.locator(selector_titulos).all()

    titulos = set()
    for el in elementos:
        try:
            texto = await el.inner_text()
            texto = texto.strip()
            if texto and texto.startswith("Daily"):
                # Limpiamos retornos de carro
                texto_limpio = texto.split('\n')[0].strip()
                titulos.add(texto_limpio)
        except:
            continue

    lista_titulos = sorted(list(titulos))
    print(f"[SEARCH] {len(lista_titulos)} archivos encontrados: {lista_titulos}")
    return lista_titulos