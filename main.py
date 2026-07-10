import asyncio
import os
import time
from dotenv import load_dotenv
from playwright.async_api import async_playwright

# Eliminamos load_cookies y save_cookies porque Chrome persistente lo hace solo
from auth import login, is_logged_in
from search import ejecutar_busqueda_archivos, capturar_titulos_archivos
from downloader3 import encontrar_archivo_mas_reciente, descargar_archivo

load_dotenv()

async def main():
    async with async_playwright() as p:
        # 1. Definimos una carpeta local donde se guardará tu sesión humana (historial, cookies, caché)
        user_data_dir = os.path.abspath("./chrome_user_data")
        os.makedirs(user_data_dir, exist_ok=True)

        print("[MAIN] Lanzando Chrome en Modo Persistente de Alta Confianza...")
        
        # 2. Inicializamos directamente el CONTEXTO PERSISTENTE (Fusión de Browser y Context)
        context = await p.chromium.launch_persistent_context(
            user_data_dir=user_data_dir,
            channel="msedge",      # Usa tu Google Chrome comercial instalado
            headless=False,        # Visible para control visual o MFA si se requiere
            slow_mo=300,           # Estabilidad en las interacciones
            accept_downloads=True, # Habilita la captura de archivos en este contexto
            viewport={"width": 1280, "height": 900},
            args=[
                # ARGUMENTO CRÍTICO: Borra la propiedad navigator.webdriver para que Microsoft no sepa que es un bot
                "--disable-blink-features=AutomationControlled",
                "--start-maximized"
            ]
        )

        # En el modo persistente, Playwright ya te da una página abierta por defecto
        page = context.pages[0] if context.pages else await context.new_page()

        # 3. --- VERIFICACIÓN DE AUTENTICACIÓN ---
        print("[MAIN] Navegando a Outlook para verificar estado de sesión...")
        await page.goto(os.getenv("OUTLOOK_URL"))
        await page.wait_for_load_state("networkidle")
        
        # Comprobamos si el perfil persistente ya guardó la sesión de la ejecución anterior
        sesion_activa = await is_logged_in(page)

        if not sesion_activa:
            print("[MAIN] No hay sesión activa en el perfil. Iniciando login manual/MFA...")
            await login(page)
            # Ya NO necesitas save_cookies(), Chrome guarda todo en caliente en ./chrome_user_data
            print("[MAIN] Login completado y perfil persistente actualizado.")
        else:
            print("[MAIN] ¡Excelente! Sesión corporativa reutilizada automáticamente desde el perfil de Chrome.")

        time.sleep(3)
        
        # --- BÚSQUEDA (Paso 1 unificado) ---
        await ejecutar_busqueda_archivos(page)

        # --- CAPTURA DE TÍTULOS (Paso 2) ---
        titulos = await capturar_titulos_archivos(page)

        if not titulos:
            print("[MAIN] No se encontraron archivos. Abortando.")
            await context.close()
            return

        # --- LÓGICA DE SELECCIÓN (Paso 3) ---
        archivo_objetivo = encontrar_archivo_mas_reciente(titulos)

        if not archivo_objetivo:
            print("[MAIN] No se pudo determinar el archivo más reciente. Abortando.")
            await context.close()
            return

        # --- DESCARGA (Paso 4) ---
        # Ahora que el navegador tiene reputación real, esta función no debería ser bloqueada
        await descargar_archivo(page, archivo_objetivo)

        print("\n[MAIN] Proceso completado exitosamente.")
        # Cerramos el contexto persistente para liberar el candado de la carpeta chrome_user_data
        await context.close()

if __name__ == "__main__":
    asyncio.run(main())

