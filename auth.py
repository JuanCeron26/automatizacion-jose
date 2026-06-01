import asyncio
import os
import json
from pathlib import Path
from playwright.async_api import Page, BrowserContext

COOKIES_FILE = Path("session_cookies.json")

async def save_cookies(context: BrowserContext):
    """Guarda las cookies de la sesión en disco."""
    cookies = await context.cookies()
    with open(COOKIES_FILE, "w") as f:
        json.dump(cookies, f)
    print("[AUTH] Cookies guardadas correctamente.")

async def load_cookies(context: BrowserContext) -> bool:
    """Intenta cargar cookies previas. Retorna True si existen."""
    if not COOKIES_FILE.exists():
        return False
    with open(COOKIES_FILE, "r") as f:
        cookies = json.load(f)
    await context.add_cookies(cookies)
    print("[AUTH] Cookies cargadas desde disco.")
    return True

async def is_logged_in(page: Page) -> bool:
    """
    Verifica si ya hay sesión activa validando que exista la barra de búsqueda.
    """
    try:
        await page.wait_for_selector("#topSearchInput", timeout=4000)
        return True
    except:
        return False

async def login(page: Page):
    """
    Hace login automático controlando si Microsoft entra directo usando el perfil recordado
    o si exige credenciales desde cero.
    """
    email = os.getenv("OUTLOOK_EMAIL")
    password = os.getenv("OUTLOOK_PASSWORD")
    outlook_url = os.getenv("OUTLOOK_URL")

    print("[AUTH] Navegando al login de Outlook...")
    await page.goto(outlook_url)
    await page.wait_for_load_state("networkidle")

    # --- PASO INTERMEDIO: Manejo de la cuenta pre-seleccionada ---
    print("[AUTH] Verificando si aparece la pantalla de 'Selección de la cuenta'...")
    
    try:
        await page.wait_for_timeout(2000)
        tarjeta_cuenta = page.get_by_text(email).first
        btn_usar_otra = page.get_by_text("Usar otra cuenta").first

        if await tarjeta_cuenta.is_visible(timeout=2000):
            print(f"[AUTH] Perfil detectado ({email}). Seleccionándolo...")
            await tarjeta_cuenta.click()
        elif await btn_usar_otra.is_visible(timeout=1000):
            print("[AUTH] Forzando formulario limpio mediante 'Usar otra cuenta'...")
            await btn_usar_otra.click()
    except Exception as e:
        print(f"[AUTH] Pasando control de cuenta recordada. Detalle: {e}")

    await page.wait_for_load_state("networkidle")
    await asyncio.sleep(2)

    # --- CONTROL CRÍTICO: ¿El perfil nos metió directo a Outlook? ---
    if await is_logged_in(page):
        print("[AUTH] ¡Inicio de sesión automático exitoso usando el perfil guardado!")
        return  # Rompemos la función aquí, ya estamos adentro.

    # --- PASO 1: Ingresar email (Solo si no entramos directo) ---
    input_email = page.locator("#i0116")
    try:
        if await input_email.is_visible(timeout=2000):
            print("[AUTH] Formulario limpio detectado. Escribiendo email...")
            await input_email.fill(email)
            await page.locator("#idSIButton9").click()
    except:
        pass
    
    await page.wait_for_load_state("networkidle")

    # --- PASO 2: Ingresar contraseña (Opcional, solo si el login la pide) ---
    input_password = page.locator("#i0118")
    try:
        print("[AUTH] Verificando si solicita el campo de contraseña...")
        if await input_password.is_visible(timeout=5000):
            print("[AUTH] Escribiendo contraseña...")
            await input_password.fill(password)
            await page.locator("#idSIButton9").click()
    except Exception:
        print("[AUTH] El campo de contraseña no fue requerido por el flujo.")

    # --- PASO 3: Pantalla opcional "Mantener sesión" ---
    await page.wait_for_load_state("networkidle")
    await asyncio.sleep(1)
    
    try:
        btn_siguiente = page.locator("#idSIButton9")
        if await btn_siguiente.is_visible(timeout=2000):
            print("[AUTH] Saltando pantalla de '¿Quiere mantener la sesión iniciada?'...")
            await btn_siguiente.click()
    except:
        pass

    # --- PASO 4: Esperar la carga de la bandeja principal ---
    print("\n" + "="*50)
    print("[MFA] Si se te solicita, aprueba el ingreso en tu App Authenticator.")
    print("[MFA] El script continuará automáticamente al detectar la barra de búsqueda.")
    print("="*50 + "\n")

    await page.wait_for_selector("#topSearchInput", timeout=120_000)
    print("[AUTH] Login exitoso y verificado.")