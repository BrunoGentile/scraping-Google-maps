"""
╔══════════════════════════════════════════════════════════════╗
║         GOOGLE MAPS LEAD SCRAPER - Sin API Oficial          ║
║   Extrae negocios sin web para ofrecer servicios de diseño  ║
╚══════════════════════════════════════════════════════════════╝

DEPENDENCIAS (instalar con pip):
    pip install selenium webdriver-manager pandas openpyxl requests

REQUISITO: Google Chrome instalado en tu sistema.

MODO DE USO:
    python gmaps_leads.py
    → Te pedirá palabra clave y ciudad interactivamente.

ESCALABILIDAD FUTURA (sin implementar aquí):
    - Usar proxies rotativos (ej: ScraperAPI, Bright Data) para evitar bloqueos.
    - Agregar múltiples palabras clave en bucle automático.
    - Guardar resultados en una base de datos SQLite para historial.
    - Enviar mensajes automáticamente por WhatsApp Business API.
    - Programar ejecución periódica con cron o Task Scheduler.
    - Usar modo headless en servidor VPS para correrlo 24/7.
"""

import time
import random
import re
import requests
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Selenium para controlar el navegador
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, NoSuchElementException

# Instala chromedriver automáticamente
from webdriver_manager.chrome import ChromeDriverManager


# ══════════════════════════════════════════════
#  CONFIGURACIÓN GENERAL
# ══════════════════════════════════════════════

MAX_RESULTADOS   = 20        # Cuántos negocios scrapear por búsqueda
PAUSA_MIN        = 1.5       # Pausa mínima entre acciones (segundos)
PAUSA_MAX        = 3.5       # Pausa máxima entre acciones (segundos)
TIMEOUT_ELEMENTO = 10        # Segundos de espera por elemento en pantalla
VERIFICAR_WEB    = True      # True = verificar si el sitio web está caído
ARCHIVO_SALIDA   = "leads_gmaps.xlsx"


# ══════════════════════════════════════════════
#  FUNCIÓN: Iniciar navegador Chrome
# ══════════════════════════════════════════════

def iniciar_navegador(headless=False):
    """
    Lanza Chrome con Selenium.
    headless=True → corre sin ventana visible (útil en servidor).
    headless=False → podés ver lo que hace el script.
    """
    opciones = webdriver.ChromeOptions()

    if headless:
        opciones.add_argument("--headless=new")

    # Opciones para parecer más humano y evitar detección
    opciones.add_argument("--no-sandbox")
    opciones.add_argument("--disable-dev-shm-usage")
    opciones.add_argument("--disable-blink-features=AutomationControlled")
    opciones.add_experimental_option("excludeSwitches", ["enable-automation"])
    opciones.add_experimental_option("useAutomationExtension", False)
    opciones.add_argument("--window-size=1280,900")
    opciones.add_argument(
        "user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    )

    driver = webdriver.Chrome(
        service=Service(ChromeDriverManager().install()),
        options=opciones
    )

    # Ocultar que es controlado por webdriver
    driver.execute_script(
        "Object.defineProperty(navigator, 'webdriver', {get: () => undefined})"
    )

    return driver


# ══════════════════════════════════════════════
#  FUNCIÓN: Pausa aleatoria (simula comportamiento humano)
# ══════════════════════════════════════════════

def pausa():
    """Espera un tiempo aleatorio para no ser detectado como bot."""
    time.sleep(random.uniform(PAUSA_MIN, PAUSA_MAX))


# ══════════════════════════════════════════════
#  FUNCIÓN: Verificar si un sitio web es válido
# ══════════════════════════════════════════════

def verificar_web(url):
    """
    Intenta acceder al sitio web.
    Retorna True si está activo, False si está caído o da error.
    """
    if not url or url.strip() == "":
        return False  # Sin URL = sin web

    # Asegurar que tenga protocolo
    if not url.startswith("http"):
        url = "https://" + url

    try:
        respuesta = requests.get(url, timeout=6, allow_redirects=True)
        # Códigos 2xx y 3xx = sitio activo
        return respuesta.status_code < 400
    except Exception:
        return False  # Error de conexión = sitio inválido


# ══════════════════════════════════════════════
#  FUNCIÓN: Generar mensaje de venta personalizado
# ══════════════════════════════════════════════

def generar_mensaje(nombre, tiene_web_invalida=False):
    """
    Crea un mensaje de venta corto y humano para el negocio.
    Varía el texto para que no suene automático.
    """
    nombre_corto = nombre.split()[0] if nombre else "equipo"

    mensajes_sin_web = [
        f"Hola, vi que {nombre} no tiene página web. Hoy en día eso significa perder clientes que buscan en Google. "
        f"Te puedo armar un sitio profesional, rápido y económico. ¿Te interesa que hablemos?",

        f"¡Hola! Estuve buscando {nombre} online y noté que no tienen web propia. "
        f"Un sitio bien hecho puede traerles muchos más clientes. "
        f"Puedo ayudarlos con eso - sin complicaciones ni contratos largos. ¿Charlamos?",

        f"Buenas! Vi que {nombre} todavía no tiene sitio web. "
        f"Con una página básica pero bien hecha pueden aparecer en Google y recibir más consultas. "
        f"Si quieren, les cuento cómo funciona - sin compromiso.",
    ]

    mensajes_web_invalida = [
        f"Hola, noté que el sitio web de {nombre} no está funcionando correctamente. "
        f"Eso puede hacer que pierdan clientes que los buscan online. "
        f"Puedo ayudarlos a arreglarlo o armar uno nuevo desde cero. ¿Les interesa?",

        f"¡Hola! Vi que la web de {nombre} tiene problemas para cargar. "
        f"Un sitio caído o lento puede alejar clientes potenciales. "
        f"Puedo solucionarlo rápido y a buen precio. ¿Hablamos?",
    ]

    if tiene_web_invalida:
        return random.choice(mensajes_web_invalida)
    else:
        return random.choice(mensajes_sin_web)


# ══════════════════════════════════════════════
#  FUNCIÓN: Extraer datos de un negocio abierto
# ══════════════════════════════════════════════

def extraer_datos_negocio(driver):
    """
    Con el panel lateral de un negocio ya abierto en Google Maps,
    extrae nombre, teléfono, dirección, reseñas y web.
    """
    datos = {
        "nombre":    "",
        "telefono":  "",
        "direccion": "",
        "resenas":   "",
        "link":      driver.current_url,
        "website":   "",
    }

    try:
        # — Nombre del negocio —
        try:
            datos["nombre"] = driver.find_element(
                By.CSS_SELECTOR, "h1.DUwDvf"
            ).text.strip()
        except NoSuchElementException:
            pass

        # — Cantidad de reseñas —
        try:
            texto_resenas = driver.find_element(
                By.CSS_SELECTOR, "span[aria-label*='reseña'], span[aria-label*='review']"
            ).get_attribute("aria-label")
            # Extraer solo el número
            numeros = re.findall(r"[\d,\.]+", texto_resenas)
            datos["resenas"] = numeros[0].replace(",", "") if numeros else ""
        except NoSuchElementException:
            pass

        # — Dirección, teléfono y web (están en botones con data-item-id) —
        botones_info = driver.find_elements(
            By.CSS_SELECTOR, "button[data-item-id], a[data-item-id]"
        )

        for btn in botones_info:
            item_id = btn.get_attribute("data-item-id") or ""
            aria    = btn.get_attribute("aria-label") or ""
            texto   = btn.text.strip()

            if "address" in item_id:
                datos["direccion"] = texto or aria.replace("Dirección: ", "")

            elif "phone" in item_id or item_id.startswith("phone"):
                datos["telefono"] = texto or re.sub(r"Teléfono:\s*", "", aria)

            elif "authority" in item_id or "web" in item_id.lower():
                # URL del sitio web
                href = btn.get_attribute("href") or texto
                datos["website"] = href.strip()

    except Exception as e:
        print(f"    [!] Error extrayendo datos: {e}")

    return datos


# ══════════════════════════════════════════════
#  FUNCIÓN PRINCIPAL: Scraping de Google Maps
# ══════════════════════════════════════════════

def scrape_gmaps(keyword, location, max_results=MAX_RESULTADOS):
    """
    Busca negocios en Google Maps y retorna lista de dicts
    con los datos de cada negocio SIN web o con web inválida.
    """
    busqueda = f"{keyword} en {location}"
    url_busqueda = f"https://www.google.com/maps/search/{busqueda.replace(' ', '+')}"

    print(f"\n🔍 Buscando: '{busqueda}' ...")
    print(f"   URL: {url_busqueda}\n")

    driver = iniciar_navegador(headless=False)  # Cambiar a True para modo sin ventana
    wait   = WebDriverWait(driver, TIMEOUT_ELEMENTO)

    resultados_finales = []

    try:
        driver.get(url_busqueda)
        pausa()

        # Aceptar cookies si aparece el popup (Google EU)
        try:
            btn_aceptar = driver.find_element(
                By.XPATH, "//button[contains(., 'Aceptar') or contains(., 'Accept')]"
            )
            btn_aceptar.click()
            pausa()
        except NoSuchElementException:
            pass

        # Esperar que cargue el panel de resultados
        try:
            wait.until(EC.presence_of_element_located(
                (By.CSS_SELECTOR, "div[role='feed']")
            ))
        except TimeoutException:
            print("[!] No se encontró el panel de resultados. ¿Captcha? Abrí el navegador y reintentá.")
            return []

        negocios_procesados = 0
        scroll_intentos     = 0

        while negocios_procesados < max_results and scroll_intentos < 15:

            # Obtener tarjetas visibles de negocios
            tarjetas = driver.find_elements(
                By.CSS_SELECTOR, "div[role='feed'] > div > div[jsaction]"
            )

            for tarjeta in tarjetas[negocios_procesados:]:

                if negocios_procesados >= max_results:
                    break

                try:
                    # Click en la tarjeta para abrir el panel lateral
                    driver.execute_script("arguments[0].scrollIntoView(true);", tarjeta)
                    pausa()
                    tarjeta.click()
                    pausa()

                    # Esperar que cargue el panel del negocio
                    wait.until(EC.presence_of_element_located(
                        (By.CSS_SELECTOR, "h1.DUwDvf")
                    ))

                    datos = extraer_datos_negocio(driver)

                    if not datos["nombre"]:
                        continue

                    negocios_procesados += 1
                    print(f"  [{negocios_procesados:02d}] {datos['nombre']}")

                    # ── FILTRO PRINCIPAL ──────────────────────────────
                    # Solo incluir si no tiene web o la web está caída
                    web_activa = False

                    if datos["website"]:
                        if VERIFICAR_WEB:
                            web_activa = verificar_web(datos["website"])
                            estado = "✅ activa" if web_activa else "❌ caída"
                            print(f"       Web: {datos['website']} → {estado}")
                        else:
                            # Sin verificación: si tiene web, la ignoramos
                            web_activa = True
                    else:
                        print(f"       Web: (sin web)")

                    if not web_activa:
                        # Generar mensaje personalizado
                        tiene_invalida = bool(datos["website"]) and not web_activa
                        datos["mensaje"] = generar_mensaje(datos["nombre"], tiene_invalida)
                        resultados_finales.append(datos)
                        print(f"       → ✔ LEAD AGREGADO (total: {len(resultados_finales)})")

                    # Volver al listado
                    driver.execute_script("window.history.go(-1)")
                    time.sleep(1.5)

                except TimeoutException:
                    print(f"       [!] Timeout abriendo negocio, saltando...")
                    try:
                        driver.execute_script("window.history.go(-1)")
                        time.sleep(1)
                    except Exception:
                        pass
                    continue

                except Exception as e:
                    print(f"       [!] Error: {e}")
                    continue

            # Scroll hacia abajo para cargar más resultados
            scroll_intentos += 1
            panel = driver.find_elements(By.CSS_SELECTOR, "div[role='feed']")
            if panel:
                driver.execute_script(
                    "arguments[0].scrollTop = arguments[0].scrollHeight", panel[0]
                )
                time.sleep(2)

    except Exception as e:
        print(f"\n❌ Error general: {e}")

    finally:
        driver.quit()

    print(f"\n✅ Scraping finalizado. Leads encontrados: {len(resultados_finales)}")
    return resultados_finales


# ══════════════════════════════════════════════
#  FUNCIÓN: Exportar a Excel con formato bonito
# ══════════════════════════════════════════════

def exportar_excel(datos, archivo=ARCHIVO_SALIDA):
    """
    Recibe la lista de negocios y genera un Excel con formato profesional.
    """
    if not datos:
        print("[!] No hay datos para exportar.")
        return

    # Crear DataFrame
    columnas = ["nombre", "telefono", "direccion", "resenas", "link", "website", "mensaje"]
    df = pd.DataFrame(datos, columns=columnas)
    df.columns = ["Nombre", "Teléfono", "Dirección", "Reseñas", "Link Google Maps", "Website", "Mensaje"]

    # Exportar con pandas primero
    df.to_excel(archivo, index=False, sheet_name="Leads")

    # ── Formatear con openpyxl ──────────────────────────────
    wb = load_workbook(archivo)
    ws = wb.active

    # Colores
    COLOR_HEADER    = "1A73E8"   # Azul Google
    COLOR_HEADER_FG = "FFFFFF"   # Texto blanco
    COLOR_FILA_PAR  = "F0F4FF"   # Azul muy claro para filas pares
    COLOR_BORDE     = "C5CAE9"

    borde = Border(
        left=Side(style="thin",   color=COLOR_BORDE),
        right=Side(style="thin",  color=COLOR_BORDE),
        top=Side(style="thin",    color=COLOR_BORDE),
        bottom=Side(style="thin", color=COLOR_BORDE),
    )

    # Anchos de columna
    anchos = {
        "A": 30,   # Nombre
        "B": 18,   # Teléfono
        "C": 35,   # Dirección
        "D": 10,   # Reseñas
        "E": 45,   # Link
        "F": 30,   # Website
        "G": 60,   # Mensaje
    }
    for col, ancho in anchos.items():
        ws.column_dimensions[col].width = ancho

    # Estilo del encabezado (fila 1)
    for celda in ws[1]:
        celda.font      = Font(bold=True, color=COLOR_HEADER_FG, size=11, name="Arial")
        celda.fill      = PatternFill("solid", fgColor=COLOR_HEADER)
        celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        celda.border    = borde

    ws.row_dimensions[1].height = 28

    # Estilo de filas de datos
    for i, fila in enumerate(ws.iter_rows(min_row=2, max_row=ws.max_row), start=1):
        color_fondo = COLOR_FILA_PAR if i % 2 == 0 else "FFFFFF"
        for celda in fila:
            celda.font      = Font(size=10, name="Arial")
            celda.fill      = PatternFill("solid", fgColor=color_fondo)
            celda.alignment = Alignment(vertical="center", wrap_text=True)
            celda.border    = borde

        ws.row_dimensions[i + 1].height = 55  # Filas más altas para el mensaje

    # Hacer los links de Maps clickeables
    col_link = 5  # Columna E
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        celda_link = row[col_link - 1]
        if celda_link.value and celda_link.value.startswith("http"):
            celda_link.hyperlink = celda_link.value
            celda_link.font = Font(
                color="1A73E8", underline="single", size=10, name="Arial"
            )

    # Congelar fila de encabezado
    ws.freeze_panes = "A2"

    # Agregar filtros
    ws.auto_filter.ref = ws.dimensions

    wb.save(archivo)
    print(f"\n📊 Excel guardado: {archivo}")
    print(f"   Filas: {len(datos)} leads exportados")


# ══════════════════════════════════════════════
#  MODO DEMO: Datos de ejemplo para probar
# ══════════════════════════════════════════════

def modo_demo():
    """
    Genera datos de ejemplo para ver cómo queda el Excel
    sin necesidad de hacer scraping real.
    Útil para mostrar el formato de salida.
    """
    print("\n[DEMO] MODO DEMO - Usando datos de ejemplo (sin scraping real)")
    datos_demo = [
        {
            "nombre":    "Parrilla Don Roberto",
            "telefono":  "+54 11 4523-1234",
            "direccion": "Av. Corrientes 1234, Buenos Aires",
            "resenas":   "47",
            "link":      "https://maps.google.com/?cid=123456",
            "website":   "",
            "mensaje":   generar_mensaje("Parrilla Don Roberto"),
        },
        {
            "nombre":    "Dental Smile Center",
            "telefono":  "+54 11 3456-7890",
            "direccion": "Calle Rivadavia 567, CABA",
            "resenas":   "112",
            "link":      "https://maps.google.com/?cid=234567",
            "website":   "http://dentalsmile-viejo.com.ar",
            "mensaje":   generar_mensaje("Dental Smile Center", tiene_web_invalida=True),
        },
        {
            "nombre":    "Hotel Las Palmas",
            "telefono":  "",
            "direccion": "Ruta 7 km 45, Mendoza",
            "resenas":   "203",
            "link":      "https://maps.google.com/?cid=345678",
            "website":   "",
            "mensaje":   generar_mensaje("Hotel Las Palmas"),
        },
        {
            "nombre":    "Ferretería El Tornillo",
            "telefono":  "+54 261 432-5678",
            "direccion": "Belgrano 890, Córdoba",
            "resenas":   "28",
            "link":      "https://maps.google.com/?cid=456789",
            "website":   "http://eltornillo-ferreteriaoff.net",
            "mensaje":   generar_mensaje("Ferretería El Tornillo", tiene_web_invalida=True),
        },
        {
            "nombre":    "Gimnasio FitBody",
            "telefono":  "+54 351 567-8901",
            "direccion": "San Martín 321, Rosario",
            "resenas":   "89",
            "link":      "https://maps.google.com/?cid=567890",
            "website":   "",
            "mensaje":   generar_mensaje("Gimnasio FitBody"),
        },
    ]
    return datos_demo


# ══════════════════════════════════════════════
#  ENTRY POINT
# ══════════════════════════════════════════════

def main():
    print("=" * 60)
    print("   [MAP] GOOGLE MAPS LEAD SCRAPER - Por Negocios Sin Web")
    print("=" * 60)

    print("\n¿Querés hacer scraping real o ver un demo?")
    print("  [1] Scraping real de Google Maps")
    print("  [2] Modo demo (datos de ejemplo, genera Excel igual)")
    print("  [3] Salir")

    opcion = input("\nElegí una opción [1/2/3]: ").strip()

    if opcion == "3":
        print("👋 ¡Hasta luego!")
        return

    if opcion == "2":
        datos = modo_demo()
    else:
        # Scraping real
        print("\n📝 Ingresá los parámetros de búsqueda:")
        keyword  = input("  Palabra clave (ej: restaurantes, dentistas): ").strip()
        location = input("  Ciudad o zona (ej: Buenos Aires, Córdoba Capital): ").strip()

        if not keyword or not location:
            print("❌ Debés ingresar palabra clave y ubicación.")
            return

        try:
            max_r = int(input(f"  ¿Cuántos negocios revisar? (por defecto {MAX_RESULTADOS}): ").strip() or MAX_RESULTADOS)
        except ValueError:
            max_r = MAX_RESULTADOS

        datos = scrape_gmaps(keyword, location, max_results=max_r)

    if datos:
        exportar_excel(datos, ARCHIVO_SALIDA)
        print(f"\n🎉 ¡Listo! Revisá el archivo: {ARCHIVO_SALIDA}")
    else:
        print("\n😕 No se encontraron leads con los filtros aplicados.")
        print("   Sugerencias:")
        print("   - Probá con una palabra clave diferente")
        print("   - Cambiá VERIFICAR_WEB = False para incluir todos los negocios sin web")
        print("   - Aumentá MAX_RESULTADOS para revisar más negocios")


if __name__ == "__main__":
    main()
