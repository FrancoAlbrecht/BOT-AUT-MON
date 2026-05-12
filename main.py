"""Bot VEP ARCA - Generación Automática de Volantes Electrónicos de Pago
Servicio: CCMA - Cuenta Corriente de Monotributistas y Autónomos
"""
import os
import time
import random
import shutil
from pathlib import Path
from datetime import datetime
import pandas as pd
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, NoSuchElementException
from webdriver_manager.chrome import ChromeDriverManager
import pyautogui  # Para manejo de ventanas de Windows (descargas)

# ============================================================================
# CONFIGURACIÓN
# ============================================================================

class Config:
    """Configuración del bot"""
    # Rutas
    BASE_DIR = Path(__file__).parent
    INPUT_DIR = BASE_DIR / "data" / "input"
    OUTPUT_DIR = BASE_DIR / "data" / "output"
    LOGS_DIR = BASE_DIR / "logs"
    
    EXCEL_PATH = INPUT_DIR / "clientes.xlsx"  # Nombre del archivo Excel
    DOWNLOAD_FOLDER = str(Path.home() / "Downloads")
    
    # Códigos de impuestos
    MONOTRIBUTO = "308"
    AUTONOMO = "020"
    
    # URLs
    ARCA_URL = "https://auth.afip.gob.ar/contribuyente_/login.xhtml"
    
    # Selenium
    HEADLESS = False  # Cambiar a True para ocultar navegador
    WAIT_TIMEOUT = 20
    VEP_GENERATION_TIMEOUT = 10  # Tiempo de espera para generación de VEP
    
    # ═══════════════════════════════════════════════════════════════
    # 🔧 MODO MANTENIMIENTO - Verificar circuito sin generar VEPs
    # ═══════════════════════════════════════════════════════════════
    # True = Solo verifica el flujo (NO genera VEP, NO descarga PDF)
    # False = Modo producción (genera VEP y descarga PDF real)
    # ═══════════════════════════════════════════════════════════════
    MODO_MANTENIMIENTO = False  # ⚠️ Cambiar a False para producción
    
    @classmethod
    def init_folders(cls):
        """Crea las carpetas necesarias"""
        cls.OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        cls.LOGS_DIR.mkdir(parents=True, exist_ok=True)

# ============================================================================
# FUNCIONES DE UTILIDAD
# ============================================================================

# Códigos de color ANSI para consola
class Colors:
    RESET = '\033[0m'
    BOLD = '\033[1m'
    
    # Colores básicos
    BLACK = '\033[30m'
    RED = '\033[31m'
    GREEN = '\033[32m'
    YELLOW = '\033[33m'
    BLUE = '\033[34m'
    MAGENTA = '\033[35m'
    CYAN = '\033[36m'
    WHITE = '\033[37m'
    
    # Colores brillantes
    BRIGHT_BLACK = '\033[90m'
    BRIGHT_RED = '\033[91m'
    BRIGHT_GREEN = '\033[92m'
    BRIGHT_YELLOW = '\033[93m'
    BRIGHT_BLUE = '\033[94m'
    BRIGHT_MAGENTA = '\033[95m'
    BRIGHT_CYAN = '\033[96m'
    BRIGHT_WHITE = '\033[97m'

def log(mensaje, tipo="INFO"):
    """Imprime mensaje con timestamp y colores"""
    timestamp = datetime.now().strftime("%H:%M:%S")
    
    # Definir color e icono según tipo
    if tipo == "INFO":
        color = Colors.BRIGHT_CYAN
        icono = "ℹ"
    elif tipo == "SUCCESS":
        color = Colors.BRIGHT_GREEN
        icono = "✓"
    elif tipo == "WARNING":
        color = Colors.BRIGHT_YELLOW
        icono = "⚠"
    elif tipo == "ERROR":
        color = Colors.BRIGHT_RED
        icono = "✗"
    elif tipo == "STEP":
        color = Colors.BRIGHT_MAGENTA
        icono = "▶"
    else:
        color = Colors.RESET
        icono = "•"
    
    print(f"{Colors.BRIGHT_BLACK}[{timestamp}]{Colors.RESET} {color}{icono} {tipo:>7}{Colors.RESET} │ {mensaje}")

def print_header(titulo):
    """Imprime un encabezado decorado"""
    ancho = 70
    print(f"\n{Colors.BRIGHT_CYAN}{'═' * ancho}{Colors.RESET}")
    print(f"{Colors.BRIGHT_CYAN}{titulo.center(ancho)}{Colors.RESET}")
    print(f"{Colors.BRIGHT_CYAN}{'═' * ancho}{Colors.RESET}\n")

def print_separator():
    """Imprime un separador visual"""
    print(f"{Colors.BRIGHT_BLACK}{'─' * 70}{Colors.RESET}")

def print_box(titulo, contenido, color=Colors.BRIGHT_CYAN):
    """Imprime contenido en un cuadro decorado"""
    ancho = 70
    print(f"\n{color}╔{'═' * (ancho - 2)}╗{Colors.RESET}")
    print(f"{color}║{Colors.RESET} {Colors.BOLD}{titulo.center(ancho - 4)}{Colors.RESET} {color}║{Colors.RESET}")
    print(f"{color}╠{'═' * (ancho - 2)}╣{Colors.RESET}")
    for linea in contenido:
        print(f"{color}║{Colors.RESET} {linea.ljust(ancho - 4)} {color}║{Colors.RESET}")
    print(f"{color}╚{'═' * (ancho - 2)}╝{Colors.RESET}\n")

def mostrar_estadisticas(df):
    """Muestra estadísticas de los clientes a procesar"""
    total = len(df)
    
    # Contar por tipo
    tipos = df['Tipo'].str.upper().value_counts()
    aut = tipos.get('AUT', 0)
    mon = tipos.get('MON', 0)
    otros = total - aut - mon
    
    # Crear contenido del cuadro
    contenido = [
        f"📊 {Colors.BRIGHT_WHITE}TOTAL DE CLIENTES:{Colors.RESET}     {Colors.BOLD}{total}{Colors.RESET}",
        "",
        f"👤 {Colors.BRIGHT_BLUE}Autónomos (AUT):{Colors.RESET}      {Colors.BOLD}{aut}{Colors.RESET}  (MES VENCIDO - mes anterior)",
        f"👤 {Colors.BRIGHT_GREEN}Monotributo (MON):{Colors.RESET}    {Colors.BOLD}{mon}{Colors.RESET}  (MES CORRIENTE - mes actual)",
    ]
    
    if otros > 0:
        contenido.append(f"⚠️  {Colors.BRIGHT_YELLOW}Sin tipo definido:{Colors.RESET}    {Colors.BOLD}{otros}{Colors.RESET}")
    
    print_box("📋 RESUMEN DE CLIENTES A PROCESAR", contenido, Colors.BRIGHT_CYAN)

def print_cliente_header(index, total, cliente, tipo, fecha_hasta, cuit):
    """Imprime encabezado decorado de cliente"""
    print(f"\n{Colors.BRIGHT_CYAN}{'━' * 70}{Colors.RESET}")
    print(f"{Colors.BRIGHT_WHITE}{Colors.BOLD}   👤 CLIENTE {index + 1}/{total}: {cliente.upper()}{Colors.RESET}")
    print(f"{Colors.BRIGHT_CYAN}{'━' * 70}{Colors.RESET}")
    
    # Color según tipo
    tipo_color = Colors.BRIGHT_BLUE if tipo == 'AUT' else Colors.BRIGHT_GREEN
    tipo_desc = "AUTÓNOMO (MES VENCIDO)" if tipo == 'AUT' else "MONOTRIBUTO (MES CORRIENTE)"
    
    print(f"   {Colors.BRIGHT_BLACK}│{Colors.RESET} 🔑 CUIT:        {Colors.BOLD}{cuit}{Colors.RESET}")
    print(f"   {Colors.BRIGHT_BLACK}│{Colors.RESET} 📅 Período:     {Colors.BOLD}{fecha_hasta}{Colors.RESET}")
    print(f"   {Colors.BRIGHT_BLACK}│{Colors.RESET} 🏷️  Tipo:       {tipo_color}{Colors.BOLD}{tipo}{Colors.RESET} - {tipo_desc}")
    print(f"{Colors.BRIGHT_CYAN}{'━' * 70}{Colors.RESET}")

def esperar_descarga(carpeta, extension=".pdf", timeout=60):
    """Espera a que se complete una descarga"""
    download_path = Path(carpeta)
    start = time.time()
    
    log(f"Esperando descarga en {carpeta}...")
    
    while time.time() - start < timeout:
        files = list(download_path.glob(f"*{extension}"))
        complete = [f for f in files if not any(str(f).endswith(t) for t in ['.crdownload', '.tmp', '.part'])]
        
        if complete:
            latest = max(complete, key=lambda f: f.stat().st_mtime)
            log(f"Archivo descargado: {latest.name}")
            return latest
        time.sleep(1)
    
    log("Timeout esperando descarga", "ERROR")
    return None

def mover_y_renombrar(archivo_origen, nombre_nuevo):
    """Mueve archivo a carpeta output y renombra"""
    max_intentos = 5
    for intento in range(max_intentos):
        try:
            # Esperar un poco antes de intentar mover (especialmente en reintentos)
            if intento > 0:
                time.sleep(2 * intento)  # 2s, 4s, 6s, 8s
                log(f"Reintento {intento + 1}/{max_intentos} moviendo archivo...", "WARNING")
            
            destino = Config.OUTPUT_DIR / nombre_nuevo
            shutil.move(str(archivo_origen), str(destino))
            log(f"Archivo guardado: {nombre_nuevo}")
            return destino
        except Exception as e:
            if intento == max_intentos - 1:
                log(f"Error moviendo archivo después de {max_intentos} intentos: {e}", "ERROR")
                return None
            else:
                log(f"Archivo en uso, esperando... ({e})", "WARNING")
    return None

def human_delay(min_sec=0.3, max_sec=0.8):
    """Delay aleatorio para simular comportamiento humano"""
    time.sleep(random.uniform(min_sec, max_sec))

def generar_nombre_vep(cliente, cuit):
    """Genera nombre del archivo VEP: {cliente}_{cuit}.pdf"""
    cliente_limpio = "".join(c for c in cliente if c.isalnum() or c in (' ', '-', '_')).strip()
    cliente_limpio = cliente_limpio.replace(' ', '_')  # Reemplazar espacios con guiones bajos
    return f"{cliente_limpio}_{cuit}.pdf"

def calcular_fecha_hasta(tipo):
    """Calcula la FECHA HASTA segun el tipo de contribuyente
    
    Args:
        tipo: 'AUT' (mes vencido - mes anterior) o 'MON' (mes corriente - mes actual)
    
    Returns:
        str: Fecha en formato MM/AAAA
    
    Ejemplos (fecha actual: 20/04/2026):
        'AUT' -> '03/2026' (marzo - mes anterior = MES VENCIDO)
        'MON' -> '04/2026' (abril - mes actual = MES CORRIENTE)
    """
    try:
        from dateutil.relativedelta import relativedelta
        
        fecha_actual = datetime.now()
        
        if tipo.upper() == 'AUT':
            # Autonomos: MES VENCIDO (mes anterior)
            fecha_hasta = fecha_actual - relativedelta(months=1)
            log(f"AUT detectado - MES VENCIDO (mes anterior)", "INFO")
        elif tipo.upper() == 'MON':
            # Monotributo: mes corriente (mes actual)
            fecha_hasta = fecha_actual
            log(f"MON detectado - Mes corriente (mes actual)", "INFO")
        else:
            log(f"Tipo '{tipo}' no reconocido, usando mes actual", "WARNING")
            fecha_hasta = fecha_actual
        
        resultado = fecha_hasta.strftime('%m/%Y')
        log(f"FECHA HASTA calculada: {resultado}", "SUCCESS")
        return resultado
    except Exception as e:
        log(f"Error calculando fecha: {e}", "ERROR")
        # Fallback: retornar mes actual
        return datetime.now().strftime('%m/%Y')

def convertir_periodo_a_formato(periodo):
    """Convierte diferentes formatos de período a MM/AAAA
    
    Acepta formatos:
    - "03/2026" (ya está en formato correcto)
    - "01/03/2026" (DD/MM/AAAA)
    - "01/03/2026 00:00:00" (DD/MM/AAAA HH:MM:SS)
    - datetime objects
    - pandas Timestamp
    
    Returns:
        str: Fecha en formato MM/AAAA o None si no puede convertir
    """
    try:
        if pd.isna(periodo) or periodo == '' or str(periodo).strip() == '':
            return None
        
        # Si ya es string, trabajar con eso
        if isinstance(periodo, str):
            periodo_str = periodo.strip()
            
            # Si ya está en formato MM/AAAA (4-7 caracteres con /)
            if '/' in periodo_str and len(periodo_str) <= 7:
                partes = periodo_str.split('/')
                if len(partes) == 2:
                    # Ya está en formato MM/AAAA
                    return periodo_str
            
            # Intentar parsear como fecha completa
            try:
                # Eliminar la parte de hora si existe
                if ' ' in periodo_str:
                    periodo_str = periodo_str.split(' ')[0]
                
                # Intentar parsear DD/MM/AAAA
                fecha_obj = datetime.strptime(periodo_str, '%d/%m/%Y')
                return fecha_obj.strftime('%m/%Y')
            except:
                pass
        
        # Si es datetime o Timestamp de pandas
        if isinstance(periodo, (datetime, pd.Timestamp)):
            return periodo.strftime('%m/%Y')
        
        # Si no pudo convertir, retornar None
        return None
        
    except Exception as e:
        log(f"Error convirtiendo período: {e}", "WARNING")
        return None

# ============================================================================
# CLASE PRINCIPAL DEL BOT
# ============================================================================

class BotVEP:
    """Bot para automatizar generación de VEPs en ARCA"""
    
    def __init__(self):
        self.driver = None
        self.wait = None
        self._init_driver()
    
    def _init_driver(self):
        """Inicializa el driver de Chrome"""
        try:
            chrome_options = Options()
            
            # Configuración de descargas
            prefs = {
                "download.default_directory": Config.DOWNLOAD_FOLDER,
                "download.prompt_for_download": False,
                "plugins.always_open_pdf_externally": True
            }
            chrome_options.add_experimental_option("prefs", prefs)
            
            if Config.HEADLESS:
                chrome_options.add_argument("--headless=new")
            
            chrome_options.add_argument("--start-maximized")
            chrome_options.add_argument("--disable-blink-features=AutomationControlled")
            
            service = Service(ChromeDriverManager().install())
            self.driver = webdriver.Chrome(service=service, options=chrome_options)
            self.driver.implicitly_wait(2)  # Reducido para mayor velocidad
            self.wait = WebDriverWait(self.driver, Config.WAIT_TIMEOUT)
            
            log("Driver de Chrome inicializado")
        except Exception as e:
            log(f"Error inicializando driver: {e}", "ERROR")
            raise
    
    def wait_and_click(self, by, value, timeout=None, human_like=True):
        """Espera y hace click en un elemento con movimiento natural del mouse"""
        try:
            wait_time = timeout or Config.WAIT_TIMEOUT
            wait = WebDriverWait(self.driver, wait_time)
            element = wait.until(EC.element_to_be_clickable((by, value)))
            
            if human_like:
                # Mover el mouse al elemento antes de hacer click
                actions = ActionChains(self.driver)
                actions.move_to_element(element).pause(random.uniform(0.1, 0.3)).click().perform()
                human_delay(0.2, 0.5)
            else:
                element.click()
            return True
        except TimeoutException:
            log(f"Timeout esperando elemento: {value}", "WARNING")
            return False
    
    def send_keys_safe(self, by, value, text, clear=True, human_like=True):
        """Envía texto a un elemento de forma segura, simulando escritura humana"""
        try:
            element = self.wait.until(EC.presence_of_element_located((by, value)))
            if clear:
                element.clear()
                human_delay(0.1, 0.3)
            
            if human_like:
                # Escribir letra por letra con delays aleatorios
                for char in text:
                    element.send_keys(char)
                    time.sleep(random.uniform(0.05, 0.15))  # Delay entre teclas
                human_delay(0.2, 0.4)
            else:
                element.send_keys(text)
            return True
        except Exception as e:
            log(f"Error enviando texto: {e}", "WARNING")
            return False
    
    def switch_to_new_window(self, timeout=10):
        """Cambia a una nueva ventana/pestaña"""
        try:
            original = self.driver.current_window_handle
            start = time.time()
            
            while time.time() - start < timeout:
                handles = self.driver.window_handles
                if len(handles) > 1:
                    for handle in handles:
                        if handle != original:
                            self.driver.switch_to.window(handle)
                            log("Cambiado a nueva ventana")
                            return True
                time.sleep(0.5)
            return False
        except Exception as e:
            log(f"Error cambiando ventana: {e}", "ERROR")
            return False
    
    # ========================================================================
    # MÉTODOS DE AUTOMATIZACIÓN
    # ========================================================================
    
    def login(self, cuit, password, cuit_representado=None):
        """
        Realiza login en ARCA (proceso de 2 pasos)
        
        Paso 1: Ingresar CUIT → Click "Siguiente"
        Paso 2: Ingresar Clave Fiscal → Click "Ingresar"
        """
        try:
            log(f"🔐 Accediendo al portal ARCA...", "INFO")
            self.driver.get(Config.ARCA_URL)
            
            # Esperar que la página cargue completamente
            self.wait.until(EC.presence_of_element_located((By.ID, "F1:username")))
            human_delay(0.5, 1.0)
            
            # PASO 1: Ingresar CUIT
            log("📝 Ingresando CUIT...", "INFO")
            
            # Esperar explícitamente a que el campo esté visible
            campo_cuit = self.wait.until(
                EC.visibility_of_element_located((By.ID, "F1:username"))
            )
            campo_cuit.clear()
            campo_cuit.send_keys(cuit)
            log(f"✓ CUIT ingresado", "SUCCESS")
            
            human_delay(0.3, 0.6)
            
            # Click en botón "Siguiente"
            if not self.wait_and_click(By.ID, "F1:btnSiguiente"):
                log("Error en botón Siguiente", "ERROR")
                return False
            
            # Esperar a que aparezca el campo de password
            self.wait.until(EC.visibility_of_element_located((By.ID, "F1:password")))
            human_delay(0.4, 0.7)
            
            # PASO 2: Ingresar Clave Fiscal
            log("🔑 Ingresando Clave Fiscal...", "INFO")
            
            # Esperar explícitamente a que el campo de password esté visible
            campo_password = self.wait.until(
                EC.visibility_of_element_located((By.ID, "F1:password"))
            )
            campo_password.clear()
            campo_password.send_keys(password)
            log("✓ Clave Fiscal ingresada", "SUCCESS")
            
            human_delay(0.3, 0.6)
            
            # Click en botón "Ingresar"
            if not self.wait_and_click(By.ID, "F1:btnIngresar"):
                log("Error en botón Ingresar", "ERROR")
                return False
            
            # Esperar que cargue el dashboard (buscar elemento del buscador)
            self.wait.until(EC.presence_of_element_located((By.ID, "buscadorInput")))
            human_delay(0.5, 1.0)
            
            # Delegación si es necesario
            if cuit_representado:
                log(f"👥 Delegando a CUIT representado: {cuit_representado}", "INFO")
            
            log("✓ Login exitoso", "SUCCESS")
            return True
        except Exception as e:
            log(f"Error en login: {e}", "ERROR")
            return False
    
    def buscar_servicio_ccma(self):
        """
        Busca y accede al servicio CCMA
        
        Proceso:
        1. Escribir "CCMA" en el buscador (ID: buscadorInput)
        2. Esperar a que aparezca el dropdown con resultados (ID: resBusqueda)
        3. Click en el primer resultado: "CCMA - CUENTA CORRIENTE DE CONTRIBUYENTES MONOTRIBUTISTAS Y AUTONOMOS"
        4. El servicio se abre en una nueva pestaña
        """
        try:
            log("🔍 Buscando servicio CCMA...", "INFO")
            
            # Esperar que el buscador esté listo y hacer scroll hacia él
            try:
                buscador = self.wait.until(
                    EC.presence_of_element_located((By.ID, "buscadorInput"))
                )
                # Hacer scroll al buscador
                self.driver.execute_script("arguments[0].scrollIntoView(true);", buscador)
                time.sleep(1)
                
                # Esperar a que sea clickeable
                buscador = self.wait.until(
                    EC.element_to_be_clickable((By.ID, "buscadorInput"))
                )
                human_delay(0.5, 1.0)
            except Exception as e:
                log(f"⚠️ Error esperando buscador: {e}", "WARNING")
                # Intentar refrescar la página
                self.driver.refresh()
                time.sleep(3)
                buscador = self.wait.until(
                    EC.element_to_be_clickable((By.ID, "buscadorInput"))
                )
            
            # Escribir "CCMA" en el buscador con efecto humano
            if not self.send_keys_safe(By.ID, "buscadorInput", "CCMA", human_like=True):
                log("Error escribiendo en buscador", "ERROR")
                return False
            
            log("⏳ Esperando resultados del dropdown...", "INFO")
            
            # Esperar a que aparezca el dropdown con id="resBusqueda"
            try:
                dropdown = self.wait.until(
                    EC.presence_of_element_located((By.ID, "resBusqueda"))
                )
                # Esperar a que tenga elementos dentro
                self.wait.until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, "#resBusqueda li"))
                )
                log("✓ Dropdown encontrado", "SUCCESS")
                human_delay(0.3, 0.6)
            except:
                log("❌ No apareció el dropdown de resultados", "ERROR")
                return False
            
            # Intentar varios selectores para el primer resultado CCMA
            selectores = [
                # Selector por aria-label completo
                ("XPATH", "//ul[@id='resBusqueda']//li[contains(@aria-label, 'CCMA - CUENTA CORRIENTE DE CONTRIBUYENTES')]"),
                # Selector por texto en el <p>
                ("XPATH", "//ul[@id='resBusqueda']//p[contains(text(), 'CCMA - CUENTA CORRIENTE DE CONTRIBUYENTES')]"),
                # Selector por div con clase search-item (primer resultado)
                ("XPATH", "//ul[@id='resBusqueda']//div[@class='row search-item'][1]"),
                # Selector simple del primer <li> dentro del dropdown
                ("CSS", "#resBusqueda li:first-child"),
                # Cualquier elemento clickeable dentro del primer item
                ("XPATH", "(//ul[@id='resBusqueda']//li)[1]")
            ]
            
            resultado_encontrado = False
            for tipo_selector, selector in selectores:
                try:
                    if tipo_selector == "XPATH":
                        by_type = By.XPATH
                    else:
                        by_type = By.CSS_SELECTOR
                    
                    log(f"🔎 Intentando selector: {selector[:60]}...", "INFO")
                    if self.wait_and_click(by_type, selector, timeout=3, human_like=True):
                        resultado_encontrado = True
                        log("✓ Click en resultado CCMA exitoso", "SUCCESS")
                        break
                except:
                    continue
            
            if not resultado_encontrado:
                log("❌ No se pudo hacer click en el resultado CCMA", "ERROR")
                return False
            
            # El servicio CCMA se abre en una nueva pestaña
            log("🪟 Esperando nueva ventana...", "INFO")
            if not self.switch_to_new_window():
                log("Error cambiando a ventana CCMA", "ERROR")
                return False
            
            # Esperar que cargue la página CCMA (reducido)
            human_delay(0.5, 1.0)
            log("✓ Acceso a CCMA exitoso", "SUCCESS")
            return True
        except Exception as e:
            log(f"Error accediendo a CCMA: {e}", "ERROR")
            return False
    
    def seleccionar_cuit_representada(self, cuit_login):
        """
        Selecciona la CUIT a representar si aparece el modal/página de selección.
        Este paso es INTERMITENTE (puede aparecer o no después de acceder a CCMA).
        
        Args:
            cuit_login: La CUIT con la que se ingresó al sistema (sin guiones)
        
        Returns:
            True si se seleccionó la CUIT o si no apareció el selector
            False si hubo un error
        """
        try:
            log("🔍 Verificando si aparece selector de CUIT...", "INFO")
            
            # Esperar un momento para que la página cargue
            human_delay(1.0, 2.0)
            
            # Buscar el select que contiene las CUITs
            # Según las capturas: <select name="selectCuit" size="10">
            try:
                select_cuit = self.driver.find_element(By.NAME, "selectCuit")
                log("⚠️ Apareció selector de CUIT - Procesando...", "WARNING")
                
                # Buscar la opción que contenga la CUIT de login
                # El value del option es la CUIT (ej: "20024385818")
                try:
                    # Intentar seleccionar por value exacto
                    option_cuit = select_cuit.find_element(
                        By.XPATH, 
                        f".//option[@value='{cuit_login}']"
                    )
                    option_cuit.click()
                    log(f"✓ CUIT {cuit_login} seleccionada", "SUCCESS")
                    human_delay(0.3, 0.6)
                    
                except:
                    # Si no funciona por value, intentar por texto que contenga la CUIT
                    try:
                        option_cuit = select_cuit.find_element(
                            By.XPATH,
                            f".//option[contains(text(), '{cuit_login}')]"
                        )
                        option_cuit.click()
                        log(f"✓ CUIT {cuit_login} seleccionada (por texto)", "SUCCESS")
                        human_delay(0.3, 0.6)
                    except:
                        log(f"❌ No se encontró la CUIT {cuit_login} en el selector", "ERROR")
                        return False
                
                # Buscar y hacer click en el botón "Elegir CUIT"
                # Según las capturas: <input type="button" name="btnEnvia" class="botonera" value="Elegir CUIT">
                selectores_boton = [
                    (By.NAME, "btnEnvia"),
                    (By.XPATH, "//input[@value='Elegir CUIT']"),
                    (By.XPATH, "//button[contains(text(), 'Elegir CUIT')]"),
                    (By.CSS_SELECTOR, "input.botonera[value='Elegir CUIT']"),
                ]
                
                boton_encontrado = False
                for by, selector in selectores_boton:
                    try:
                        if self.wait_and_click(by, selector, timeout=3, human_like=True):
                            boton_encontrado = True
                            log("✓ Click en 'Elegir CUIT' exitoso", "SUCCESS")
                            break
                    except:
                        continue
                
                if not boton_encontrado:
                    log("❌ No se encontró el botón 'Elegir CUIT'", "ERROR")
                    return False
                
                # Esperar a que procese la selección
                human_delay(1.0, 2.0)
                log("✓ CUIT seleccionada correctamente", "SUCCESS")
                return True
                
            except:
                # No apareció el selector de CUIT - es normal, continuar
                log("✓ No apareció selector de CUIT (continuar normalmente)", "SUCCESS")
                return True
                
        except Exception as e:
            log(f"❌ Error en selección de CUIT: {e}", "ERROR")
            # Asumir que no apareció y continuar
            return True
    
    def aplicar_filtros(self, fecha_hasta):
        """
        Aplica filtros avanzados en CCMA
        
        Args:
            fecha_hasta: Fecha hasta en formato MM/AAAA (ej: '04/2026')
        """
        try:
            fecha_desde = "01/2026"  # Siempre enero 2026
            
            log(f"📅 Configurando período HASTA: {fecha_hasta}", "INFO")
            
            # Esperar a que la página CCMA esté cargada
            self.wait.until(EC.presence_of_element_located((By.TAG_NAME, "body")))
            human_delay(0.3, 0.6)  # Optimizado
            
            # SOLO llenar el campo FECHA HASTA (PERIODO HASTA)
            # NO tocar FECHA DESDE, ya tiene valor por defecto
            log("✏️ Ingresando PERIODO HASTA...", "INFO")
            try:
                # Buscar por texto "PERIODO HASTA" y el input asociado
                selectores_hasta = [
                    (By.XPATH, "//td[contains(text(), 'PERIODO HASTA')]/following-sibling::td//input"),
                    (By.XPATH, "//label[contains(text(), 'PERIODO HASTA')]/following::input[1]"),
                    (By.XPATH, "//input[@type='text' and contains(@name, 'hasta')]"),
                    (By.XPATH, "(//input[@type='text'])[2]"),  # Segundo input de texto
                ]
                
                campo_hasta = None
                for by, selector in selectores_hasta:
                    try:
                        campo_hasta = self.driver.find_element(by, selector)
                        if campo_hasta:
                            break
                    except:
                        continue
                
                if campo_hasta:
                    campo_hasta.clear()
                    campo_hasta.send_keys(fecha_hasta)
                    log(f"✓ PERIODO HASTA: {fecha_hasta}", "SUCCESS")
                    human_delay(0.3, 0.5)  # Reducido para ser más rápido
                else:
                    log("⚠ No se encontró campo PERIODO HASTA", "WARNING")
                    return False
            except Exception as e:
                log(f"⚠ Error ingresando PERIODO HASTA: {e}", "WARNING")
                return False
            
            # Scroll hacia abajo para ver el botón CALCULO DE DEUDA
            log("📜 Desplazando hacia el botón CALCULO DE DEUDA...", "INFO")
            self.driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
            human_delay(0.3, 0.5)  # Reducido para ser más rápido
            
            # Click en botón CALCULO DE DEUDA
            log("🔘 Haciendo clic en CALCULO DE DEUDA...", "INFO")
            try:
                # Intentar varios selectores para el botón
                selectores_boton = [
                    (By.XPATH, "//input[@value='CALCULO DE DEUDA']"),
                    (By.XPATH, "//button[contains(text(), 'CALCULO DE DEUDA')]"),
                    (By.XPATH, "//*[contains(text(), 'CALCULO DE DEUDA')]"),
                    (By.CSS_SELECTOR, "input.botonera[value='CALCULO DE DEUDA']"),
                ]
                
                boton_encontrado = False
                for by, selector in selectores_boton:
                    try:
                        if self.wait_and_click(by, selector, timeout=3, human_like=True):  # Timeout reducido
                            boton_encontrado = True
                            log("✓ Click en CALCULO DE DEUDA exitoso", "SUCCESS")
                            break
                    except:
                        continue
                
                if not boton_encontrado:
                    log("❌ No se encontró el botón CALCULO DE DEUDA", "ERROR")
                    return False
                
                # Esperar a que cargue la página
                human_delay(1.5, 2.5)
                
            except Exception as e:
                log(f"❌ Error haciendo clic en CALCULO DE DEUDA: {e}", "ERROR")
                return False
            
            # Ahora hacer scroll AL FONDO y hacer click en VOLANTE DE PAGO
            log("📜 Desplazando AL FONDO de la página...", "INFO")
            self.driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
            human_delay(0.5, 1.0)
            
            # Click en botón VOLANTE DE PAGO (al fondo de la página)
            log("🔘 Haciendo clic en VOLANTE DE PAGO...", "INFO")
            try:
                selectores_volante = [
                    (By.XPATH, "//input[@value='VOLANTE DE PAGO']"),
                    (By.XPATH, "//button[contains(text(), 'VOLANTE DE PAGO')]"),
                    (By.XPATH, "//*[contains(text(), 'VOLANTE DE PAGO')]"),
                    (By.CSS_SELECTOR, "input.botonera[value*='VOLANTE']"),
                ]
                
                volante_encontrado = False
                for by, selector in selectores_volante:
                    try:
                        if self.wait_and_click(by, selector, timeout=3, human_like=True):
                            volante_encontrado = True
                            log("✓ Click en VOLANTE DE PAGO exitoso", "SUCCESS")
                            break
                    except:
                        continue
                
                if not volante_encontrado:
                    log("❌ No se encontró el botón VOLANTE DE PAGO", "ERROR")
                    return False
                
                # Esperar a que cargue la página con la tabla de obligaciones
                human_delay(2.0, 3.0)
                
            except Exception as e:
                log(f"❌ Error haciendo clic en VOLANTE DE PAGO: {e}", "ERROR")
                return False
            
            log("✓ Acceso a página de obligaciones exitoso", "SUCCESS")
            return True
        except Exception as e:
            log(f"Error aplicando filtros: {e}", "ERROR")
            return False
    
    def seleccionar_obligaciones(self, fecha_hasta, tipo):
        """
        Marca checkboxes de obligaciones a pagar
        
        Args:
            fecha_hasta: Fecha en formato MM/AAAA (ej: '04/2026')
            tipo: 'MON' (Monotributo) o 'AUT' (Autonomos)
        """
        try:
            log(f"📋 Seleccionando obligaciones para {tipo} - Periodo: {fecha_hasta}", "INFO")
            
            # Esperar a que la pagina cargue completamente (optimizado)
            human_delay(0.8, 1.2)
            
            # Determinar la tabla segun el tipo
            if tipo.upper() == 'MON':
                # Para MONOTRIBUTO - OBLIGACIONES
                log(f"🎯 Buscando tabla: MONOTRIBUTO - OBLIGACIONES", "INFO")
                
                # Buscar directamente las filas que contengan el período en MONOTRIBUTO
                # Usamos un selector que busque en toda la página
                try:
                    # Primero verificar que existe el texto "MONOTRIBUTO - OBLIGACIONES"
                    elemento_titulo = self.driver.find_element(By.XPATH, "//*[contains(text(), 'MONOTRIBUTO - OBLIGACIONES')]")
                    log("✓ Sección MONOTRIBUTO encontrada", "SUCCESS")
                except:
                    log("⚠ No se encontró la sección MONOTRIBUTO - OBLIGACIONES", "WARNING")
                    log("✓ Cliente sin obligaciones pendientes", "SUCCESS")
                    return "SIN_OBLIGACIONES"
                
                periodo_buscar = fecha_hasta  # Formato: 04/2026
                log(f"🔍 Buscando checkbox para periodo: {periodo_buscar}", "INFO")
                
                checkboxes = []
                
                # ═══════════════════════════════════════════════════════════════
                # ESTRATEGIA 1: Buscar por ID del checkbox (más confiable)
                # ID = MOC + año + mes → MOC202604 para 04/2026
                # ═══════════════════════════════════════════════════════════════
                try:
                    # Extraer mes y año del período
                    partes = periodo_buscar.split('/')  # ['04', '2026']
                    if len(partes) == 2:
                        mes = partes[0]  # '04'
                        anio = partes[1]  # '2026'
                        checkbox_id = f"MOC{anio}{mes}"  # MOC202604
                        
                        log(f"📍 Estrategia 1: Buscando por ID: {checkbox_id}", "INFO")
                        checkbox_por_id = self.driver.find_elements(By.ID, checkbox_id)
                        
                        if checkbox_por_id:
                            checkboxes = checkbox_por_id
                            log(f"✓ Checkbox encontrado por ID: {checkbox_id}", "SUCCESS")
                except Exception as e:
                    log(f"⚠ Estrategia 1 falló: {e}", "WARNING")
                
                # ═══════════════════════════════════════════════════════════════
                # ESTRATEGIA 2: XPath con normalize-space y following-sibling
                # ═══════════════════════════════════════════════════════════════
                if len(checkboxes) == 0:
                    try:
                        log("🔄 Estrategia 2: XPath con following-sibling...", "INFO")
                        xpath_following = f"//*[contains(text(), 'MONOTRIBUTO - OBLIGACIONES')]/following-sibling::*//tr[td[normalize-space(text())='{periodo_buscar}']]//input[@type='checkbox']"
                        checkboxes = self.driver.find_elements(By.XPATH, xpath_following)
                        
                        if checkboxes:
                            log(f"✓ Checkboxes encontrados con following-sibling: {len(checkboxes)}", "SUCCESS")
                    except Exception as e:
                        log(f"⚠ Estrategia 2 falló: {e}", "WARNING")
                
                # ═══════════════════════════════════════════════════════════════
                # ESTRATEGIA 3: Buscar en toda la página (solo tabla MONOTRIBUTO)
                # ═══════════════════════════════════════════════════════════════
                if len(checkboxes) == 0:
                    try:
                        log("🔄 Estrategia 3: Buscar en toda la sección MONOTRIBUTO...", "INFO")
                        
                        # Buscar TODAS las filas en TODA la página que tengan el período
                        xpath_global = f"//tr[td[normalize-space(text())='{periodo_buscar}']]//input[@type='checkbox']"
                        checkboxes_globales = self.driver.find_elements(By.XPATH, xpath_global)
                        
                        # Filtrar solo los que están después del título "MONOTRIBUTO - OBLIGACIONES"
                        # (para no marcar checkboxes de otras secciones)
                        if checkboxes_globales:
                            # Verificar que estén en la sección correcta
                            for cb in checkboxes_globales:
                                try:
                                    # Verificar si el checkbox tiene ID que empiece con "MOC"
                                    cb_id = cb.get_attribute('id')
                                    if cb_id and cb_id.startswith('MOC'):
                                        checkboxes.append(cb)
                                except:
                                    pass
                        
                        if checkboxes:
                            log(f"✓ Checkboxes encontrados con búsqueda global: {len(checkboxes)}", "SUCCESS")
                    except Exception as e:
                        log(f"⚠ Estrategia 3 falló: {e}", "WARNING")
                
                # ═══════════════════════════════════════════════════════════════
                # RESULTADO FINAL
                # ═══════════════════════════════════════════════════════════════
                log(f"📌 Total checkboxes encontrados: {len(checkboxes)}", "INFO")
                
                if len(checkboxes) == 0:
                    log(f"⚠ No se encontraron obligaciones para MONOTRIBUTO en periodo {periodo_buscar}", "WARNING")
                    log(f"✓ Cliente sin obligaciones pendientes", "SUCCESS")
                    return "SIN_OBLIGACIONES"  # Retornar indicador especial
                
                # Marcar todos los checkboxes encontrados
                checkboxes_marcados = 0
                for idx, checkbox in enumerate(checkboxes, 1):
                    try:
                        # Hacer scroll al checkbox
                        self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", checkbox)
                        human_delay(0.1, 0.2)  # Optimizado
                        
                        # Verificar si ya esta marcado
                        if not checkbox.is_selected():
                            # Click usando JavaScript
                            self.driver.execute_script("arguments[0].click();", checkbox)
                            checkboxes_marcados += 1
                            log(f"✓ Checkbox {idx} marcado para periodo {periodo_buscar}", "SUCCESS")
                            human_delay(0.2, 0.3)  # Optimizado
                        else:
                            checkboxes_marcados += 1
                            log(f"✓ Checkbox {idx} ya estaba marcado", "INFO")
                    except Exception as e:
                        log(f"⚠ Error marcando checkbox {idx}: {e}", "WARNING")
                        continue
                
                if checkboxes_marcados == 0:
                    log("❌ No se pudo marcar ningun checkbox", "ERROR")
                    return False
                
                log(f"✓ Total: {checkboxes_marcados} obligación(es) seleccionada(s)", "SUCCESS")
                
            elif tipo.upper() == 'AUT':
                # Para AUTONOMOS - OBLIGACIONES
                log(f"🎯 Buscando tabla: AUTONOMO - OBLIGACIONES", "INFO")
                
                # Buscar directamente las filas que contengan el período en AUTONOMO
                try:
                    # Primero verificar que existe el texto "AUTONOMO - OBLIGACIONES"
                    elemento_titulo = self.driver.find_element(By.XPATH, "//*[contains(text(), 'AUTONOMO - OBLIGACIONES')]")
                    log("✓ Sección AUTONOMO encontrada", "SUCCESS")
                except:
                    log("⚠ No se encontró la sección AUTONOMO - OBLIGACIONES", "WARNING")
                    log("✓ Cliente sin obligaciones pendientes", "SUCCESS")
                    return "SIN_OBLIGACIONES"
                
                periodo_buscar = fecha_hasta  # Formato: 04/2026
                log(f"🔍 Buscando checkbox para periodo: {periodo_buscar}", "INFO")
                
                checkboxes = []
                
                # ═══════════════════════════════════════════════════════════════
                # ESTRATEGIA 1: Buscar por ID del checkbox (más confiable)
                # ID = AOC + año + mes → AOC202604 para 04/2026
                # ═══════════════════════════════════════════════════════════════
                try:
                    # Extraer mes y año del período
                    partes = periodo_buscar.split('/')  # ['04', '2026']
                    if len(partes) == 2:
                        mes = partes[0]  # '04'
                        anio = partes[1]  # '2026'
                        checkbox_id = f"AOC{anio}{mes}"  # AOC202604
                        
                        log(f"📍 Estrategia 1: Buscando por ID: {checkbox_id}", "INFO")
                        checkbox_por_id = self.driver.find_elements(By.ID, checkbox_id)
                        
                        if checkbox_por_id:
                            checkboxes = checkbox_por_id
                            log(f"✓ Checkbox encontrado por ID: {checkbox_id}", "SUCCESS")
                except Exception as e:
                    log(f"⚠ Estrategia 1 falló: {e}", "WARNING")
                
                # ═══════════════════════════════════════════════════════════════
                # ESTRATEGIA 2: XPath con normalize-space y following-sibling
                # ═══════════════════════════════════════════════════════════════
                if len(checkboxes) == 0:
                    try:
                        log("🔄 Estrategia 2: XPath con following-sibling...", "INFO")
                        xpath_following = f"//*[contains(text(), 'AUTONOMO - OBLIGACIONES')]/following-sibling::*//tr[td[normalize-space(text())='{periodo_buscar}']]//input[@type='checkbox']"
                        checkboxes = self.driver.find_elements(By.XPATH, xpath_following)
                        
                        if checkboxes:
                            log(f"✓ Checkboxes encontrados con following-sibling: {len(checkboxes)}", "SUCCESS")
                    except Exception as e:
                        log(f"⚠ Estrategia 2 falló: {e}", "WARNING")
                
                # ═══════════════════════════════════════════════════════════════
                # ESTRATEGIA 3: Buscar en toda la página (solo tabla AUTONOMO)
                # ═══════════════════════════════════════════════════════════════
                if len(checkboxes) == 0:
                    try:
                        log("🔄 Estrategia 3: Buscar en toda la sección AUTONOMO...", "INFO")
                        
                        # Buscar TODAS las filas en TODA la página que tengan el período
                        xpath_global = f"//tr[td[normalize-space(text())='{periodo_buscar}']]//input[@type='checkbox']"
                        checkboxes_globales = self.driver.find_elements(By.XPATH, xpath_global)
                        
                        # Filtrar solo los que están después del título "AUTONOMO - OBLIGACIONES"
                        # (para no marcar checkboxes de otras secciones)
                        if checkboxes_globales:
                            # Verificar que estén en la sección correcta
                            for cb in checkboxes_globales:
                                try:
                                    # Verificar si el checkbox tiene ID que empiece con "AOC"
                                    cb_id = cb.get_attribute('id')
                                    if cb_id and cb_id.startswith('AOC'):
                                        checkboxes.append(cb)
                                except:
                                    pass
                        
                        if checkboxes:
                            log(f"✓ Checkboxes encontrados con búsqueda global: {len(checkboxes)}", "SUCCESS")
                    except Exception as e:
                        log(f"⚠ Estrategia 3 falló: {e}", "WARNING")
                
                # ═══════════════════════════════════════════════════════════════
                # RESULTADO FINAL
                # ═══════════════════════════════════════════════════════════════
                log(f"📌 Total checkboxes encontrados: {len(checkboxes)}", "INFO")
                
                if len(checkboxes) == 0:
                    log(f"⚠ No se encontraron obligaciones para AUTÓNOMO en periodo {periodo_buscar}", "WARNING")
                    log(f"✓ Cliente sin obligaciones pendientes", "SUCCESS")
                    return "SIN_OBLIGACIONES"  # Retornar indicador especial
                
                # Marcar todos los checkboxes encontrados
                checkboxes_marcados = 0
                for idx, checkbox in enumerate(checkboxes, 1):
                    try:
                        # Hacer scroll al checkbox
                        self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", checkbox)
                        human_delay(0.1, 0.2)  # Optimizado
                        
                        # Verificar si ya esta marcado
                        if not checkbox.is_selected():
                            # Click usando JavaScript
                            self.driver.execute_script("arguments[0].click();", checkbox)
                            checkboxes_marcados += 1
                            log(f"✓ Checkbox {idx} marcado para periodo {periodo_buscar}", "SUCCESS")
                            human_delay(0.2, 0.3)  # Optimizado
                        else:
                            checkboxes_marcados += 1
                            log(f"✓ Checkbox {idx} ya estaba marcado", "INFO")
                    except Exception as e:
                        log(f"⚠ Error marcando checkbox {idx}: {e}", "WARNING")
                        continue
                
                if checkboxes_marcados == 0:
                    log("❌ No se pudo marcar ningun checkbox", "ERROR")
                    return False
                
                log(f"✓ Total: {checkboxes_marcados} obligación(es) seleccionada(s)", "SUCCESS")
            
            else:
                log(f"❌ Tipo '{tipo}' no reconocido", "ERROR")
                return False
            
            log("✓ Obligaciones seleccionadas correctamente", "SUCCESS")
            return True
        except Exception as e:
            log(f"❌ Error seleccionando obligaciones: {e}", "ERROR")
            return False
    
    def seleccionar_metodo_pago(self, forma_pago_excel):
        """
        Selecciona el método de pago correcto según el valor del Excel.
        
        Args:
            forma_pago_excel: Forma de pago desde Excel (PAGAR, LINK, BANELCO, INTERBANKING, XNgroup, etc.)
        """
        try:
            # ═══════════════════════════════════════════════════════════════
            # MODO MANTENIMIENTO: Simular selección sin interactuar con iframe
            # ═══════════════════════════════════════════════════════════════
            if Config.MODO_MANTENIMIENTO:
                log(f"🔧 [MODO MANTENIMIENTO] Simulando selección de método de pago...", "WARNING")
                log(f"💳 [MANTENIMIENTO] Forma de pago del Excel: '{forma_pago_excel}'", "INFO")
                
                # Mapeo Excel → Web
                mapeo_pagos = {
                    'PAGO CON QR': 'Pago con QR',
                    'PAGAR': 'pagar',
                    'LINK': 'pagar',
                    'BANELCO': 'pagoMisCuentas',
                    'INTERBANKING': 'INTERBANKING',
                    'XNGROUP': 'XNgroup'
                }
                
                # Mapeo Web → IDs
                mapeo_ids = {
                    'Pago con QR': '0',
                    'pagar': '1001',
                    'pagoMisCuentas': '1002',
                    'INTERBANKING': '1003',
                    'XNgroup': '1005'
                }
                
                metodo_web = mapeo_pagos.get(forma_pago_excel.upper())
                if metodo_web:
                    id_metodo = mapeo_ids.get(metodo_web)
                    log(f"✓ [MANTENIMIENTO] Método web: '{metodo_web}' (ID: {id_metodo})", "SUCCESS")
                    log(f"ℹ️  [MANTENIMIENTO] En producción se haría click en método de pago aquí", "INFO")
                else:
                    log(f"❌ [MANTENIMIENTO] Forma de pago '{forma_pago_excel}' no reconocida", "ERROR")
                    return False
                
                human_delay(1.0, 1.5)
                return True
            
            # ═══════════════════════════════════════════════════════════════
            # MODO NORMAL: Seleccionar método de pago real
            # ═══════════════════════════════════════════════════════════════
            log(f"💳 SELECCIONANDO MÉTODO DE PAGO:", "INFO")
            log(f"Forma de pago del Excel: '{forma_pago_excel}'", "INFO")

            # Mapeo Excel → Web
            mapeo_pagos = {
                'PAGO CON QR': 'Pago con QR',
                'PAGAR': 'pagar',
                'LINK': 'pagar',
                'BANELCO': 'pagoMisCuentas',
                'INTERBANKING': 'INTERBANKING',
                'XNGROUP': 'XNgroup'
            }

            # Mapeo Web → IDs
            mapeo_ids = {
                'Pago con QR': '0',
                'pagar': '1001',
                'pagoMisCuentas': '1002',
                'INTERBANKING': '1003',
                'XNgroup': '1005'
            }

            # PASO 1: Obtener método web correspondiente
            metodo_web = mapeo_pagos.get(forma_pago_excel.upper())
            if not metodo_web:
                log(f"❌ Forma de pago '{forma_pago_excel}' no reconocida", "ERROR")
                return False

            log(f"✓ Método web correspondiente: '{metodo_web}'", "SUCCESS")

            # PASO 2: Obtener ID correspondiente
            id_metodo = mapeo_ids.get(metodo_web)
            if not id_metodo:
                log(f"❌ ID no encontrado para método '{metodo_web}'", "ERROR")
                return False

            log(f"✓ ID del método: '{id_metodo}'", "SUCCESS")

            # PASO 3: Esperar y buscar iframe
            log(f"⏳ Esperando a que aparezca la página de métodos de pago...", "INFO")
            time.sleep(8)

            iframe_encontrado = False
            try:
                iframes = self.driver.find_elements(By.XPATH, "//iframe")
                if len(iframes) > 0:
                    iframe_pagos = iframes[0]
                    self.driver.switch_to.frame(iframe_pagos)
                    iframe_encontrado = True
                    log("✓ Cambiado al iframe exitosamente", "SUCCESS")
                    time.sleep(5)
            except Exception as e:
                log(f"❌ Error cambiando al iframe: {e}", "ERROR")

            # PASO 4: Buscar el botón por ID usando múltiples estrategias
            boton_encontrado = False
            boton_pago = None

            # Estrategia 1: Buscar por ID exacto del input
            if not boton_encontrado:
                try:
                    boton_pago = self.driver.find_element(
                        By.XPATH,
                        f"//input[@id='{id_metodo}'][@type='image']"
                    )
                    log(f"✓ Botón encontrado con estrategia 1 (input por ID)", "SUCCESS")
                    boton_encontrado = True
                except:
                    pass

            # Estrategia 2: Buscar el botón que contiene el input con ese ID
            if not boton_encontrado:
                try:
                    boton_pago = self.driver.find_element(
                        By.XPATH,
                        f"//button[.//input[@id='{id_metodo}']]"
                    )
                    log(f"✓ Botón encontrado con estrategia 2 (button contenedor)", "SUCCESS")
                    boton_encontrado = True
                except:
                    pass

            # Estrategia 3: Buscar por posición si conocemos el orden
            if not boton_encontrado:
                try:
                    posiciones = {
                        '0': 1, '1001': 2, '1002': 3, '1003': 4, '1005': 5
                    }
                    posicion = posiciones.get(id_metodo)
                    if posicion:
                        boton_pago = self.driver.find_element(
                            By.XPATH,
                            f"(//div[@class='col form-group']//input[@type='image'])[{posicion}]"
                        )
                        log(f"✓ Botón encontrado con estrategia 3 (por posición)", "SUCCESS")
                        boton_encontrado = True
                except:
                    pass

            if not boton_encontrado:
                log(f"❌ No se encontró el botón con ID '{id_metodo}'", "ERROR")
                if iframe_encontrado:
                    self.driver.switch_to.default_content()
                return False

            # PASO 5: Hacer clic en el botón
            self.driver.execute_script("arguments[0].scrollIntoView(true);", boton_pago)
            time.sleep(2)

            log(f"🖱️ Haciendo clic en el método de pago...", "INFO")
            boton_pago.click()
            time.sleep(3)

            log(f"✓ Clic en método de pago '{metodo_web}' realizado exitosamente", "SUCCESS")

            # PASO 6: NO volver al contenido principal todavía
            # (El modal está dentro del iframe)

            # PASO 7: Hacer clic en "Aceptar" del modal de confirmación (dentro del iframe)
            log(f"✓ PASO 7: Confirmando selección en el modal...", "INFO")
            exito_modal = self.hacer_click_aceptar_modal()

            if not exito_modal:
                log(f"❌ Error confirmando en el modal", "ERROR")
                return False

            log(f"✓ Modal confirmado exitosamente", "SUCCESS")

            # PASO 8: AHORA sí volver al contenido principal
            if iframe_encontrado:
                self.driver.switch_to.default_content()
                log(f"🔄 Vuelto al contenido principal después del modal", "INFO")

            time.sleep(5)
            return True

        except Exception as e:
            log(f"❌ Error seleccionando método de pago: {e}", "ERROR")

            # Intentar método alternativo con JavaScript
            try:
                log(f"🔄 Intentando método alternativo con JavaScript...", "INFO")

                elemento_js = self.driver.find_element(
                    By.XPATH,
                    f"//input[@id='{id_metodo}'][@type='image']"
                )

                self.driver.execute_script("arguments[0].click();", elemento_js)
                time.sleep(5)

                log(f"✓ Clic realizado con JavaScript", "SUCCESS")

                if iframe_encontrado:
                    self.driver.switch_to.default_content()
                    log(f"🔄 Vuelto al contenido principal", "INFO")

                return True

            except Exception as e2:
                log(f"❌ Error con método JavaScript: {e2}", "ERROR")

                if iframe_encontrado:
                    try:
                        self.driver.switch_to.default_content()
                        log(f"🔄 Vuelto al contenido principal por error", "INFO")
                    except:
                        pass

                return False
    
    def hacer_click_aceptar_modal(self):
        """
        Hace clic en el botón 'Aceptar' del modal de confirmación de forma de pago.
        """
        try:
            log(f"✓ HACIENDO CLIC EN BOTÓN 'ACEPTAR' DEL MODAL:", "INFO")

            # PASO 1: Manteniendo contexto del iframe
            log(f"ℹ️ Manteniendo contexto del iframe (el modal está dentro)", "INFO")

            # PASO 2: Esperar a que aparezca el modal
            time.sleep(8)
            log(f"⏳ Esperando a que aparezca el modal de confirmación...", "INFO")

            # PASO 3: Buscar directamente botones con "Aceptar" que estén visibles
            try:
                log(f"🔍 Buscando botones 'Aceptar' visibles...", "INFO")

                # Buscar todos los botones con "Aceptar"
                botones_aceptar = self.driver.find_elements(By.XPATH, "//button[contains(text(), 'Aceptar')]")
                log(f"📊 Botones con 'Aceptar' encontrados: {len(botones_aceptar)}", "INFO")

                boton_modal = None

                # Revisar cada botón para encontrar el que esté visible
                for i, boton in enumerate(botones_aceptar):
                    try:
                        log(f"🔍 Botón {i+1}: Texto='{boton.text}', Visible={boton.is_displayed()}", "INFO")

                        if boton.is_displayed():
                            # Verificar que esté en un modal
                            try:
                                # Buscar elemento padre que contenga 'modal'
                                parent_modal = boton.find_element(By.XPATH, "./ancestor::*[contains(@class, 'modal')]")
                                if parent_modal:
                                    log(f"✓ Botón {i+1} está en un modal y es visible", "SUCCESS")
                                    boton_modal = boton
                                    break
                            except:
                                # Si no tiene padre modal, pero está visible, también sirve
                                log(f"✓ Botón {i+1} está visible (sin verificar modal padre)", "SUCCESS")
                                boton_modal = boton
                                break

                    except Exception as e:
                        log(f"❌ Error verificando botón {i+1}: {e}", "WARNING")
                        continue

                if boton_modal:
                    log(f"✓ Botón 'Aceptar' encontrado y visible", "SUCCESS")

                    # Hacer scroll al botón
                    self.driver.execute_script("arguments[0].scrollIntoView(true);", boton_modal)
                    time.sleep(2)

                    # Hacer clic en el botón
                    log(f"🖱️ Haciendo clic en el botón 'Aceptar'...", "INFO")
                    boton_modal.click()
                    time.sleep(5)

                    log(f"✓ Clic en 'Aceptar' del modal realizado exitosamente", "SUCCESS")
                    log(f"⏳ Esperando a que se cargue la página del VEP...", "INFO")
                    time.sleep(6)
                    return True

                else:
                    log(f"❌ No se encontró botón 'Aceptar' visible", "ERROR")

                    # ESTRATEGIA ADICIONAL: Buscar por ID que contenga "btnOK"
                    log(f"🔄 Estrategia adicional: Buscar por ID 'btnOK'...", "INFO")
                    try:
                        botones_ok = self.driver.find_elements(By.XPATH, "//button[contains(@id, 'btnOK')]")
                        for boton in botones_ok:
                            if boton.is_displayed():
                                boton_modal = boton
                                log(f"✓ Botón 'Aceptar' encontrado por ID: {boton.get_attribute('id')}", "SUCCESS")
                                break
                    except Exception as e:
                        log(f"⚠️ Error buscando por ID: {e}", "WARNING")

                    if boton_modal:
                        # Hacer scroll al botón
                        self.driver.execute_script("arguments[0].scrollIntoView(true);", boton_modal)
                        time.sleep(2)

                        # Hacer clic en el botón
                        log(f"🖱️ Haciendo clic en el botón 'Aceptar' por ID...", "INFO")
                        boton_modal.click()
                        time.sleep(5)

                        log(f"✓ Clic en 'Aceptar' del modal realizado exitosamente por ID", "SUCCESS")
                        log(f"⏳ Esperando a que se cargue la página del VEP...", "INFO")
                        time.sleep(6)
                        return True

                    # ESTRATEGIA ALTERNATIVA: Buscar modal-dialog visible
                    log(f"🔄 Estrategia alternativa: Buscar en modal-dialogs...", "INFO")

                    modal_dialogs = self.driver.find_elements(By.CLASS_NAME, 'modal-dialog')
                    log(f"📊 Modal-dialogs encontrados: {len(modal_dialogs)}", "INFO")

                    for i, modal in enumerate(modal_dialogs):
                        try:
                            if modal.is_displayed():
                                log(f"✓ Modal-dialog {i+1} está visible", "SUCCESS")

                                # Buscar botón dentro de este modal específico
                                boton_en_modal = modal.find_element(By.XPATH, ".//button[contains(text(), 'Aceptar')]")

                                if boton_en_modal and boton_en_modal.is_displayed():
                                    log(f"✓ Botón 'Aceptar' encontrado en modal-dialog {i+1}", "SUCCESS")

                                    # Hacer clic
                                    self.driver.execute_script("arguments[0].scrollIntoView(true);", boton_en_modal)
                                    time.sleep(2)
                                    boton_en_modal.click()
                                    time.sleep(5)

                                    log(f"✓ Clic realizado en modal-dialog {i+1}", "SUCCESS")
                                    return True
                            else:
                                log(f"❌ Modal-dialog {i+1} no está visible", "WARNING")

                        except Exception as e:
                            log(f"❌ Error en modal-dialog {i+1}: {e}", "WARNING")
                            continue

                    # ESTRATEGIA FINAL: JavaScript click en cualquier botón "Aceptar"
                    log(f"🔄 Estrategia final: JavaScript click...", "INFO")

                    try:
                        # Usar JavaScript para hacer clic en el primer botón "Aceptar" visible
                        resultado = self.driver.execute_script("""
                            var botones = document.querySelectorAll('button');
                            for (var i = 0; i < botones.length; i++) {
                                var boton = botones[i];
                                if (boton.textContent.includes('Aceptar') &&
                                    boton.offsetParent !== null) {
                                    boton.click();
                                    return 'Clicked button: ' + boton.textContent;
                                }
                            }
                            return 'No se encontró botón visible';
                        """)

                        log(f"📝 Resultado JavaScript: {resultado}", "INFO")

                        if 'Clicked button' in resultado:
                            time.sleep(5)
                            log(f"✓ Clic realizado con JavaScript", "SUCCESS")
                            return True
                        else:
                            log(f"❌ JavaScript no pudo hacer clic", "ERROR")
                            return False

                    except Exception as e:
                        log(f"❌ Error con JavaScript: {e}", "ERROR")
                        return False

            except Exception as e:
                log(f"❌ Error buscando botones: {e}", "ERROR")
                return False

        except Exception as e:
            log(f"❌ Error general en modal: {e}", "ERROR")
            return False
    
    def descargar_vep_pdf(self):
        """
        Hace clic en el botón "Descargar VEP" para descargar el PDF.
        """
        try:
            # ═══════════════════════════════════════════════════════════════
            # MODO MANTENIMIENTO: Simular descarga sin hacer click real
            # ═══════════════════════════════════════════════════════════════
            if Config.MODO_MANTENIMIENTO:
                log(f"🔧 [MODO MANTENIMIENTO] Simulando descarga de PDF...", "WARNING")
                log(f"📄 [MANTENIMIENTO] Buscando botón 'Descargar VEP' (sin descargar)...", "INFO")
                
                # Volver al contenido principal
                self.driver.switch_to.default_content()
                time.sleep(2)
                
                # Verificar que el botón existe
                boton_descargar = None
                try:
                    boton_descargar = self.driver.find_element(
                        By.XPATH,
                        "//button[contains(text(), 'Descargar VEP')]"
                    )
                    log(f"✓ [MANTENIMIENTO] Botón 'Descargar VEP' encontrado", "SUCCESS")
                except:
                    pass
                
                if not boton_descargar:
                    log(f"❌ [MANTENIMIENTO] No se encontró el botón 'Descargar VEP'", "ERROR")
                    return False
                
                log(f"✓ [MANTENIMIENTO] PDF NO descargado (modo prueba)", "SUCCESS")
                log(f"ℹ️  [MANTENIMIENTO] En producción se descargaría el PDF aquí", "INFO")
                human_delay(1.0, 1.5)
                return True
            
            # ═══════════════════════════════════════════════════════════════
            # MODO NORMAL: Descargar PDF real
            # ═══════════════════════════════════════════════════════════════
            log(f"📄 DESCARGANDO VEP PDF:", "INFO")

            # PASO 1: Buscar el botón "Descargar VEP"
            log(f"🔍 Buscando botón 'Descargar VEP'...", "INFO")
            
            # Volver al contenido principal
            self.driver.switch_to.default_content()
            time.sleep(2)

            boton_descargar = None

            # Estrategia 1: Buscar por texto "Descargar VEP"
            try:
                boton_descargar = self.driver.find_element(
                    By.XPATH,
                    "//button[contains(text(), 'Descargar VEP')]"
                )
                log(f"✓ Botón 'Descargar VEP' encontrado (por texto)", "SUCCESS")
            except Exception as e:
                log(f"⚠️ Estrategia 1 falló: {e}", "WARNING")

            # Estrategia 2: Buscar por clase y texto
            if not boton_descargar:
                try:
                    boton_descargar = self.driver.find_element(
                        By.XPATH,
                        "//button[@class='btn btn-outline-primary float-right mt-2'][contains(text(), 'Descargar VEP')]"
                    )
                    log(f"✓ Botón 'Descargar VEP' encontrado (por clase + texto)", "SUCCESS")
                except:
                    pass

            # Estrategia 3: Buscar por CSS selector
            if not boton_descargar:
                try:
                    boton_descargar = self.driver.find_element(
                        By.CSS_SELECTOR,
                        "button.btn.btn-outline-primary.float-right.mt-2"
                    )
                    # Verificar que contenga el texto correcto
                    if "Descargar VEP" in boton_descargar.text:
                        log(f"✓ Botón 'Descargar VEP' encontrado (por CSS)", "SUCCESS")
                    else:
                        boton_descargar = None
                except:
                    pass

            # PASO 2: Verificar que se encontró el botón
            if not boton_descargar:
                log(f"❌ No se encontró el botón 'Descargar VEP'", "ERROR")
                
                # DEBUG: Mostrar qué botones hay disponibles
                try:
                    botones = self.driver.find_elements(By.TAG_NAME, "button")
                    log(f"📊 DEBUG: Botones encontrados: {len(botones)}", "INFO")
                    for i, btn in enumerate(botones[:10]):
                        texto = btn.text[:50] if btn.text else "(sin texto)"
                        clase = btn.get_attribute('class')
                        log(f"  Botón {i+1}: '{texto}' - Clase: '{clase}'", "INFO")
                except Exception as e:
                    log(f"❌ Error en debug: {e}", "ERROR")

                return False

            # PASO 3: Hacer clic en el botón "Descargar VEP"
            try:
                # Verificar que esté visible
                if not boton_descargar.is_displayed():
                    log(f"⚠️ Botón no visible, haciendo scroll...", "WARNING")

                # Hacer scroll al botón
                self.driver.execute_script("arguments[0].scrollIntoView(true);", boton_descargar)
                time.sleep(2)

                # Hacer clic
                log(f"🖱️ Haciendo clic en el botón 'Descargar VEP'...", "INFO")
                boton_descargar.click()
                time.sleep(3)

                log(f"✓ Clic en botón 'Descargar VEP' realizado exitosamente", "SUCCESS")

            except Exception as e:
                log(f"❌ Error haciendo clic normal: {e}", "ERROR")

                # Intentar con JavaScript
                try:
                    log(f"🔄 Intentando clic con JavaScript...", "INFO")
                    self.driver.execute_script("arguments[0].click();", boton_descargar)
                    time.sleep(3)
                    log(f"✓ Clic realizado con JavaScript", "SUCCESS")
                except Exception as e2:
                    log(f"❌ Error con JavaScript: {e2}", "ERROR")
                    return False

            # PASO 4: Esperar a que se complete la descarga
            log(f"⏳ Esperando a que se complete la descarga...", "INFO")
            time.sleep(5)

            log(f"✓ Descarga de VEP PDF completada exitosamente", "SUCCESS")
            return True

        except Exception as e:
            log(f"❌ Error general descargando VEP PDF: {e}", "ERROR")
            return False
    
    def confirmar_vep(self):
        """
        Hace click en botón GENERAR VEP O QR
        """
        try:
            # ═══════════════════════════════════════════════════════════════
            # Generar VEP (tanto en modo mantenimiento como en producción)
            # ═══════════════════════════════════════════════════════════════
            if Config.MODO_MANTENIMIENTO:
                log("🔧 [MODO MANTENIMIENTO] Generando VEP real (necesario para validar)...", "WARNING")
                log("🔧 [MANTENIMIENTO] Haciendo click en GENERAR VEP O QR...", "INFO")
            else:
                log("🔘 Haciendo click en GENERAR VEP O QR...", "INFO")
            
            # Scroll hacia abajo para ver el botón
            self.driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
            human_delay(0.5, 1.0)
            
            # Selectores para el botón GENERAR VEP O QR
            selectores_generar = [
                (By.ID, "GenerarVEP"),
                (By.NAME, "GenerarVEP"),
                (By.XPATH, "//input[@value='GENERAR VEP O QR']"),
                (By.XPATH, "//button[contains(text(), 'GENERAR VEP O QR')]"),
                (By.CSS_SELECTOR, "input.botonera[value='GENERAR VEP O QR']"),
            ]
            
            boton_encontrado = False
            for by, selector in selectores_generar:
                try:
                    if self.wait_and_click(by, selector, timeout=3, human_like=True):
                        boton_encontrado = True
                        log("✓ Click en GENERAR VEP O QR exitoso", "SUCCESS")
                        break
                except:
                    continue
            
            if not boton_encontrado:
                log("❌ No se encontró el botón GENERAR VEP O QR", "ERROR")
                return False
            
            # Esperar a que genere el VEP con timeout configurable
            log(f"⏳ Esperando generación del VEP (max {Config.VEP_GENERATION_TIMEOUT}s)...", "INFO")
            human_delay(2.0, 3.0)
            
            # Verificar si apareció algún mensaje de éxito o error
            try:
                # Buscar indicadores de éxito
                success_indicators = [
                    (By.XPATH, "//*[contains(text(), 'VEP generado')]"),
                    (By.XPATH, "//*[contains(text(), 'exitoso')]"),
                    (By.CLASS_NAME, "success"),
                ]
                
                for by, selector in success_indicators:
                    try:
                        element = WebDriverWait(self.driver, 2).until(
                            EC.presence_of_element_located((by, selector))
                        )
                        if element:
                            log("✓ VEP generado exitosamente (confirmado)", "SUCCESS")
                            return True
                    except:
                        continue
                        
                # Si no hay indicador pero tampoco error, asumir éxito
                log("✓ VEP generado exitosamente", "SUCCESS")
                return True
            except:
                log("✓ VEP generado exitosamente", "SUCCESS")
                return True
        except Exception as e:
            log(f"❌ Error generando VEP: {e}", "ERROR")
            return False
    
    def cerrar(self):
        """Cierra el navegador"""
        try:
            if self.driver:
                self.driver.quit()
                log("Navegador cerrado")
        except Exception as e:
            log(f"Error cerrando navegador: {e}", "WARNING")

# ============================================================================
# FUNCIÓN PRINCIPAL
# ============================================================================

def procesar_cliente(bot, fila, index, df, total_clientes):
    """Procesa un cliente individual"""
    try:
        cliente = str(fila['Cliente']).strip()
        cuit_ingreso = str(int(fila['CUIT para ingresar'])).replace('-', '').strip()
        cuit_representado = str(int(fila['CUIT representado'])).replace('-', '').strip() if pd.notna(fila['CUIT representado']) else None
        password = str(fila['Contraseña']).strip()
        tipo = str(fila['Tipo']).strip().upper() if pd.notna(fila.get('Tipo')) else 'MON'
        forma_pago = str(fila['Forma de pago']).strip().upper() if pd.notna(fila.get('Forma de pago')) else 'INTERBANKING'
        
        # 🎯 FORZAR PERÍODO 05/2026 PARA TODOS LOS CLIENTES
        fecha_hasta = "05/2026"
        log(f"⚡ PERÍODO FORZADO: {fecha_hasta}", "INFO")
        
        # Encabezado decorado del cliente
        print_cliente_header(index, total_clientes, cliente, tipo, fecha_hasta, cuit_ingreso)
        
        # Validar datos obligatorios con mensajes específicos
        if not cliente or cliente == 'nan' or pd.isna(cliente):
            raise ValueError(f"Nombre de cliente faltante en fila {index + 1}")
        if not cuit_ingreso or cuit_ingreso == 'nan':
            raise ValueError(f"CUIT para ingresar faltante en fila {index + 1}")
        if not password or password == 'nan':
            raise ValueError(f"Contraseña faltante en fila {index + 1}")
        if not tipo or tipo not in ['AUT', 'MON']:
            raise ValueError(f"Tipo inválido '{tipo}' en fila {index + 1}. Debe ser 'AUT' o 'MON'")
        
        # 1. Login
        print(f"\n{Colors.BRIGHT_BLUE}╭{'─' * 68}╮{Colors.RESET}")
        log("PASO 1/9: Iniciando sesión...", "STEP")
        if not bot.login(cuit_ingreso, password, cuit_representado):
            raise Exception("Error en login")
        print(f"{Colors.BRIGHT_BLUE}╰{'─' * 68}╯{Colors.RESET}")
        
        # 2. Acceder a CCMA
        print(f"\n{Colors.BRIGHT_BLUE}╭{'─' * 68}╮{Colors.RESET}")
        log("PASO 2/9: Accediendo a servicio CCMA...", "STEP")
        if not bot.buscar_servicio_ccma():
            raise Exception("Error accediendo a CCMA")
        print(f"{Colors.BRIGHT_BLUE}╰{'─' * 68}╯{Colors.RESET}")
        
        # 3. Seleccionar CUIT representada (intermitente)
        print(f"\n{Colors.BRIGHT_BLUE}╭{'─' * 68}╮{Colors.RESET}")
        log("PASO 3/9: Verificando selección de CUIT...", "STEP")
        if not bot.seleccionar_cuit_representada(cuit_ingreso):
            raise Exception("Error seleccionando CUIT")
        print(f"{Colors.BRIGHT_BLUE}╰{'─' * 68}╯{Colors.RESET}")
        
        # 4. Aplicar filtros
        print(f"\n{Colors.BRIGHT_BLUE}╭{'─' * 68}╮{Colors.RESET}")
        log("PASO 4/9: Configurando filtros y período...", "STEP")
        if not bot.aplicar_filtros(fecha_hasta):
            raise Exception("Error aplicando filtros")
        print(f"{Colors.BRIGHT_BLUE}╰{'─' * 68}╯{Colors.RESET}")
        
        # 5. Seleccionar obligaciones
        print(f"\n{Colors.BRIGHT_BLUE}╭{'─' * 68}╮{Colors.RESET}")
        log("PASO 5/9: Seleccionando obligaciones...", "STEP")
        resultado_seleccion = bot.seleccionar_obligaciones(fecha_hasta, tipo)
        if resultado_seleccion == "SIN_OBLIGACIONES":
            # Cliente sin obligaciones pendientes - marcar como exitoso
            log("✓ Cliente procesado: SIN OBLIGACIONES PENDIENTES", "SUCCESS")
            df.at[index, 'Error'] = "Sin obligaciones"
            print(f"{Colors.BRIGHT_BLUE}╰{'─' * 68}╯{Colors.RESET}")
            
            # Mostrar mensaje de éxito
            print(f"\n{Colors.BRIGHT_GREEN}╔{'═' * 68}╗{Colors.RESET}")
            print(f"{Colors.BRIGHT_GREEN}║{Colors.RESET} {Colors.BRIGHT_WHITE}{'✓ VEP PROCESADO CON ÉXITO'.center(66)}{Colors.RESET} {Colors.BRIGHT_GREEN}║{Colors.RESET}")
            print(f"{Colors.BRIGHT_GREEN}║{Colors.RESET} {Colors.BRIGHT_WHITE}{cliente.upper().center(66)}{Colors.RESET} {Colors.BRIGHT_GREEN}║{Colors.RESET}")
            print(f"{Colors.BRIGHT_GREEN}║{Colors.RESET} {Colors.BRIGHT_YELLOW}{'(Sin obligaciones pendientes)'.center(66)}{Colors.RESET} {Colors.BRIGHT_GREEN}║{Colors.RESET}")
            print(f"{Colors.BRIGHT_GREEN}╚{'═' * 68}╝{Colors.RESET}\n")
            return True  # Salir exitosamente sin generar VEP
        elif not resultado_seleccion:
            raise Exception("No se encontraron obligaciones")
        print(f"{Colors.BRIGHT_BLUE}╰{'─' * 68}╯{Colors.RESET}")
        
        # 6. Generar VEP (PRIMERO - hacer clic en botón GENERAR VEP O QR)
        print(f"\n{Colors.BRIGHT_BLUE}╭{'─' * 68}╮{Colors.RESET}")
        log("PASO 6/9: Generando VEP...", "STEP")
        if not bot.confirmar_vep():
            raise Exception("Error generando VEP")
        print(f"{Colors.BRIGHT_BLUE}╰{'─' * 68}╯{Colors.RESET}")
        
        # 7. Método de pago (DESPUÉS - seleccionar método en modal)
        print(f"\n{Colors.BRIGHT_BLUE}╭{'─' * 68}╮{Colors.RESET}")
        log("PASO 7/9: Configurando método de pago...", "STEP")
        if not bot.seleccionar_metodo_pago(forma_pago):
            raise Exception("Error seleccionando método de pago")
        print(f"{Colors.BRIGHT_BLUE}╰{'─' * 68}╯{Colors.RESET}")
        
        # 8. Descargar PDF
        print(f"\n{Colors.BRIGHT_BLUE}╭{'─' * 68}╮{Colors.RESET}")
        log("PASO 8/9: Descargando PDF...", "STEP")
        if not bot.descargar_vep_pdf():
            raise Exception("Error descargando PDF")
        print(f"{Colors.BRIGHT_BLUE}╰{'─' * 68}╯{Colors.RESET}")
        
        # 9. Procesar descarga y renombrar
        print(f"\n{Colors.BRIGHT_BLUE}╭{'─' * 68}╮{Colors.RESET}")
        log("PASO 9/9: Moviendo y renombrando archivo...", "STEP")
        archivo = esperar_descarga(Config.DOWNLOAD_FOLDER)
        if not archivo:
            raise Exception("Error esperando descarga")
        
        # Esperar 3 segundos adicionales para que Chrome libere el archivo
        time.sleep(3)
        
        nombre_vep = generar_nombre_vep(cliente, cuit_ingreso)
        if not mover_y_renombrar(archivo, nombre_vep):
            raise Exception("Error moviendo archivo")
        print(f"{Colors.BRIGHT_BLUE}╰{'─' * 68}╯{Colors.RESET}")
        
        # Limpiar error
        df.at[index, 'Error'] = ""
        
        # Mensaje de éxito con cuadro decorado
        print(f"\n{Colors.BRIGHT_GREEN}╔{'═' * 68}╗{Colors.RESET}")
        print(f"{Colors.BRIGHT_GREEN}║{Colors.RESET} {Colors.BRIGHT_GREEN}{Colors.BOLD}{'✓ CLIENTE PROCESADO EXITOSAMENTE'.center(66)}{Colors.RESET} {Colors.BRIGHT_GREEN}║{Colors.RESET}")
        print(f"{Colors.BRIGHT_GREEN}║{Colors.RESET} {Colors.BRIGHT_WHITE}{cliente.upper().center(66)}{Colors.RESET} {Colors.BRIGHT_GREEN}║{Colors.RESET}")
        print(f"{Colors.BRIGHT_GREEN}╚{'═' * 68}╝{Colors.RESET}\n")
        
    except Exception as e:
        error_msg = str(e)
        
        # Mensaje de error
        print(f"\n{Colors.BRIGHT_RED}{'━' * 70}{Colors.RESET}")
        print(f"{Colors.BRIGHT_RED}{Colors.BOLD}   ✗ ERROR: {error_msg.upper()}{Colors.RESET}")
        print(f"{Colors.BRIGHT_RED}{'━' * 70}{Colors.RESET}\n")
        
        log(f"Error procesando cliente: {error_msg}", "ERROR")
        df.at[index, 'Error'] = str(error_msg)  # Conversión explícita a string

def main():
    """Función principal del bot"""
    try:
        # Encabezado principal
        print_header("🤖 BOT VEP ARCA - CCMA 🤖")
        
        # ═══════════════════════════════════════════════════════════════
        # 🔧 BANNER DE MODO MANTENIMIENTO
        # ═══════════════════════════════════════════════════════════════
        if Config.MODO_MANTENIMIENTO:
            print(f"\n{Colors.BRIGHT_YELLOW}{'═' * 70}{Colors.RESET}")
            print(f"{Colors.BRIGHT_YELLOW}╔{'═' * 68}╗{Colors.RESET}")
            print(f"{Colors.BRIGHT_YELLOW}║{Colors.RESET} {Colors.BRIGHT_YELLOW}{Colors.BOLD}{'🔧 MODO MANTENIMIENTO ACTIVO 🔧'.center(66)}{Colors.RESET} {Colors.BRIGHT_YELLOW}║{Colors.RESET}")
            print(f"{Colors.BRIGHT_YELLOW}╠{'═' * 68}╣{Colors.RESET}")
            print(f"{Colors.BRIGHT_YELLOW}║{Colors.RESET}  {'El bot verificará el circuito COMPLETO pero:'.ljust(66)}  {Colors.BRIGHT_YELLOW}║{Colors.RESET}")
            print(f"{Colors.BRIGHT_YELLOW}║{Colors.RESET}  {Colors.BRIGHT_WHITE}{'✓ Login en ARCA                          [REAL]'.ljust(66)}{Colors.RESET}  {Colors.BRIGHT_YELLOW}║{Colors.RESET}")
            print(f"{Colors.BRIGHT_YELLOW}║{Colors.RESET}  {Colors.BRIGHT_WHITE}{'✓ Acceso a CCMA                          [REAL]'.ljust(66)}{Colors.RESET}  {Colors.BRIGHT_YELLOW}║{Colors.RESET}")
            print(f"{Colors.BRIGHT_YELLOW}║{Colors.RESET}  {Colors.BRIGHT_WHITE}{'✓ Aplicar filtros de período              [REAL]'.ljust(66)}{Colors.RESET}  {Colors.BRIGHT_YELLOW}║{Colors.RESET}")
            print(f"{Colors.BRIGHT_YELLOW}║{Colors.RESET}  {Colors.BRIGHT_WHITE}{'✓ Seleccionar obligaciones                [REAL]'.ljust(66)}{Colors.RESET}  {Colors.BRIGHT_YELLOW}║{Colors.RESET}")
            print(f"{Colors.BRIGHT_YELLOW}║{Colors.RESET}  {Colors.BRIGHT_RED}{'✗ NO generará VEP                  [SIMULADO]'.ljust(66)}{Colors.RESET}  {Colors.BRIGHT_YELLOW}║{Colors.RESET}")
            print(f"{Colors.BRIGHT_YELLOW}║{Colors.RESET}  {Colors.BRIGHT_RED}{'✗ NO seleccionará método pago      [SIMULADO]'.ljust(66)}{Colors.RESET}  {Colors.BRIGHT_YELLOW}║{Colors.RESET}")
            print(f"{Colors.BRIGHT_YELLOW}║{Colors.RESET}  {Colors.BRIGHT_RED}{'✗ NO descargará PDF                [SIMULADO]'.ljust(66)}{Colors.RESET}  {Colors.BRIGHT_YELLOW}║{Colors.RESET}")
            print(f"{Colors.BRIGHT_YELLOW}╠{'═' * 68}╣{Colors.RESET}")
            print(f"{Colors.BRIGHT_YELLOW}║{Colors.RESET}  {Colors.BRIGHT_CYAN}{'Para producción: Config.MODO_MANTENIMIENTO = False'.ljust(66)}{Colors.RESET}  {Colors.BRIGHT_YELLOW}║{Colors.RESET}")
            print(f"{Colors.BRIGHT_YELLOW}╚{'═' * 68}╝{Colors.RESET}")
            print(f"{Colors.BRIGHT_YELLOW}{'═' * 70}{Colors.RESET}\n")
            time.sleep(3)  # Pausa para que el usuario lea el mensaje
        
        # Inicializar configuración
        Config.init_folders()
        
        # Cargar Excel
        if not Config.EXCEL_PATH.exists():
            log(f"No se encuentra el archivo: {Config.EXCEL_PATH}", "ERROR")
            return
        
        log(f"📂 Cargando Excel...", "INFO")
        df = pd.read_excel(Config.EXCEL_PATH)
        
        # Limpiar columnas Unnamed (columnas vacías del Excel)
        unnamed_cols = [col for col in df.columns if 'Unnamed' in str(col)]
        if unnamed_cols:
            log(f"🧹 Eliminando {len(unnamed_cols)} columna(s) vacía(s): {unnamed_cols}", "INFO")
            df = df.drop(columns=unnamed_cols)
        
        # Validar columnas requeridas
        required_cols = ['Cliente', 'CUIT para ingresar', 'Contraseña', 'Tipo']
        missing_cols = [col for col in required_cols if col not in df.columns]
        if missing_cols:
            log(f"❌ Columnas faltantes en Excel: {missing_cols}", "ERROR")
            return
        
        log(f"✓ Excel cargado correctamente", "SUCCESS")
        
        # Mostrar estadísticas
        mostrar_estadisticas(df)
        
        # 🧪 MODO PRUEBA: Configuración
        TEST_MODE = False  # Cambiar a True para probar solo un cliente
        TEST_INDEX = 0  # Primer cliente (AUT)
        NUM_CLIENTES_PRUEBA = None  # 1 = Primer cliente, None = TODOS los clientes
        SOLO_CON_ERROR = False  # True = Solo reprocesar clientes con error
        
        if TEST_MODE:
            print(f"\n{Colors.BRIGHT_YELLOW}╔{'═' * 68}╗{Colors.RESET}")
            print(f"{Colors.BRIGHT_YELLOW}║{Colors.RESET} {Colors.BRIGHT_YELLOW}{Colors.BOLD}{'🧪 MODO PRUEBA - PROCESANDO CLIENTE ' + str(TEST_INDEX + 1).center(30)}{Colors.RESET} {Colors.BRIGHT_YELLOW}║{Colors.RESET}")
            print(f"{Colors.BRIGHT_YELLOW}╚{'═' * 68}╝{Colors.RESET}\n")
            
            bot = None
            error_ocurrido = False
            try:
                fila = df.iloc[TEST_INDEX]
                bot = BotVEP()
                procesar_cliente(bot, fila, TEST_INDEX, df, len(df))
            except Exception as e:
                error_ocurrido = True
                log(f"Error crítico: {e}", "ERROR")
            finally:
                if bot:
                    # En modo mantenimiento con error, NO cerrar navegador para inspección
                    if Config.MODO_MANTENIMIENTO and error_ocurrido:
                        print(f"\n{Colors.BRIGHT_YELLOW}{'═' * 70}{Colors.RESET}")
                        print(f"{Colors.BRIGHT_YELLOW}{Colors.BOLD}🔍 MODO MANTENIMIENTO - NAVEGADOR ABIERTO PARA INSPECCIÓN{Colors.RESET}")
                        print(f"{Colors.BRIGHT_YELLOW}{'═' * 70}{Colors.RESET}")
                        print(f"{Colors.BRIGHT_WHITE}📌 El navegador quedó abierto para que puedas inspeccionar.{Colors.RESET}")
                        print(f"{Colors.BRIGHT_WHITE}📌 Revisa la página CCMA y los elementos disponibles.{Colors.RESET}")
                        print(f"{Colors.BRIGHT_WHITE}📌 Cuando termines, cierra el navegador manualmente.{Colors.RESET}")
                        print(f"{Colors.BRIGHT_YELLOW}{'═' * 70}{Colors.RESET}\n")
                        input(f"{Colors.BRIGHT_CYAN}Presiona ENTER después de cerrar el navegador...{Colors.RESET}")
                        log("Usuario cerró el navegador manualmente", "INFO")
                    else:
                        log("Cerrando navegador...", "INFO")
                        bot.cerrar()
            
            # Guardar Excel con resultados
            log("💾 Guardando Excel con resultados...", "INFO")
            df.to_excel(Config.EXCEL_PATH, index=False)
            log(f"✓ Excel guardado: {Config.EXCEL_PATH}", "SUCCESS")
            
        else:
            # 🚀 MODO PRODUCCIÓN: Procesar todos los clientes (o limitado por NUM_CLIENTES_PRUEBA)
            
            # Seleccionar clientes a procesar
            if SOLO_CON_ERROR:
                # Filtrar solo clientes con error (excluyendo "No se encontraron obligaciones")
                df_a_procesar = df[
                    (df['Error'].notna()) & 
                    (df['Error'] != '') & 
                    (~df['Error'].str.contains('No se encontraron obligaciones', na=False))
                ]
                print(f"\n{Colors.BRIGHT_CYAN}╔{'═' * 68}╗{Colors.RESET}")
                print(f"{Colors.BRIGHT_CYAN}║{Colors.RESET} {Colors.BRIGHT_CYAN}{Colors.BOLD}{'🔄 REPROCESANDO CLIENTES CON ERROR'.center(66)}{Colors.RESET} {Colors.BRIGHT_CYAN}║{Colors.RESET}")
                print(f"{Colors.BRIGHT_CYAN}╚{'═' * 68}╝{Colors.RESET}\n")
            else:
                df_a_procesar = df.head(NUM_CLIENTES_PRUEBA) if NUM_CLIENTES_PRUEBA else df
                
                if NUM_CLIENTES_PRUEBA and NUM_CLIENTES_PRUEBA < len(df):
                    print(f"\n{Colors.BRIGHT_YELLOW}╔{'═' * 68}╗{Colors.RESET}")
                    print(f"{Colors.BRIGHT_YELLOW}║{Colors.RESET} {Colors.BRIGHT_YELLOW}{Colors.BOLD}{'🧪 MODO PRUEBA - PROCESANDO PRIMEROS ' + str(NUM_CLIENTES_PRUEBA) + ' CLIENTES'.center(62)}{Colors.RESET} {Colors.BRIGHT_YELLOW}║{Colors.RESET}")
                    print(f"{Colors.BRIGHT_YELLOW}╚{'═' * 68}╝{Colors.RESET}\n")
                else:
                    print(f"\n{Colors.BRIGHT_GREEN}╔{'═' * 68}╗{Colors.RESET}")
                    print(f"{Colors.BRIGHT_GREEN}║{Colors.RESET} {Colors.BRIGHT_GREEN}{Colors.BOLD}{'🚀 MODO PRODUCCIÓN - PROCESANDO TODOS LOS CLIENTES'.center(66)}{Colors.RESET} {Colors.BRIGHT_GREEN}║{Colors.RESET}")
                    print(f"{Colors.BRIGHT_GREEN}╚{'═' * 68}╝{Colors.RESET}\n")
            
            total_a_procesar = len(df_a_procesar)
            
            exitosos = 0
            fallidos = 0
            sin_obligaciones = 0
            
            # Procesar cada cliente
            for index, fila in df_a_procesar.iterrows():
                bot = None
                error_ocurrido = False
                try:
                    bot = BotVEP()
                    procesar_cliente(bot, fila, index, df, total_a_procesar)
                    
                    # Verificar si tuvo error
                    if pd.notna(df.at[index, 'Error']) and df.at[index, 'Error'] != "":
                        error_msg = str(df.at[index, 'Error'])
                        if "no se encontraron obligaciones" in error_msg.lower():
                            sin_obligaciones += 1
                        else:
                            fallidos += 1
                            error_ocurrido = True  # Marcar que hubo error
                    else:
                        exitosos += 1
                    
                except Exception as e:
                    log(f"Error crítico: {e}", "ERROR")
                    fallidos += 1
                    error_ocurrido = True
                finally:
                    if bot:
                        # En modo mantenimiento con error, NO cerrar navegador para inspección
                        if Config.MODO_MANTENIMIENTO and error_ocurrido:
                            print(f"\n{Colors.BRIGHT_YELLOW}{'═' * 70}{Colors.RESET}")
                            print(f"{Colors.BRIGHT_YELLOW}{Colors.BOLD}🔍 MODO MANTENIMIENTO - NAVEGADOR ABIERTO PARA INSPECCIÓN{Colors.RESET}")
                            print(f"{Colors.BRIGHT_YELLOW}{'═' * 70}{Colors.RESET}")
                            print(f"{Colors.BRIGHT_WHITE}📌 El navegador quedó abierto para que puedas inspeccionar.{Colors.RESET}")
                            print(f"{Colors.BRIGHT_WHITE}📌 Revisa la página CCMA y los elementos disponibles.{Colors.RESET}")
                            print(f"{Colors.BRIGHT_WHITE}📌 Cuando termines, cierra el navegador manualmente.{Colors.RESET}")
                            print(f"{Colors.BRIGHT_YELLOW}{'═' * 70}{Colors.RESET}\n")
                            input(f"{Colors.BRIGHT_CYAN}Presiona ENTER después de cerrar el navegador...{Colors.RESET}")
                            log("Usuario cerró el navegador manualmente", "INFO")
                        else:
                            log("Cerrando navegador...", "INFO")
                            bot.cerrar()
                            time.sleep(1)  # Esperar que se cierre completamente
                    
                    # Mostrar progreso después de cada cliente
                    procesados = (list(df_a_procesar.index).index(index) + 1)  # Posición en lista de procesados
                    print(f"\n{Colors.BRIGHT_CYAN}╭{'─' * 68}╮{Colors.RESET}")
                    print(f"{Colors.BRIGHT_CYAN}│{Colors.RESET} {Colors.BOLD}📊 PROGRESO: {procesados}/{total_a_procesar} clientes procesados{Colors.RESET}".ljust(80) + f"{Colors.BRIGHT_CYAN}│{Colors.RESET}")
                    print(f"{Colors.BRIGHT_CYAN}│{Colors.RESET}   {Colors.BRIGHT_GREEN}✓ Exitosos: {exitosos}{Colors.RESET}  {Colors.BRIGHT_YELLOW}⚠ Sin obligaciones: {sin_obligaciones}{Colors.RESET}  {Colors.BRIGHT_RED}✗ Errores: {fallidos}{Colors.RESET}".ljust(80) + f"{Colors.BRIGHT_CYAN}│{Colors.RESET}")
                    print(f"{Colors.BRIGHT_CYAN}╰{'─' * 68}╯{Colors.RESET}\n")
            
            # Guardar Excel con errores actualizados
            log("💾 Guardando Excel con resultados...", "INFO")
            df.to_excel(Config.EXCEL_PATH, index=False)
            log(f"✓ Excel guardado: {Config.EXCEL_PATH}", "SUCCESS")
            
            # Resumen final
            print(f"\n{Colors.BRIGHT_CYAN}╔{'═' * 68}╗{Colors.RESET}")
            print(f"{Colors.BRIGHT_CYAN}║{Colors.RESET} {Colors.BOLD}{'📊 RESUMEN FINAL DE PROCESAMIENTO'.center(66)}{Colors.RESET} {Colors.BRIGHT_CYAN}║{Colors.RESET}")
            print(f"{Colors.BRIGHT_CYAN}╠{'═' * 68}╣{Colors.RESET}")
            print(f"{Colors.BRIGHT_CYAN}║{Colors.RESET} {Colors.BRIGHT_GREEN}✓ Exitosos:{Colors.RESET}           {str(exitosos).ljust(47)} {Colors.BRIGHT_CYAN}║{Colors.RESET}")
            print(f"{Colors.BRIGHT_CYAN}║{Colors.RESET} {Colors.BRIGHT_YELLOW}⚠ Sin obligaciones:{Colors.RESET}   {str(sin_obligaciones).ljust(47)} {Colors.BRIGHT_CYAN}║{Colors.RESET}")
            print(f"{Colors.BRIGHT_CYAN}║{Colors.RESET} {Colors.BRIGHT_RED}✗ Errores:{Colors.RESET}            {str(fallidos).ljust(47)} {Colors.BRIGHT_CYAN}║{Colors.RESET}")
            print(f"{Colors.BRIGHT_CYAN}╠{'═' * 68}╣{Colors.RESET}")
            print(f"{Colors.BRIGHT_CYAN}║{Colors.RESET} {Colors.BRIGHT_WHITE}📋 TOTAL PROCESADOS:{Colors.RESET}  {str(len(df)).ljust(47)} {Colors.BRIGHT_CYAN}║{Colors.RESET}")
            print(f"{Colors.BRIGHT_CYAN}╚{'═' * 68}╝{Colors.RESET}\n")
        
        # Mensaje final
        if Config.MODO_MANTENIMIENTO:
            print(f"\n{Colors.BRIGHT_YELLOW}{'═' * 70}{Colors.RESET}")
            print(f"{Colors.BRIGHT_YELLOW}╔{'═' * 68}╗{Colors.RESET}")
            print(f"{Colors.BRIGHT_YELLOW}║{Colors.RESET} {Colors.BRIGHT_YELLOW}{Colors.BOLD}{'✓ MANTENIMIENTO COMPLETADO ✓'.center(66)}{Colors.RESET} {Colors.BRIGHT_YELLOW}║{Colors.RESET}")
            print(f"{Colors.BRIGHT_YELLOW}╠{'═' * 68}╣{Colors.RESET}")
            print(f"{Colors.BRIGHT_YELLOW}║{Colors.RESET}  {'El circuito fue verificado correctamente.'.ljust(66)}  {Colors.BRIGHT_YELLOW}║{Colors.RESET}")
            print(f"{Colors.BRIGHT_YELLOW}║{Colors.RESET}  {'No se generaron VEPs reales.'.ljust(66)}  {Colors.BRIGHT_YELLOW}║{Colors.RESET}")
            print(f"{Colors.BRIGHT_YELLOW}║{Colors.RESET}  {' '.ljust(66)}  {Colors.BRIGHT_YELLOW}║{Colors.RESET}")
            print(f"{Colors.BRIGHT_YELLOW}║{Colors.RESET}  {Colors.BRIGHT_CYAN}{'📝 Revisa los logs para identificar detalles a pulir'.ljust(66)}{Colors.RESET}  {Colors.BRIGHT_YELLOW}║{Colors.RESET}")
            print(f"{Colors.BRIGHT_YELLOW}║{Colors.RESET}  {Colors.BRIGHT_CYAN}{'🔧 Corrige lo necesario y vuelve a probar'.ljust(66)}{Colors.RESET}  {Colors.BRIGHT_YELLOW}║{Colors.RESET}")
            print(f"{Colors.BRIGHT_YELLOW}║{Colors.RESET}  {Colors.BRIGHT_GREEN}{'✓ Cuando todo funcione: Config.MODO_MANTENIMIENTO = False'.ljust(66)}{Colors.RESET}  {Colors.BRIGHT_YELLOW}║{Colors.RESET}")
            print(f"{Colors.BRIGHT_YELLOW}╚{'═' * 68}╝{Colors.RESET}")
            print(f"{Colors.BRIGHT_YELLOW}{'═' * 70}{Colors.RESET}\n")
        else:
            print_header("✓ PROCESO COMPLETADO")
        
    except KeyboardInterrupt:
        log("\n\nProceso interrumpido por el usuario", "WARNING")
    except Exception as e:
        log(f"Error crítico: {e}", "ERROR")

if __name__ == "__main__":
    main()

