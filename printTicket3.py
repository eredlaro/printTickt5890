"""
Sistema de Impresión de Tickets para Impresora Térmica EC-5890X
Configurado para Generic / Text Only con codificación Latin-1
Requisitos: pip install pywin32 pillow
"""

import tkinter as tk
from tkinter import ttk, messagebox
from datetime import datetime
import os

# Importar win32print para impresión directa
try:
    import win32print
    WIN32_AVAILABLE = True
except ImportError:
    WIN32_AVAILABLE = False
    print("ERROR: Instala pywin32 con: pip install pywin32")

# Importar PIL para manejo de imágenes
try:
    from PIL import Image
    PIL_AVAILABLE = True
except ImportError:
    PIL_AVAILABLE = False
    print("ADVERTENCIA: Pillow no está instalado. No se podrán imprimir logos.")
    print("Ejecuta: pip install pillow")

# ====================== CONFIGURACIÓN ======================
class Config:
    """Configuración de la empresa y la impresora"""
    
    # Datos de la empresa
    EMPRESA_NOMBRE = "Soluciones America del Sureste"
    EMPRESA_RFC = "RFC: SAS180608IN4"
    EMPRESA_DIRECCION = "Calle 20 x 23 #277, Col. Miguel Aleman"
    EMPRESA_CIUDAD = "Merida, Yucatan, Mexico"
    EMPRESA_TELEFONO = "Tel: (999) 927-5000"
    
    # Leyenda del pie de página
    LEYENDA = "Gracias por su compra!\nConserve este ticket para cualquier aclaracion"
    
    # Logo de la empresa (opcional)
    # Coloca un archivo llamado "logo.png" en la misma carpeta que este script
    # Recomendaciones para el logo:
    # - Formato: PNG, JPG, BMP
    # - Tamaño recomendado: 200-300 píxeles de ancho
    # - Fondo: BLANCO (muy importante)
    # - Logo/texto: NEGRO
    # - Evitar degradados y grises
    LOGO_PATH = "logo.png"
    USAR_LOGO = True  # Cambiar a True cuando tengas un logo adecuado
    
    # Configuración de historial
    GUARDAR_HISTORIAL = True  # Guardar tickets en archivo de log
    CARPETA_LOGS = "logs"     # Carpeta donde se guardan los logs
    
    # Configuración de impresora
    # IMPORTANTE: Pon el nombre EXACTO como aparece en "Dispositivos e impresoras"
    PRINTER_NAME = "Generic / Text Only"  # Cambia esto por el nombre exacto de tu impresora
    # Ejemplos: "POS-80", "Generic / Text Only", "USB Printer", etc.
    
    # Ancho de papel (en caracteres)
    ANCHO_PAPEL = 48  # Para papel de 80mm


# ====================== MODELOS ======================
class Producto:
    """Representa un producto en el ticket"""
    
    def __init__(self, concepto, cantidad, costo_unitario):
        self.concepto = concepto
        self.cantidad = float(cantidad)
        self.costo_unitario = float(costo_unitario)
    
    @property
    def subtotal(self):
        return self.cantidad * self.costo_unitario
    
    def __str__(self):
        return f"{self.concepto} - {self.cantidad} x ${self.costo_unitario:.2f} = ${self.subtotal:.2f}"


class Ticket:
    """Representa un ticket de venta completo"""
    
    def __init__(self):
        self.productos = []
        self.fecha = datetime.now()
        self.folio = self.generar_folio()
    
    def agregar_producto(self, producto):
        self.productos.append(producto)
    
    def eliminar_producto(self, indice):
        if 0 <= indice < len(self.productos):
            self.productos.pop(indice)
    
    @property
    def subtotal(self):
        return sum(p.subtotal for p in self.productos)
    
    @property
    def iva(self):
        return self.subtotal * 0.16  # 16% de IVA
    
    @property
    def total(self):
        return self.subtotal + self.iva
    
    def generar_folio(self):
        """Genera un folio único basado en la fecha/hora"""
        return self.fecha.strftime("%Y%m%d%H%M%S")


# ====================== IMPRESORA ======================
class ImpresoraTermica:
    """Maneja la impresión en impresora térmica EC-5890X"""
    
    def __init__(self):
        if not WIN32_AVAILABLE:
            messagebox.showerror("Error", 
                               "pywin32 no está instalado.\n"
                               "Ejecuta: pip install pywin32")
    
    def imprimir_ticket(self, ticket):
        """Imprime el ticket usando comandos ESC/POS"""
        if not WIN32_AVAILABLE:
            messagebox.showerror("Error", "pywin32 no disponible")
            return False
        
        try:
            # Construir el contenido del ticket con comandos ESC/POS
            ticket_data = self._construir_ticket_escpos(ticket)
            
            # Enviar a la impresora
            self._enviar_a_impresora(ticket_data)
            
            # Guardar en historial
            if Config.GUARDAR_HISTORIAL:
                self._guardar_en_historial(ticket)
            
            return True
            
        except Exception as e:
            messagebox.showerror("Error de Impresión", 
                               f"No se pudo imprimir:\n{str(e)}\n\n"
                               f"Verifica:\n"
                               f"1. La impresora está encendida\n"
                               f"2. El nombre es: '{Config.PRINTER_NAME}'\n"
                               f"3. No hay trabajos atascados en la cola")
            return False
    
    def _construir_ticket_escpos(self, ticket):
        """Construye el ticket con comandos ESC/POS en bytes"""
        
        # Comandos ESC/POS
        ESC = b'\x1b'
        GS = b'\x1d'
        
        # Comandos básicos
        INIT = ESC + b'@'              # Inicializar impresora
        ALIGN_CENTER = ESC + b'a\x01'  # Centrar
        ALIGN_LEFT = ESC + b'a\x00'    # Izquierda
        ALIGN_RIGHT = ESC + b'a\x02'   # Derecha
        BOLD_ON = ESC + b'E\x01'       # Negrita ON
        BOLD_OFF = ESC + b'E\x00'      # Negrita OFF
        SIZE_NORMAL = GS + b'!\x00'    # Tamaño normal
        SIZE_DOUBLE = GS + b'!\x11'    # Tamaño doble
        CUT_PAPER = GS + b'V\x00'      # Cortar papel
        LF = b'\n'                     # Nueva línea
        
        # Iniciar buffer
        data = bytearray()
        
        # Inicializar impresora
        data.extend(INIT)
        
        # ===== LOGO (si existe) =====
        if Config.USAR_LOGO and os.path.exists(Config.LOGO_PATH) and PIL_AVAILABLE:
            try:
                logo_bytes = self._convertir_imagen_a_escpos(Config.LOGO_PATH)
                if logo_bytes:
                    data.extend(ALIGN_CENTER)
                    data.extend(logo_bytes)
                    data.extend(LF)
            except Exception as e:
                print(f"No se pudo cargar el logo: {e}")
        
        # ===== ENCABEZADO =====
        data.extend(ALIGN_CENTER)
        data.extend(SIZE_DOUBLE)
        data.extend(BOLD_ON)
        data.extend(self._encode_latin(Config.EMPRESA_NOMBRE))
        data.extend(LF)
        data.extend(BOLD_OFF)
        data.extend(SIZE_NORMAL)
        
        data.extend(self._encode_latin(Config.EMPRESA_RFC))
        data.extend(LF)
        data.extend(self._encode_latin(Config.EMPRESA_DIRECCION))
        data.extend(LF)
        data.extend(self._encode_latin(Config.EMPRESA_CIUDAD))
        data.extend(LF)
        data.extend(self._encode_latin(Config.EMPRESA_TELEFONO))
        data.extend(LF)
        data.extend(b'=' * Config.ANCHO_PAPEL)
        data.extend(LF)
        
        # ===== FOLIO Y FECHA =====
        data.extend(ALIGN_LEFT)
        data.extend(self._encode_latin(f"Folio: {ticket.folio}"))
        data.extend(LF)
        data.extend(self._encode_latin(f"Fecha: {ticket.fecha.strftime('%d/%m/%Y %H:%M')}"))
        data.extend(LF)
        data.extend(b'=' * Config.ANCHO_PAPEL)
        data.extend(LF)
        data.extend(LF)
        
        # ===== ENCABEZADO DE PRODUCTOS =====
        data.extend(BOLD_ON)
        header = f"{'CANT':<6}{'CONCEPTO':<22}{'P.U.':<10}{'TOTAL':>10}"
        data.extend(self._encode_latin(header))
        data.extend(LF)
        data.extend(BOLD_OFF)
        data.extend(b'-' * Config.ANCHO_PAPEL)
        data.extend(LF)
        
        # ===== PRODUCTOS =====
        for prod in ticket.productos:
            concepto = prod.concepto[:22]  # Limitar longitud
            linea = f"{prod.cantidad:<6.2f}{concepto:<22}${prod.costo_unitario:<9.2f}${prod.subtotal:>9.2f}"
            data.extend(self._encode_latin(linea))
            data.extend(LF)
        
        # ===== TOTALES =====
        data.extend(b'=' * Config.ANCHO_PAPEL)
        data.extend(LF)
        data.extend(ALIGN_RIGHT)
        data.extend(BOLD_ON)
        data.extend(self._encode_latin(f"SUBTOTAL: ${ticket.subtotal:>10.2f}"))
        #data.extend(LF)
        #data.extend(self._encode_latin(f"IVA 16%:  ${ticket.iva:>10.2f}"))
        data.extend(LF)
        data.extend(SIZE_NORMAL)
        data.extend(self._encode_latin(f"TOTAL:    ${ticket.subtotal:>10.2f}"))
        data.extend(LF)
        data.extend(BOLD_OFF)
        data.extend(SIZE_NORMAL)
        data.extend(b'=' * Config.ANCHO_PAPEL)
        data.extend(LF)
        data.extend(LF)
        
        # ===== LEYENDA =====
        data.extend(ALIGN_CENTER)
        for linea in Config.LEYENDA.split('\n'):
            data.extend(self._encode_latin(linea))
            data.extend(LF)
        
        # ===== AVANZAR PAPEL Y CORTAR =====
        data.extend(LF * 5)
        data.extend(CUT_PAPER)
        
        return bytes(data)
    
    def _encode_latin(self, texto):
        """Codifica texto a Latin-1 (ISO-8859-1) para caracteres en español"""
        # Reemplazar caracteres problemáticos
        replacements = {
            'ñ': 'n', 'Ñ': 'N',
            'á': 'a', 'é': 'e', 'í': 'i', 'ó': 'o', 'ú': 'u',
            'Á': 'A', 'É': 'E', 'Í': 'I', 'Ó': 'O', 'Ú': 'U',
            'ü': 'u', 'Ü': 'U',
            '¿': '?', '¡': '!',
            '°': 'o', '€': 'E', '£': 'L'
        }
        
        for old, new in replacements.items():
            texto = texto.replace(old, new)
        
        # Codificar a ASCII (más compatible)
        return texto.encode('ascii', errors='replace')
    
    def _convertir_imagen_a_escpos(self, ruta_imagen):
        """Convierte una imagen a formato ESC/POS para impresoras térmicas"""
        if not PIL_AVAILABLE:
            return None
        
        try:
            # Abrir imagen
            img = Image.open(ruta_imagen)
            
            # Convertir a RGB primero (para manejar transparencias)
            if img.mode == 'RGBA':
                # Crear fondo blanco
                fondo = Image.new('RGB', img.size, (255, 255, 255))
                fondo.paste(img, mask=img.split()[3])  # Usar canal alfa como máscara
                img = fondo
            elif img.mode != 'RGB':
                img = img.convert('RGB')
            
            # Convertir a escala de grises
            img = img.convert('L')
            
            # Redimensionar - ancho máximo 384 píxeles (48 bytes)
            ancho_max = 384
            if img.width > ancho_max:
                ratio = ancho_max / img.width
                nuevo_alto = int(img.height * ratio)
                img = img.resize((ancho_max, nuevo_alto), Image.Resampling.LANCZOS)
            
            # Asegurar que el ancho sea múltiplo de 8
            ancho = img.width
            if ancho % 8 != 0:
                ancho = ((ancho // 8) + 1) * 8
                nuevo_img = Image.new('L', (ancho, img.height), 255)
                nuevo_img.paste(img, ((ancho - img.width) // 2, 0))
                img = nuevo_img
            
            # Aumentar contraste antes de convertir a blanco/negro
            from PIL import ImageEnhance
            enhancer = ImageEnhance.Contrast(img)
            img = enhancer.enhance(2.0)  # Aumentar contraste
            
            # Convertir a blanco y negro con umbral ajustado
            # Valores más bajos = más sensible a lo oscuro
            img = img.point(lambda x: 0 if x < 180 else 255, '1')
            
            # Invertir la imagen (negro->blanco, blanco->negro)
            # Las impresoras térmicas esperan: 1=imprimir(negro), 0=no imprimir(blanco)
            pixels = list(img.getdata())
            ancho_bytes = ancho // 8
            alto = img.height
            
            # Construir comando ESC/POS para imprimir imagen
            GS = b'\x1d'
            data = bytearray()
            
            # Comando de imagen de trama de bits
            data.extend(GS + b'v0\x00')  # GS v 0 (modo normal)
            data.append(ancho_bytes & 0xFF)
            data.append((ancho_bytes >> 8) & 0xFF)
            data.append(alto & 0xFF)
            data.append((alto >> 8) & 0xFF)
            
            # Convertir píxeles a bytes
            for y in range(alto):
                for x in range(0, ancho, 8):
                    byte = 0
                    for bit in range(8):
                        # Invertir: si el pixel es 0 (negro en la imagen), imprimir
                        if pixels[y * ancho + x + bit] == 0:
                            byte |= (1 << (7 - bit))
                    data.append(byte)
            
            return bytes(data)
            
        except Exception as e:
            print(f"Error al convertir imagen: {e}")
            return None
    
    def _enviar_a_impresora(self, data):
        """Envía los datos directamente a la impresora usando win32print"""
        try:
            # Abrir impresora
            hprinter = win32print.OpenPrinter(Config.PRINTER_NAME)
            
            try:
                # Iniciar trabajo de impresión
                job_info = ("Ticket de Venta", None, "RAW")
                job_id = win32print.StartDocPrinter(hprinter, 1, job_info)
                
                try:
                    # Iniciar página
                    win32print.StartPagePrinter(hprinter)
                    
                    # Enviar datos
                    win32print.WritePrinter(hprinter, data)
                    
                    # Finalizar página
                    win32print.EndPagePrinter(hprinter)
                    
                finally:
                    # Finalizar documento
                    win32print.EndDocPrinter(hprinter)
                    
            finally:
                # Cerrar impresora
                win32print.ClosePrinter(hprinter)
                
        except Exception as e:
            raise Exception(f"Error al enviar a impresora: {str(e)}")
    
    def _guardar_en_historial(self, ticket):
        """Guarda el ticket en el archivo de log diario"""
        try:
            # Crear carpeta de logs si no existe
            if not os.path.exists(Config.CARPETA_LOGS):
                os.makedirs(Config.CARPETA_LOGS)
            
            # Nombre del archivo: Log-YYYY-MM-DD.txt
            fecha_archivo = ticket.fecha.strftime("%Y-%m-%d")
            nombre_archivo = f"Log-{fecha_archivo}.txt"
            ruta_archivo = os.path.join(Config.CARPETA_LOGS, nombre_archivo)
            
            # Construir el contenido del ticket en texto plano
            contenido = []
            contenido.append("=" * 60)
            contenido.append(f"TICKET #{ticket.folio}")
            contenido.append(f"Fecha de impresión: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}")
            contenido.append("=" * 60)
            contenido.append("")
            contenido.append(Config.EMPRESA_NOMBRE)
            contenido.append(Config.EMPRESA_RFC)
            contenido.append(Config.EMPRESA_DIRECCION)
            contenido.append(Config.EMPRESA_CIUDAD)
            contenido.append(Config.EMPRESA_TELEFONO)
            contenido.append("-" * 60)
            contenido.append("")
            contenido.append(f"Folio: {ticket.folio}")
            contenido.append(f"Fecha de venta: {ticket.fecha.strftime('%d/%m/%Y %H:%M')}")
            contenido.append("")
            contenido.append(f"{'CANT':<8}{'CONCEPTO':<30}{'P.UNIT':<12}{'TOTAL':>10}")
            contenido.append("-" * 60)
            
            for prod in ticket.productos:
                concepto = prod.concepto[:30]
                linea = f"{prod.cantidad:<8.2f}{concepto:<30}${prod.costo_unitario:<11.2f}${prod.subtotal:>9.2f}"
                contenido.append(linea)
            
            contenido.append("-" * 60)
            contenido.append(f"{'':>48}SUBTOTAL: ${ticket.subtotal:>10.2f}")
            #contenido.append(f"{'':>48}IVA 16%:  ${ticket.iva:>10.2f}")
            contenido.append(f"{'':>48}TOTAL:    ${ticket.subtotal:>10.2f}")
            contenido.append("=" * 60)
            contenido.append("")
            contenido.append("")
            
            # Guardar en archivo (append mode)
            with open(ruta_archivo, 'a', encoding='utf-8') as f:
                f.write('\n'.join(contenido))
            
        except Exception as e:
            print(f"Error al guardar historial: {e}")
            # No detener la impresión si falla el guardado


# ====================== INTERFAZ GRÁFICA ======================
class AplicacionTickets:
    """Interfaz gráfica principal"""
    
    def __init__(self, root):
        self.root = root
        self.root.title("Sistema de Tickets EC-5890X - Generic / Text Only  by appLR")
        self.root.geometry("900x650")
        self.root.minsize(800, 650)
        
        self.ticket = Ticket()
        self.impresora = ImpresoraTermica()
        
        self.crear_interfaz()
    
    def crear_interfaz(self):
        """Crea todos los elementos de la interfaz"""
        
        # Frame superior para captura de datos
        frame_captura = ttk.LabelFrame(self.root, text="Agregar Producto", padding=10)
        frame_captura.pack(fill='x', padx=10, pady=10)
        
        # Concepto
        ttk.Label(frame_captura, text="Concepto:").grid(row=0, column=0, sticky='w', pady=5)
        self.entry_concepto = ttk.Entry(frame_captura, width=40)
        self.entry_concepto.grid(row=0, column=1, padx=5, pady=5)
        
        # Cantidad
        ttk.Label(frame_captura, text="Cantidad:").grid(row=1, column=0, sticky='w', pady=5)
        self.entry_cantidad = ttk.Entry(frame_captura, width=15)
        self.entry_cantidad.grid(row=1, column=1, sticky='w', padx=5, pady=5)
        
        # Costo Unitario
        ttk.Label(frame_captura, text="Costo Unitario:").grid(row=2, column=0, sticky='w', pady=5)
        self.entry_costo = ttk.Entry(frame_captura, width=15)
        self.entry_costo.grid(row=2, column=1, sticky='w', padx=5, pady=5)
        
        # Botón Agregar
        ttk.Button(frame_captura, text="Agregar Producto", 
                  command=self.agregar_producto).grid(row=3, column=1, sticky='w', padx=5, pady=10)
        
        # Frame para lista de productos
        frame_productos = ttk.LabelFrame(self.root, text="Productos en el Ticket", padding=10)
        frame_productos.pack(fill='both', expand=True, padx=10, pady=10)
        
        # Treeview para mostrar productos
        columnas = ('concepto', 'cantidad', 'costo', 'subtotal')
        self.tree = ttk.Treeview(frame_productos, columns=columnas, show='headings', height=8)
        
        self.tree.heading('concepto', text='Concepto')
        self.tree.heading('cantidad', text='Cantidad')
        self.tree.heading('costo', text='Costo Unit.')
        self.tree.heading('subtotal', text='Subtotal')
        
        self.tree.column('concepto', width=350)
        self.tree.column('cantidad', width=100)
        self.tree.column('costo', width=120)
        self.tree.column('subtotal', width=120)
        
        scrollbar = ttk.Scrollbar(frame_productos, orient='vertical', command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        
        self.tree.pack(side='left', fill='both', expand=True)
        scrollbar.pack(side='right', fill='y')
        
        # Botón para eliminar producto seleccionado
        ttk.Button(frame_productos, text="Eliminar Seleccionado", 
                  command=self.eliminar_producto).pack(pady=5)
        
        # Frame para totales
        frame_totales = ttk.LabelFrame(self.root, text="Totales", padding=10)
        frame_totales.pack(fill='x', padx=10, pady=10)
        
        self.label_subtotal = ttk.Label(frame_totales, text="Subtotal: $0.00", font=('Arial', 12))
        self.label_subtotal.pack()
        
        #self.label_iva = ttk.Label(frame_totales, text="IVA (16%): $0.00", font=('Arial', 12))
        #self.label_iva.pack()
        
        self.label_total = ttk.Label(frame_totales, text="TOTAL: $0.00", font=('Arial', 14, 'bold'))
        self.label_total.pack()
        
        # Botones de acción
        frame_acciones = ttk.Frame(self.root)
        frame_acciones.pack(fill='x', padx=10, pady=10)
        
        btn_imprimir = tk.Button(frame_acciones, text="🖨️ IMPRIMIR TICKET", 
                  command=self.imprimir, bg='#4CAF50', fg='white', 
                  font=('Arial', 12, 'bold'), padx=20, pady=10)
        btn_imprimir.pack(side='left', padx=5)
        
        btn_nuevo = tk.Button(frame_acciones, text="📄 NUEVO TICKET", 
                  command=self.nuevo_ticket, bg='#2196F3', fg='white',
                  font=('Arial', 12, 'bold'), padx=20, pady=10)
        btn_nuevo.pack(side='left', padx=5)
        
        btn_salir = tk.Button(frame_acciones, text="❌ SALIR", 
                  command=self.root.quit, bg='#f44336', fg='white',
                  font=('Arial', 12, 'bold'), padx=20, pady=10)
        btn_salir.pack(side='right', padx=5)
        
        # Bind Enter key para agregar producto rápidamente
        self.entry_concepto.bind('<Return>', lambda e: self.entry_cantidad.focus())
        self.entry_cantidad.bind('<Return>', lambda e: self.entry_costo.focus())
        self.entry_costo.bind('<Return>', lambda e: self.agregar_producto())
    
    def agregar_producto(self):
        """Agrega un producto al ticket"""
        try:
            concepto = self.entry_concepto.get().strip()
            cantidad = self.entry_cantidad.get().strip()
            costo = self.entry_costo.get().strip()
            
            # Validaciones
            if not concepto:
                messagebox.showwarning("Advertencia", "Ingrese un concepto")
                self.entry_concepto.focus()
                return
            
            if not cantidad or float(cantidad) <= 0:
                messagebox.showwarning("Advertencia", "Ingrese una cantidad válida")
                self.entry_cantidad.focus()
                return
            
            if not costo or float(costo) <= 0:
                messagebox.showwarning("Advertencia", "Ingrese un costo válido")
                self.entry_costo.focus()
                return
            
            # Crear producto y agregar al ticket
            producto = Producto(concepto, cantidad, costo)
            self.ticket.agregar_producto(producto)
            
            # Agregar a la tabla
            self.tree.insert('', 'end', values=(
                producto.concepto,
                f"{producto.cantidad:.2f}",
                f"${producto.costo_unitario:.2f}",
                f"${producto.subtotal:.2f}"
            ))
            
            # Actualizar totales
            self.actualizar_totales()
            
            # Limpiar campos
            self.entry_concepto.delete(0, tk.END)
            self.entry_cantidad.delete(0, tk.END)
            self.entry_costo.delete(0, tk.END)
            self.entry_concepto.focus()
            
        except ValueError:
            messagebox.showerror("Error", "Cantidad y Costo deben ser números válidos")
    
    def eliminar_producto(self):
        """Elimina el producto seleccionado"""
        seleccion = self.tree.selection()
        if not seleccion:
            messagebox.showwarning("Advertencia", "Seleccione un producto para eliminar")
            return
        
        indice = self.tree.index(seleccion[0])
        self.ticket.eliminar_producto(indice)
        self.tree.delete(seleccion[0])
        self.actualizar_totales()
    
    def actualizar_totales(self):
        """Actualiza las etiquetas de totales"""
        self.label_subtotal.config(text=f"Subtotal: ${self.ticket.subtotal:.2f}")
        #self.label_iva.config(text=f"IVA (16%): ${self.ticket.iva:.2f}")
        self.label_total.config(text=f"TOTAL: ${self.ticket.subtotal:.2f}")
    
    def imprimir(self):
        """Imprime el ticket"""
        if not self.ticket.productos:
            messagebox.showwarning("Advertencia", "Agregue al menos un producto")
            return
        
        if self.impresora.imprimir_ticket(self.ticket):
            messagebox.showinfo("Éxito", 
                              f"Ticket impreso correctamente\n"
                              f"Folio: {self.ticket.folio}\n"
                              f"Total: ${self.ticket.subtotal:.2f}")
            self.nuevo_ticket()
    
    def nuevo_ticket(self):
        """Reinicia el ticket"""
        if self.ticket.productos:
            if not messagebox.askyesno("Confirmar", "¿Desea iniciar un nuevo ticket?"):
                return
        
        self.ticket = Ticket()
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.actualizar_totales()
        self.entry_concepto.focus()


# ====================== MAIN ======================
if __name__ == "__main__":
    if not WIN32_AVAILABLE:
        print("\n" + "="*60)
        print("ERROR: pywin32 no está instalado")
        print("Ejecuta: pip install pywin32")
        print("="*60 + "\n")
        input("Presiona Enter para salir...")
    else:
        root = tk.Tk()
        app = AplicacionTickets(root)
        root.mainloop()
