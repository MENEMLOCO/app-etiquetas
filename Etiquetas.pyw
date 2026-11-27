"""
Etiquetas de extrusión: imprime en la Brother QL-700 las etiquetas que piden las tablets.

Lee la hoja "Cola de impresión" del Google Sheets a través del script de la app de tablets,
dibuja cada etiqueta (lote, QR y datos de la bobina), la imprime con el driver de Windows
y la marca como "Impresa" (o "Error") en el Sheets.

Abrir:   doble clic en Etiquetas.pyw (o en el .exe que arma crear_exe.bat)
Prueba:  Etiquetas.pyw --simular   guarda las etiquetas como imagen en vez de imprimirlas
"""
import datetime
import json
import os
import queue
import socket
import sys
import threading
import time
import traceback
import urllib.error
import urllib.request

import tkinter as tk
from tkinter import messagebox, ttk

import qrcode
from PIL import Image, ImageDraw, ImageFont, ImageTk

APP = 'Etiquetas de extrusión'
VERSION = '1.1'
ES_WINDOWS = sys.platform == 'win32'
SIMULAR = '--simular' in sys.argv or not ES_WINDOWS
CARPETA_DATOS = os.path.join(os.environ.get('APPDATA') or os.path.expanduser('~'), 'EtiquetasExtrusion')
RUTA_CONFIG = os.path.join(CARPETA_DATOS, 'config.json')
RUTA_REGISTRO = os.path.join(CARPETA_DATOS, 'registro.log')
RUTA_HISTORIAL = os.path.join(CARPETA_DATOS, 'historial.json')
CARPETA_SIMULADAS = os.path.join(CARPETA_DATOS, 'simuladas')
PUERTO_UNICO = 47811
MAQUINAS = {'Todas': '', 'Rodofelli': 'RODOFELLI', 'Venus': 'VENUS'}
POR_DEFECTO = {'url': '', 'clave': '', 'maquina': '', 'impresora': 'Brother QL-700', 'ancho_mm': 62.0, 'alto_mm': 100.0,
               'margen_mm': 2.0, 'dpi': 300, 'girar': False, 'diseno': 'vertical', 'espejar': False, 'intervalo': 5, 'iniciar_con_windows': False}

AZUL, AZUL_OSC, TINTA, TINTA_2, FONDO, BLANCO, LINEA = '#0F6FDE', '#0B5DBD', '#2B2D35', '#676B7A', '#F3F5F9', '#FFFFFF', '#E1E5EC'
VERDE, ROJO, NARANJA, GRIS = '#0E8A5A', '#D23A52', '#C77700', '#8A8F9C'
FUENTE = 'Segoe UI' if ES_WINDOWS else 'DejaVu Sans'


# ---------- configuración, registro e historial ----------
def cargar_config():
    cfg = dict(POR_DEFECTO)
    try:
        with open(RUTA_CONFIG, encoding='utf-8') as f:
            guardada = json.load(f)
        if 'diseno' not in guardada:  # configuración de la versión 1.0: pasa al diseño vertical
            guardada['diseno'], guardada['alto_mm'] = 'vertical', 100.0
        cfg.update(guardada)
    except (OSError, ValueError):
        pass
    return cfg


def guardar_config(cfg):
    os.makedirs(CARPETA_DATOS, exist_ok=True)
    with open(RUTA_CONFIG, 'w', encoding='utf-8') as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)


def escribir_registro(msg):
    try:
        os.makedirs(CARPETA_DATOS, exist_ok=True)
        with open(RUTA_REGISTRO, 'a', encoding='utf-8') as f:
            f.write(f'{datetime.datetime.now():%d/%m/%Y %H:%M:%S}  {msg}\n')
    except OSError:
        pass


def cargar_historial():
    try:
        with open(RUTA_HISTORIAL, encoding='utf-8') as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def guardar_historial(h):
    corte = time.time() - 7 * 86400
    h = {k: v for k, v in h.items() if v.get('t', 0) > corte}
    try:
        os.makedirs(CARPETA_DATOS, exist_ok=True)
        with open(RUTA_HISTORIAL, 'w', encoding='utf-8') as f:
            json.dump(h, f, ensure_ascii=False)
    except OSError:
        pass
    return h


def iniciar_con_windows(activar):
    if not ES_WINDOWS:
        return
    import winreg
    clave = r'Software\Microsoft\Windows\CurrentVersion\Run'
    if getattr(sys, 'frozen', False):
        comando = f'"{sys.executable}"'
    else:
        pyw = os.path.join(os.path.dirname(sys.executable), 'pythonw.exe')
        comando = f'"{pyw if os.path.exists(pyw) else sys.executable}" "{os.path.abspath(__file__)}"'
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, clave, 0, winreg.KEY_SET_VALUE) as k:
        if activar:
            winreg.SetValueEx(k, 'EtiquetasExtrusion', 0, winreg.REG_SZ, comando)
        else:
            try:
                winreg.DeleteValue(k, 'EtiquetasExtrusion')
            except FileNotFoundError:
                pass


# ---------- conexión con el Sheets ----------
def llamar(cfg, accion, datos=None, **extra):
    cuerpo = json.dumps({'accion': accion, 'clave': cfg['clave'], 'datos': datos or {}, **extra}).encode('utf-8')
    req = urllib.request.Request(cfg['url'], data=cuerpo, headers={'Content-Type': 'text/plain;charset=utf-8'})
    with urllib.request.urlopen(req, timeout=40) as r:
        res = json.loads(r.read().decode('utf-8'))
    if not res.get('ok'):
        raise RuntimeError(res.get('error') or 'El Sheets respondió con un error')
    return res


# ---------- dibujo de la etiqueta ----------
def fuente(tam, negrita=False):
    nombres = (['arialbd.ttf', 'Arial Bold.ttf', 'LiberationSans-Bold.ttf', 'DejaVuSans-Bold.ttf'] if negrita
               else ['arial.ttf', 'Arial.ttf', 'LiberationSans-Regular.ttf', 'DejaVuSans.ttf'])
    for n in nombres:
        try:
            return ImageFont.truetype(n, tam)
        except OSError:
            continue
    return ImageFont.load_default()


def ajustar(draw, texto, ancho_max, tam, negrita):
    while tam > 10:
        f = fuente(tam, negrita)
        if draw.textlength(texto, font=f) <= ancho_max:
            return f
        tam -= 2
    return fuente(tam, negrita)


def recortar(draw, texto, ancho_max, f):
    texto = str(texto)
    if draw.textlength(texto, font=f) <= ancho_max:
        return texto
    while texto and draw.textlength(texto + '…', font=f) > ancho_max:
        texto = texto[:-1]
    return texto + '…'


def datos_filas(et):
    peso = et.get('Peso neto (kg)', '')
    try:
        peso = f'{float(peso):.2f} kg'.replace('.', ',')
    except (TypeError, ValueError):
        peso = f'{peso} kg'
    return [('Partida', et.get('N° de Partida', '')), ('Cliente', et.get('Cliente', '')), ('Medidas', et.get('Medidas', '')),
            ('Peso neto', peso), ('Bobina', et.get('Bobina', '')), ('Operario', str(et.get('Operador', '')).capitalize()),
            ('Fecha', et.get('Fecha y hora del pedido', ''))]


def hacer_qr(lote, lado):
    q = qrcode.QRCode(error_correction=qrcode.constants.ERROR_CORRECT_M, border=0)
    q.add_data(lote)
    q.make(fit=True)
    qr = q.make_image(fill_color='black', back_color='white').convert('L')
    return qr.resize((lado, lado), Image.NEAREST)


def dibujar_etiqueta(et, cfg):
    img = dibujar_vertical(et, cfg) if cfg.get('diseno', 'vertical') == 'vertical' else dibujar_horizontal(et, cfg)
    img = img.convert('1', dither=Image.NONE)
    if cfg.get('girar'):
        img = img.rotate(90, expand=True)
    if cfg.get('espejar'):
        img = img.transpose(Image.FLIP_LEFT_RIGHT)
    return img


def dibujar_vertical(et, cfg):
    """El mismo diseño de siempre, pero a lo largo de la cinta y más grande.

    Se dibuja la etiqueta horizontal ocupando todo el largo (alto_mm) por todo el ancho de la cinta
    (ancho_mm), con las mismas proporciones que la de 62 x 40 mm, y después se gira 90°.
    """
    escala = cfg['ancho_mm'] / 40.0  # la de antes medía 40 mm de alto
    base = dict(cfg, dpi=cfg['dpi'] * escala, margen_mm=cfg['margen_mm'],
                ancho_mm=cfg['alto_mm'] / escala, alto_mm=40.0)
    base['margen_mm'] = cfg['margen_mm'] / escala
    return dibujar_horizontal(et, base).rotate(90, expand=True)


def dibujar_horizontal(et, cfg):
    mm = cfg['dpi'] / 25.4
    W, H = round(cfg['ancho_mm'] * mm), round(cfg['alto_mm'] * mm)
    m = round(cfg['margen_mm'] * mm)
    img = Image.new('L', (W, H), 255)
    d = ImageDraw.Draw(img)
    lote = str(et.get('LOTE N°', ''))
    ancho = W - 2 * m

    y = m
    f_cab = fuente(round(2.5 * mm), True)
    d.text((m, y), 'Bobina extrudada', font=f_cab, fill=0)
    maq = str(et.get('Máquina', '')).capitalize()
    d.text((W - m - d.textlength(maq, font=f_cab), y), maq, font=f_cab, fill=0)
    y += round(3.4 * mm)
    d.line((m, y, W - m, y), fill=0, width=max(2, round(0.35 * mm)))
    y += round(1.0 * mm)

    f_lote = ajustar(d, lote, ancho, round(7.0 * mm), True)
    d.text((m, y), lote, font=f_lote, fill=0)
    y += round(f_lote.size * 1.08)

    lado_qr = min(H - m - y, round(24 * mm))
    q = qrcode.QRCode(error_correction=qrcode.constants.ERROR_CORRECT_M, border=0)
    q.add_data(lote)
    q.make(fit=True)
    qr_img = q.make_image(fill_color='black', back_color='white').convert('L').resize((lado_qr, lado_qr), Image.NEAREST)
    x_qr = W - m - lado_qr
    img.paste(qr_img, (x_qr, H - m - lado_qr))

    peso = et.get('Peso neto (kg)', '')
    try:
        peso = f'{float(peso):.2f} kg'.replace('.', ',')
    except (TypeError, ValueError):
        peso = f'{peso} kg'
    filas = [('Partida', et.get('N° de Partida', '')), ('Cliente', et.get('Cliente', '')), ('Medidas', et.get('Medidas', '')),
             ('Peso neto', peso), ('Bobina', et.get('Bobina', '')), ('Operario', str(et.get('Operador', '')).capitalize()),
             ('Fecha', et.get('Fecha y hora del pedido', ''))]
    ancho_txt = x_qr - m - round(1.5 * mm)
    paso = (H - m - y) / len(filas)
    tam = round(min(2.45 * mm, paso * 0.86))
    f_et, f_val = fuente(tam), fuente(tam, True)
    col = round(max(d.textlength(e, font=f_et) for e, _ in filas) + 1.2 * mm)
    for etq, val in filas:
        d.text((m, y), etq, font=f_et, fill=0)
        d.text((m + col, y), recortar(d, val, ancho_txt - col, f_val), font=f_val, fill=0)
        y += paso
    return img


# ---------- impresión ----------
def impresoras():
    if not ES_WINDOWS:
        return ['Brother QL-700 (simulada)']
    import win32print
    flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
    return [p[2] for p in win32print.EnumPrinters(flags)]


def imprimir(img, cfg, titulo):
    if SIMULAR:
        os.makedirs(CARPETA_SIMULADAS, exist_ok=True)
        nombre = ''.join(c if c.isalnum() or c in '-_' else '_' for c in titulo)
        img.save(os.path.join(CARPETA_SIMULADAS, f'{nombre}_{int(time.time() * 1000)}.png'))
        return
    import win32print
    import win32ui
    from PIL import ImageWin
    nombre = cfg['impresora'] or win32print.GetDefaultPrinter()
    dc = None
    try:
        dc = dc_con_tamano(nombre, cfg)
    except Exception as e:
        escribir_registro(f'No se pudo fijar el tamaño de papel ({e}); se usa el del driver')
    if dc is None:
        dc = win32ui.CreateDC()
        dc.CreatePrinterDC(nombre)
    try:
        ancho_pag, alto_pag = dc.GetDeviceCaps(8), dc.GetDeviceCaps(10)
        esc = min(ancho_pag / img.width, alto_pag / img.height)
        w, h = int(img.width * esc), int(img.height * esc)
        x, y = (ancho_pag - w) // 2, (alto_pag - h) // 2
        dc.StartDoc(titulo)
        dc.StartPage()
        ImageWin.Dib(img.convert('RGB')).draw(dc.GetHandleOutput(), (x, y, x + w, y + h))
        dc.EndPage()
        dc.EndDoc()
    finally:
        dc.DeleteDC()


def dc_con_tamano(nombre, cfg):
    """Abre la impresora pidiéndole al driver un papel del largo de la etiqueta (rollo continuo de 62 mm)."""
    import win32con
    import win32gui
    import win32print
    import win32ui
    h = win32print.OpenPrinter(nombre)
    try:
        dm = win32print.GetPrinter(h, 2)['pDevMode']
        ancho, alto = cfg['ancho_mm'], cfg['alto_mm']
        if cfg.get('girar'):
            ancho, alto = alto, ancho
        dm.Orientation = win32con.DMORIENT_PORTRAIT
        dm.PaperWidth = int(round(ancho * 10))
        dm.PaperLength = int(round(alto * 10))
        dm.Fields |= win32con.DM_ORIENTATION | win32con.DM_PAPERWIDTH | win32con.DM_PAPERLENGTH
        win32print.DocumentProperties(0, h, nombre, dm, dm, win32con.DM_IN_BUFFER | win32con.DM_OUT_BUFFER)
    finally:
        win32print.ClosePrinter(h)
    hdc = win32gui.CreateDC('WINSPOOL', nombre, dm)
    return win32ui.CreateDCFromHandle(hdc)


def etiqueta_prueba():
    ahora = datetime.datetime.now()
    return {'ID de impresión': f'PRUEBA-{ahora:%H%M%S}', 'LOTE N°': f'{ahora:%d%m%y}-RO-001', 'Máquina': 'RODOFELLI',
            'N° de Partida': 11910, 'Cliente': 'Etiqueta de prueba', 'Medidas': '55/60', 'Peso neto (kg)': 23.3,
            'Bobina': '1/3', 'Operador': 'PRUEBA', 'Fecha y hora del pedido': f'{ahora:%d/%m/%y %H:%M}', 'Copias': 1}


# ---------- trabajo en segundo plano ----------
class Trabajador(threading.Thread):
    """Revisa la cola, imprime y avisa a la ventana por una cola de eventos."""

    def __init__(self, app):
        super().__init__(daemon=True)
        self.app = app
        self.pausado = threading.Event()
        self.ya = threading.Event()

    def avisar(self, *evento):
        self.app.eventos.put(evento)

    def run(self):
        while True:
            cfg = dict(self.app.cfg)
            if self.pausado.is_set() or not cfg['url']:
                self.avisar('estado', 'pausa' if cfg['url'] else 'sin_config', '')
                self.ya.wait(1)
                self.ya.clear()
                continue
            try:
                cola = llamar(cfg, 'cola', maquina=cfg['maquina']).get('etiquetas', [])
                self.avisar('estado', 'ok', f'{len(cola)} en cola' if cola else '')
                for et in cola:
                    if self.pausado.is_set():
                        break
                    self.procesar(cfg, et)
            except (urllib.error.URLError, TimeoutError, OSError) as e:
                self.avisar('estado', 'sin_conexion', str(getattr(e, 'reason', e)))
            except Exception as e:
                self.avisar('estado', 'error', str(e))
                escribir_registro('Error: ' + traceback.format_exc().strip().splitlines()[-1])
            self.ya.wait(max(2, int(cfg['intervalo'])))
            self.ya.clear()

    def procesar(self, cfg, et):
        eid = et.get('ID de impresión')
        ya_impresa = self.app.historial.get(eid, {}).get('estado') == 'Impresa'
        if not ya_impresa:
            img = dibujar_etiqueta(et, cfg)
            copias = max(1, int(float(et.get('Copias') or 1)))
            try:
                for _ in range(copias):
                    imprimir(img, cfg, f'Etiqueta {et.get("LOTE N°")}')
            except Exception as e:
                escribir_registro(f'Error al imprimir {eid}: {e}')
                self.avisar('etiqueta', et, 'Error', str(e), img)
                llamar(cfg, 'marcar', {'id': eid, 'estado': 'Error', 'error': str(e)[:300]})
                return
            escribir_registro(f'Impresa {eid} (lote {et.get("LOTE N°")}, partida {et.get("N° de Partida")}, bobina {et.get("Bobina")})')
            self.avisar('etiqueta', et, 'Impresa', '', img)
        llamar(cfg, 'marcar', {'id': eid, 'estado': 'Impresa'})


# ---------- ventana ----------
class App:
    def __init__(self, root):
        self.root = root
        self.cfg = cargar_config()
        self.historial = cargar_historial()
        self.eventos = queue.Queue()
        self.foto = None
        self.ultima_img = None
        self.estado_actual = None
        root.title(APP + (' (modo simulación)' if SIMULAR else ''))
        root.geometry('1120x660')
        root.minsize(860, 520)
        root.configure(bg=FONDO)
        root.protocol('WM_DELETE_WINDOW', self.cerrar)
        self.estilos()
        self.armar()
        self.cargar_tabla()
        self.trabajador = Trabajador(self)
        self.trabajador.start()
        root.after(200, self.leer_eventos)
        if not self.cfg['url']:
            root.after(400, self.configurar)

    def estilos(self):
        s = ttk.Style()
        s.theme_use('clam')
        s.configure('.', font=(FUENTE, 10), background=FONDO, foreground=TINTA)
        s.configure('Card.TFrame', background=BLANCO)
        s.configure('Card.TLabel', background=BLANCO)
        s.configure('Muted.TLabel', background=BLANCO, foreground=TINTA_2)
        s.configure('H.TLabel', background=BLANCO, font=(FUENTE, 12, 'bold'))
        s.configure('Big.TLabel', background=BLANCO, font=(FUENTE, 20, 'bold'))
        s.configure('TButton', padding=(14, 8), background=BLANCO, bordercolor=LINEA, focuscolor=AZUL)
        s.map('TButton', background=[('active', '#EEF2F8'), ('disabled', FONDO)])
        s.configure('Primary.TButton', background=AZUL, foreground=BLANCO, bordercolor=AZUL)
        s.map('Primary.TButton', background=[('active', AZUL_OSC), ('disabled', '#9DBFEA')])
        s.configure('Treeview', rowheight=30, background=BLANCO, fieldbackground=BLANCO, bordercolor=LINEA)
        s.configure('Treeview.Heading', background=FONDO, foreground=TINTA_2, font=(FUENTE, 9, 'bold'), relief='flat', padding=(8, 6))
        s.map('Treeview', background=[('selected', '#DCEAFB')], foreground=[('selected', TINTA)])
        s.configure('TEntry', padding=6)
        s.configure('TCheckbutton', background=BLANCO)

    def armar(self):
        r = self.root
        barra = tk.Frame(r, bg=BLANCO, highlightthickness=1, highlightbackground=LINEA)
        barra.pack(fill='x')
        tk.Label(barra, text=APP, bg=BLANCO, fg=TINTA, font=(FUENTE, 13, 'bold')).pack(side='left', padx=(18, 12), pady=12)
        self.pastilla = tk.Label(barra, text='Iniciando…', bg=GRIS, fg=BLANCO, font=(FUENTE, 9, 'bold'), padx=10, pady=3)
        self.pastilla.pack(side='left')
        self.detalle = tk.Label(barra, text='', bg=BLANCO, fg=TINTA_2, font=(FUENTE, 9))
        self.detalle.pack(side='left', padx=10)
        ttk.Button(barra, text='Configuración', command=self.configurar).pack(side='right', padx=(6, 14), pady=8)
        self.btn_pausa = ttk.Button(barra, text='Pausar', command=self.pausar)
        self.btn_pausa.pack(side='right', padx=6, pady=8)

        cuerpo = tk.Frame(r, bg=FONDO)
        cuerpo.pack(fill='both', expand=True, padx=16, pady=16)
        cuerpo.columnconfigure(0, weight=0, minsize=380)
        cuerpo.columnconfigure(1, weight=1)
        cuerpo.rowconfigure(0, weight=1)

        izq = ttk.Frame(cuerpo, style='Card.TFrame', padding=18)
        izq.grid(row=0, column=0, sticky='nsew', padx=(0, 16))
        ttk.Label(izq, text='Última etiqueta', style='H.TLabel').pack(anchor='w')
        self.lbl_ultima = ttk.Label(izq, text='Todavía no se imprimió ninguna etiqueta.', style='Muted.TLabel', wraplength=340)
        self.lbl_ultima.pack(anchor='w', pady=(2, 12))
        vacia = Image.new('RGB', (344, 222), '#E9ECF2')
        ImageDraw.Draw(vacia).text((172, 111), 'Sin etiquetas todavía', fill='#8A8F9C', anchor='mm', font=fuente(15))
        self.foto = ImageTk.PhotoImage(vacia)
        self.lienzo = tk.Label(izq, image=self.foto, bg=BLANCO, bd=0)
        self.lienzo.pack(anchor='w')
        self.lbl_estado_et = ttk.Label(izq, text='', style='Card.TLabel', font=(FUENTE, 10, 'bold'))
        self.lbl_estado_et.pack(anchor='w', pady=(12, 0))
        ttk.Separator(izq).pack(fill='x', pady=14)
        self.lbl_contadores = ttk.Label(izq, text='', style='Card.TLabel', font=(FUENTE, 10, 'bold'))
        self.lbl_contadores.pack(anchor='w')
        self.lbl_impresora = ttk.Label(izq, text='', style='Muted.TLabel', wraplength=340)
        self.lbl_impresora.pack(anchor='w', pady=(4, 0))
        botones = ttk.Frame(izq, style='Card.TFrame')
        botones.pack(fill='x', side='bottom')
        ttk.Button(botones, text='Imprimir prueba', command=self.prueba).pack(side='left')
        ttk.Button(botones, text='Revisar ahora', command=lambda: self.trabajador.ya.set()).pack(side='left', padx=8)

        der = ttk.Frame(cuerpo, style='Card.TFrame', padding=18)
        der.grid(row=0, column=1, sticky='nsew')
        cab = ttk.Frame(der, style='Card.TFrame')
        cab.pack(fill='x')
        ttk.Label(cab, text='Etiquetas de los últimos días', style='H.TLabel').pack(side='left')
        ttk.Button(cab, text='Abrir registro', command=self.abrir_registro).pack(side='right')
        self.btn_reimprimir = ttk.Button(cab, text='Reimprimir', command=self.reimprimir, state='disabled')
        self.btn_reimprimir.pack(side='right', padx=8)
        marco = ttk.Frame(der, style='Card.TFrame')
        marco.pack(fill='both', expand=True, pady=(12, 0))
        cols = ('hora', 'lote', 'partida', 'bobina', 'maquina', 'estado')
        self.tabla = ttk.Treeview(marco, columns=cols, show='headings', selectmode='browse')
        for c, t, w, a in [('hora', 'Fecha y hora', 118, 'w'), ('lote', 'Lote', 118, 'w'), ('partida', 'Partida', 72, 'e'),
                           ('bobina', 'Bobina', 66, 'center'), ('maquina', 'Máquina', 84, 'w'), ('estado', 'Estado', 130, 'w')]:
            self.tabla.heading(c, text=t, anchor=a)
            self.tabla.column(c, width=w, anchor=a, stretch=c in ('lote', 'estado'))
        self.tabla.tag_configure('Error', foreground=ROJO)
        self.tabla.tag_configure('Impresa', foreground=VERDE)
        barra_v = ttk.Scrollbar(marco, orient='vertical', command=self.tabla.yview)
        self.tabla.configure(yscrollcommand=barra_v.set)
        self.tabla.pack(side='left', fill='both', expand=True)
        barra_v.pack(side='right', fill='y')
        self.tabla.bind('<<TreeviewSelect>>', lambda e: self.btn_reimprimir.configure(state='normal' if self.tabla.selection() else 'disabled'))
        self.tabla.bind('<Double-1>', lambda e: self.mostrar_seleccion())
        self.vacio = ttk.Label(marco, text='Las etiquetas que pidan las tablets van a aparecer acá.', style='Muted.TLabel')
        self.actualizar_impresora()

    # ----- tabla e historial -----
    def cargar_tabla(self):
        orden = sorted(self.historial.items(), key=lambda kv: kv[1].get('t', 0))
        for eid, h in orden:
            self.fila(eid, h)
        self.actualizar_contadores()
        if orden:
            eid, h = orden[-1]
            et = h.get('et', {})
            try:
                self.mostrar_imagen(dibujar_etiqueta(et, self.cfg))
                hora = datetime.datetime.fromtimestamp(h.get('t', 0)).strftime('%d/%m a las %H:%M')
                self.lbl_ultima.configure(text=f'Lote {et.get("LOTE N°", "")}, partida {et.get("N° de Partida", "")}, bobina {et.get("Bobina", "")}')
                self.lbl_estado_et.configure(text=f'{h.get("estado", "")} el {hora}', foreground=VERDE if h.get('estado') == 'Impresa' else ROJO)
            except Exception:
                pass

    def fila(self, eid, h):
        et = h.get('et', {})
        hora = datetime.datetime.fromtimestamp(h.get('t', time.time())).strftime('%d/%m  %H:%M')
        estado = h.get('estado', '')
        valores = (hora, et.get('LOTE N°', ''), et.get('N° de Partida', ''), et.get('Bobina', ''),
                   str(et.get('Máquina', '')).capitalize(), ('✓ ' if estado == 'Impresa' else '✗ ' if estado == 'Error' else '') + estado
                   + (f': {h.get("error")}' if estado == 'Error' and h.get('error') else ''))
        if self.tabla.exists(eid):
            self.tabla.item(eid, values=valores, tags=(h.get('estado', ''),))
        else:
            self.tabla.insert('', 0, iid=eid, values=valores, tags=(h.get('estado', ''),))
        self.vacio.place_forget()

    def actualizar_contadores(self):
        hoy = datetime.date.today()
        del_dia = [h for h in self.historial.values() if datetime.date.fromtimestamp(h.get('t', 0)) == hoy]
        ok = sum(1 for h in del_dia if h.get('estado') == 'Impresa')
        err = sum(1 for h in del_dia if h.get('estado') == 'Error')
        self.lbl_contadores.configure(text=f'Hoy: {ok} impresa{"s" if ok != 1 else ""}' + (f', {err} con error' if err else ''))
        if not self.historial:
            self.vacio.place(relx=0.5, rely=0.5, anchor='center')

    def mostrar_imagen(self, img):
        self.ultima_img = img
        vista = img.convert('L')
        vista.thumbnail((344, 344))
        self.foto = ImageTk.PhotoImage(vista)
        self.lienzo.configure(image=self.foto, width=vista.width, height=vista.height)

    def mostrar_seleccion(self):
        sel = self.tabla.selection()
        if sel and sel[0] in self.historial:
            et = self.historial[sel[0]].get('et', {})
            self.mostrar_imagen(dibujar_etiqueta(et, self.cfg))
            self.lbl_ultima.configure(text=f'Lote {et.get("LOTE N°", "")}, partida {et.get("N° de Partida", "")}, bobina {et.get("Bobina", "")}')

    # ----- eventos del trabajador -----
    def leer_eventos(self):
        try:
            while True:
                ev = self.eventos.get_nowait()
                if ev[0] == 'estado':
                    self.poner_estado(ev[1], ev[2])
                elif ev[0] == 'etiqueta':
                    _, et, estado, error, img = ev
                    eid = et.get('ID de impresión')
                    self.historial[eid] = {'t': time.time(), 'estado': estado, 'error': error, 'et': et}
                    self.historial = guardar_historial(self.historial)
                    self.fila(eid, self.historial[eid])
                    self.mostrar_imagen(img)
                    self.lbl_ultima.configure(text=f'Lote {et.get("LOTE N°", "")}, partida {et.get("N° de Partida", "")}, bobina {et.get("Bobina", "")}, {str(et.get("Máquina", "")).capitalize()}')
                    if estado == 'Impresa':
                        self.lbl_estado_et.configure(text=f'Impresa a las {datetime.datetime.now():%H:%M:%S}', foreground=VERDE)
                    else:
                        self.lbl_estado_et.configure(text=f'Error al imprimir: {error}', foreground=ROJO)
                    self.actualizar_contadores()
        except queue.Empty:
            pass
        self.root.after(250, self.leer_eventos)

    def poner_estado(self, estado, detalle):
        textos = {'ok': ('Conectado', VERDE), 'pausa': ('En pausa', NARANJA), 'sin_conexion': ('Sin conexión', ROJO),
                  'error': ('Error', ROJO), 'sin_config': ('Sin configurar', GRIS)}
        texto, color = textos[estado]
        self.pastilla.configure(text=texto, bg=color)
        if estado == 'ok':
            self.detalle.configure(text=f'Revisado {datetime.datetime.now():%H:%M:%S}' + (f', {detalle}' if detalle else ''))
        elif estado == 'pausa':
            self.detalle.configure(text='Las etiquetas quedan en la cola hasta reanudar')
        elif estado == 'sin_config':
            self.detalle.configure(text='Completá la configuración para empezar')
        else:
            self.detalle.configure(text=detalle[:90])
        if estado != self.estado_actual and estado in ('error', 'sin_conexion'):
            escribir_registro(f'{texto}: {detalle}')
        self.estado_actual = estado

    def actualizar_impresora(self):
        maq = next((k for k, v in MAQUINAS.items() if v == self.cfg['maquina']), 'Todas')
        self.lbl_impresora.configure(text=f'Impresora: {self.cfg["impresora"] or "la predeterminada de Windows"}\n'
                                     f'Etiquetas de: {maq.lower() if maq == "Todas" else maq}' + (' (las dos extrusoras)' if maq == 'Todas' else '')
                                     + ('\nModo simulación: guarda imágenes en vez de imprimir' if SIMULAR else ''))

    # ----- acciones -----
    def pausar(self):
        if self.trabajador.pausado.is_set():
            self.trabajador.pausado.clear()
            self.btn_pausa.configure(text='Pausar')
        else:
            self.trabajador.pausado.set()
            self.btn_pausa.configure(text='Reanudar')
        self.trabajador.ya.set()

    def imprimir_en_hilo(self, et, titulo, al_terminar):
        cfg = dict(self.cfg)

        def tarea():
            try:
                img = dibujar_etiqueta(et, cfg)
                imprimir(img, cfg, titulo)
                self.root.after(0, lambda: al_terminar(img, None))
            except Exception as e:
                self.root.after(0, lambda e=e: al_terminar(None, e))
        threading.Thread(target=tarea, daemon=True).start()

    def prueba(self):
        def listo(img, err):
            if err:
                messagebox.showerror(APP, f'No se pudo imprimir la prueba:\n{err}')
                return
            self.mostrar_imagen(img)
            self.lbl_ultima.configure(text='Etiqueta de prueba')
            self.lbl_estado_et.configure(text=f'Prueba enviada a las {datetime.datetime.now():%H:%M:%S}', foreground=AZUL)
        self.imprimir_en_hilo(etiqueta_prueba(), 'Etiqueta de prueba', listo)

    def reimprimir(self):
        sel = self.tabla.selection()
        if not sel or sel[0] not in self.historial:
            return
        et = self.historial[sel[0]]['et']

        def listo(img, err):
            if err:
                messagebox.showerror(APP, f'No se pudo reimprimir:\n{err}')
                return
            escribir_registro(f'Reimpresa {sel[0]} (lote {et.get("LOTE N°")})')
            self.mostrar_imagen(img)
            self.lbl_estado_et.configure(text=f'Reimpresa a las {datetime.datetime.now():%H:%M:%S}', foreground=AZUL)
        self.imprimir_en_hilo(et, f'Etiqueta {et.get("LOTE N°")}', listo)

    def abrir_registro(self):
        if not os.path.exists(RUTA_REGISTRO):
            messagebox.showinfo(APP, 'Todavía no hay nada en el registro.')
            return
        if ES_WINDOWS:
            os.startfile(RUTA_REGISTRO)
        else:
            messagebox.showinfo(APP, RUTA_REGISTRO)

    def configurar(self):
        Configuracion(self)

    def aplicar_config(self, cfg):
        self.cfg.update(cfg)
        guardar_config(self.cfg)
        try:
            iniciar_con_windows(self.cfg['iniciar_con_windows'])
        except OSError as e:
            messagebox.showwarning(APP, f'No se pudo configurar el inicio con Windows:\n{e}')
        self.actualizar_impresora()
        self.trabajador.ya.set()

    def cerrar(self):
        if messagebox.askyesno(APP, 'Si cerrás el programa, las etiquetas dejan de imprimirse hasta que lo vuelvas a abrir.\n\n¿Cerrar igual?'):
            self.root.destroy()


class Configuracion(tk.Toplevel):
    def __init__(self, app):
        super().__init__(app.root)
        self.app = app
        self.title('Configuración')
        self.configure(bg=BLANCO)
        self.resizable(False, False)
        self.transient(app.root)
        c = app.cfg
        self.v = {
            'url': tk.StringVar(value=c['url']), 'clave': tk.StringVar(value=c['clave']),
            'maquina': tk.StringVar(value=next((k for k, v in MAQUINAS.items() if v == c['maquina']), 'Todas')),
            'impresora': tk.StringVar(value=c['impresora']), 'ancho_mm': tk.StringVar(value=f'{c["ancho_mm"]:g}'),
            'alto_mm': tk.StringVar(value=f'{c["alto_mm"]:g}'), 'intervalo': tk.StringVar(value=str(c['intervalo'])),
            'girar': tk.BooleanVar(value=c['girar']), 'espejar': tk.BooleanVar(value=c.get('espejar', False)),
            'diseno': tk.StringVar(value='Vertical (más grande)' if c.get('diseno', 'vertical') == 'vertical' else 'Horizontal'),
            'iniciar_con_windows': tk.BooleanVar(value=c['iniciar_con_windows'])}
        f = ttk.Frame(self, style='Card.TFrame', padding=22)
        f.pack(fill='both', expand=True)
        f.columnconfigure(1, weight=1)
        ttk.Label(f, text='Configuración', style='H.TLabel').grid(row=0, column=0, columnspan=3, sticky='w', pady=(0, 14))
        fila = [1]

        def campo(texto, widget, ayuda=''):
            ttk.Label(f, text=texto, style='Card.TLabel').grid(row=fila[0], column=0, sticky='w', padx=(0, 14), pady=5)
            widget.grid(row=fila[0], column=1, columnspan=2, sticky='ew', pady=5)
            fila[0] += 1
            if ayuda:
                ttk.Label(f, text=ayuda, style='Muted.TLabel', font=(FUENTE, 8)).grid(row=fila[0], column=1, columnspan=2, sticky='w')
                fila[0] += 1

        campo('Dirección del script', ttk.Entry(f, textvariable=self.v['url'], width=58), 'La misma que usan las tablets, termina en /exec')
        campo('Clave', ttk.Entry(f, textvariable=self.v['clave'], width=58))
        campo('Imprimir etiquetas de', ttk.Combobox(f, textvariable=self.v['maquina'], values=list(MAQUINAS), state='readonly'))
        try:
            lista = impresoras()
        except Exception:
            lista = []
        campo('Impresora', ttk.Combobox(f, textvariable=self.v['impresora'], values=lista), 'Elegí la Brother QL-700 de la lista')
        tam = ttk.Frame(f, style='Card.TFrame')
        ttk.Entry(tam, textvariable=self.v['ancho_mm'], width=6).pack(side='left')
        ttk.Label(tam, text='  ×  ', style='Card.TLabel').pack(side='left')
        ttk.Entry(tam, textvariable=self.v['alto_mm'], width=6).pack(side='left')
        ttk.Label(tam, text='  mm (ancho × alto)', style='Muted.TLabel').pack(side='left')
        campo('Tamaño de etiqueta', tam)
        dis = ttk.Combobox(f, textvariable=self.v['diseno'], values=['Vertical (más grande)', 'Horizontal'], state='readonly')
        dis.bind('<<ComboboxSelected>>', lambda e: self.v['alto_mm'].set('100' if self.v['diseno'].get().startswith('Vertical') else '40'))
        campo('Diseño', dis, 'Vertical: la misma etiqueta girada, a lo largo de la cinta')
        campo('Revisar cada', ttk.Spinbox(f, textvariable=self.v['intervalo'], from_=2, to=60, width=6), 'Segundos entre cada revisión de la cola')
        ttk.Checkbutton(f, text='Girar la etiqueta 90° (si sale de costado)', variable=self.v['girar']).grid(row=fila[0], column=1, columnspan=2, sticky='w', pady=(8, 2))
        fila[0] += 1
        ttk.Checkbutton(f, text='Corregir etiqueta espejada (mejor: sacar "espejo" en el driver)', variable=self.v['espejar']).grid(row=fila[0], column=1, columnspan=2, sticky='w', pady=2)
        fila[0] += 1
        ttk.Checkbutton(f, text='Abrir el programa al iniciar Windows', variable=self.v['iniciar_con_windows']).grid(row=fila[0], column=1, columnspan=2, sticky='w', pady=2)
        fila[0] += 1
        self.msg = ttk.Label(f, text='', style='Muted.TLabel', wraplength=480)
        self.msg.grid(row=fila[0], column=0, columnspan=3, sticky='w', pady=(12, 0))
        fila[0] += 1
        bot = ttk.Frame(f, style='Card.TFrame')
        bot.grid(row=fila[0], column=0, columnspan=3, sticky='e', pady=(16, 0))
        ttk.Button(bot, text='Probar conexión', command=self.probar).pack(side='left')
        ttk.Button(bot, text='Cancelar', command=self.destroy).pack(side='left', padx=8)
        ttk.Button(bot, text='Guardar', style='Primary.TButton', command=self.guardar).pack(side='left')
        self.grab_set()
        self.update_idletasks()
        x = app.root.winfo_rootx() + (app.root.winfo_width() - self.winfo_width()) // 2
        y = app.root.winfo_rooty() + 60
        self.geometry(f'+{max(0, x)}+{max(0, y)}')

    def leer(self):
        try:
            ancho, alto = float(self.v['ancho_mm'].get().replace(',', '.')), float(self.v['alto_mm'].get().replace(',', '.'))
            intervalo = int(self.v['intervalo'].get())
        except ValueError:
            raise ValueError('Revisá el tamaño y los segundos: tienen que ser números.')
        if not (20 <= ancho <= 120 and 15 <= alto <= 200):
            raise ValueError('El tamaño de la etiqueta no parece correcto.')
        return {'url': self.v['url'].get().strip(), 'clave': self.v['clave'].get().strip(),
                'maquina': MAQUINAS[self.v['maquina'].get()], 'impresora': self.v['impresora'].get().strip(),
                'ancho_mm': ancho, 'alto_mm': alto, 'intervalo': max(2, intervalo), 'girar': self.v['girar'].get(),
                'espejar': self.v['espejar'].get(), 'diseno': 'vertical' if self.v['diseno'].get().startswith('Vertical') else 'horizontal',
                'iniciar_con_windows': self.v['iniciar_con_windows'].get()}

    def probar(self):
        try:
            cfg = dict(self.app.cfg, **self.leer())
        except ValueError as e:
            self.msg.configure(text=str(e), foreground=ROJO)
            return
        self.msg.configure(text='Probando la conexión…', foreground=TINTA_2)

        def tarea():
            try:
                r = llamar(cfg, 'ping')
                txt, color = f'Conectado a "{r.get("hoja", "")}".', VERDE
            except Exception as e:
                txt, color = f'No se pudo conectar: {getattr(e, "reason", e)}. Revisá la dirección y la clave.', ROJO
            self.after(0, lambda: self.msg.configure(text=txt, foreground=color) if self.winfo_exists() else None)
        threading.Thread(target=tarea, daemon=True).start()

    def guardar(self):
        try:
            datos = self.leer()
        except ValueError as e:
            self.msg.configure(text=str(e), foreground=ROJO)
            return
        if not datos['url'].startswith('http'):
            self.msg.configure(text='Falta la dirección del script.', foreground=ROJO)
            return
        self.app.aplicar_config(datos)
        self.destroy()


def main():
    try:
        candado = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        candado.bind(('127.0.0.1', PUERTO_UNICO))
    except OSError:
        r = tk.Tk()
        r.withdraw()
        messagebox.showinfo(APP, 'El programa de etiquetas ya está abierto. Buscalo en la barra de tareas.')
        return
    root = tk.Tk()
    try:
        icono = os.path.join(getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(__file__))), 'icono.ico')
        if ES_WINDOWS and os.path.exists(icono):
            root.iconbitmap(icono)
    except tk.TclError:
        pass
    App(root)
    escribir_registro(f'Programa abierto (versión {VERSION}{", simulación" if SIMULAR else ""}).')
    root.mainloop()
    escribir_registro('Programa cerrado.')
    candado.close()


if __name__ == '__main__':
    main()
