"""
Actualiza los datos del tablero Pasadena Flowers a partir de PasadenaRegistro.xlsx.

Uso:
  python scripts/actualizar.py            -> actualiza una vez
  python scripts/actualizar.py --auto     -> actualiza cada N minutos (minutos_actualizacion en config.json)
  python scripts/actualizar.py --cada 10  -> actualiza cada 10 minutos

De dónde toma el Excel (en este orden):
  1. "ruta_local" de config.json, si existe ese archivo.
  2. Si "buscar_en_onedrive" es true: busca PasadenaRegistro.xlsx en la carpeta de OneDrive sincronizada del computador.
  3. Descarga desde "excel_link" (o la variable de entorno PF_EXCEL_LINK).
"""
import base64, json, os, shutil, sys, time, urllib.request, datetime

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(RAIZ, 'scripts'))
from transformar import transformar  # noqa: E402

DATOS = os.path.join(RAIZ, 'datos')
UA = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) PasadenaTablero/1.0'}


def log(msg):
    print(datetime.datetime.now().strftime('[%H:%M:%S] ') + msg, flush=True)


def cargar_config():
    ruta = os.path.join(RAIZ, 'config.json')
    if not os.path.exists(ruta):
        ruta = os.path.join(RAIZ, 'config.ejemplo.json')
    cfg = {}
    if os.path.exists(ruta):
        with open(ruta, encoding='utf-8') as f:
            cfg = json.load(f)
    if os.environ.get('PF_EXCEL_LINK'):
        cfg['excel_link'] = os.environ['PF_EXCEL_LINK']
    return cfg


def _get(url):
    req = urllib.request.Request(url, headers=UA)
    with urllib.request.urlopen(req, timeout=60) as r:
        return r.read(), r.geturl()


def _google(link):
    import re
    m = re.search(r'docs\.google\.com/spreadsheets/d/([\w-]+)', link)
    if m:
        return 'https://docs.google.com/spreadsheets/d/%s/export?format=xlsx' % m.group(1)
    m = re.search(r'drive\.google\.com/(?:file/d/|open\?id=|uc\?id=)([\w-]+)', link)
    if m:
        return 'https://drive.google.com/uc?export=download&id=%s' % m.group(1)
    return None


def descargar(link):
    """Descarga el Excel desde un enlace de Google Drive / Google Sheets o de OneDrive."""
    g = _google(link)
    if g:
        data, _ = _get(g)
        if data[:2] == b'PK':
            return data
        raise RuntimeError('Google Drive no entregó el archivo. Compártelo como "Cualquier persona con el enlace: Lector".')
    intentos = []
    token = 'u!' + base64.urlsafe_b64encode(link.encode()).decode().rstrip('=')
    intentos.append('https://api.onedrive.com/v1.0/shares/%s/root/content' % token)
    intentos.append(link + ('&' if '?' in link else '?') + 'download=1')
    try:
        _, final = _get(link)
        if 'redir' in final:
            intentos.append(final.replace('redir?', 'download?').replace('redir.aspx?', 'download.aspx?'))
        intentos.append(final + ('&' if '?' in final else '?') + 'download=1')
    except Exception:
        pass
    for url in intentos:
        try:
            data, _ = _get(url)
            if data[:2] == b'PK':  # un .xlsx es un zip
                return data
        except Exception:
            continue
    raise RuntimeError('No se pudo descargar el Excel. Verifica que el enlace esté compartido como '
                       '"Cualquier persona con el vínculo puede ver".')


def buscar_onedrive(nombre):
    bases = [os.environ.get(k) for k in ('OneDriveConsumer', 'OneDrive', 'OneDriveCommercial')]
    bases.append(os.path.join(os.path.expanduser('~'), 'OneDrive'))
    vistos = set()
    for b in bases:
        if not b or b in vistos or not os.path.isdir(b):
            continue
        vistos.add(b)
        for raiz, dirs, files in os.walk(b):
            if raiz[len(b):].count(os.sep) > 6:
                dirs[:] = []
                continue
            for f in files:
                if f.lower() == nombre.lower():
                    return os.path.join(raiz, f)
    return None


def obtener_excel(cfg):
    nombre = cfg.get('nombre_archivo', 'PasadenaRegistro.xlsx')
    local = cfg.get('ruta_local') or ''
    if local and os.path.exists(os.path.expandvars(os.path.expanduser(local))):
        return os.path.expandvars(os.path.expanduser(local)), 'archivo local'
    if cfg.get('buscar_en_onedrive', True):
        p = buscar_onedrive(nombre)
        if p:
            return p, 'OneDrive sincronizado'
    link = cfg.get('excel_link')
    if not link:
        raise RuntimeError('No hay "ruta_local" válida ni "excel_link" en config.json.')
    data = descargar(link)
    destino = os.path.join(DATOS, '_excel_descargado.xlsx')
    with open(destino, 'wb') as f:
        f.write(data)
    return destino, 'enlace de OneDrive'


def escribir(datos):
    os.makedirs(DATOS, exist_ok=True)
    txt = json.dumps(datos, ensure_ascii=False, separators=(',', ':'))
    for nombre, contenido in (('datos.json', txt), ('datos.js', 'window.PF_DATA=' + txt + ';')):
        tmp = os.path.join(DATOS, nombre + '.tmp')
        with open(tmp, 'w', encoding='utf-8') as f:
            f.write(contenido)
        os.replace(tmp, os.path.join(DATOS, nombre))


def actualizar_una_vez(cfg):
    ruta, origen = obtener_excel(cfg)
    copia = os.path.join(DATOS, '_lectura.xlsx')
    shutil.copyfile(ruta, copia)  # se lee una copia para no chocar si el Excel está abierto
    try:
        datos = transformar(copia)
    finally:
        try:
            os.remove(copia)
        except OSError:
            pass
    datos['fuente'] = origen
    escribir(datos)
    r = datos['resumen']
    log('Datos actualizados desde %s: %d pedidos, %d registros de costos.' % (origen, r['pedidos'], r['gastos']))


def main():
    cfg = cargar_config()
    cada = None
    if '--cada' in sys.argv:
        cada = float(sys.argv[sys.argv.index('--cada') + 1])
    elif '--auto' in sys.argv:
        cada = float(cfg.get('minutos_actualizacion', 10))
        log('Actualización automática cada %g minutos. Deja esta ventana abierta (Ctrl+C para detener).' % cada)
    while True:
        try:
            actualizar_una_vez(cfg)
        except Exception as e:
            log('ERROR: %s  (se conservan los últimos datos)' % e)
            if cada is None:
                sys.exit(1)
        if cada is None:
            break
        time.sleep(cada * 60)


if __name__ == '__main__':
    main()
