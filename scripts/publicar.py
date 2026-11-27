"""
Publica automáticamente el tablero en GitHub Pages cada vez que cambia el Excel.

Lee el Excel desde la carpeta de OneDrive sincronizada en este computador (o "ruta_local" de config.json),
regenera datos/datos.js y datos/datos.json y los sube a GitHub. GitHub Pages se vuelve a publicar solo.

Uso:
  python scripts/publicar.py          -> revisa cada N minutos (minutos_actualizacion) y publica si el Excel cambió
  python scripts/publicar.py --ya     -> publica una vez ahora, aunque el Excel no haya cambiado
"""
import glob, json, os, subprocess, sys, time

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(RAIZ, 'scripts'))
import actualizar  # noqa: E402

MARCA = os.path.join(RAIZ, 'datos', '.ultimo_publicado.json')


def git_exe():
    for c in ('git',):
        try:
            subprocess.run([c, '--version'], capture_output=True, check=True)
            return c
        except Exception:
            pass
    # Git que trae GitHub Desktop
    base = os.path.join(os.environ.get('LOCALAPPDATA', ''), 'GitHubDesktop')
    for g in sorted(glob.glob(os.path.join(base, 'app-*', 'resources', 'app', 'git', 'cmd', 'git.exe')), reverse=True):
        return g
    raise RuntimeError('No se encontró Git. Instala GitHub Desktop o Git para Windows (https://git-scm.com).')


def git(*args):
    r = subprocess.run([git_exe()] + list(args), cwd=RAIZ, capture_output=True, text=True)
    if r.returncode != 0:
        raise RuntimeError('git %s: %s' % (' '.join(args), (r.stderr or r.stdout).strip()))
    return r.stdout.strip()


def huella_excel(cfg):
    ruta, origen = actualizar.obtener_excel(cfg)
    st = os.stat(ruta)
    return {'ruta': ruta, 'mtime': int(st.st_mtime), 'size': st.st_size}, origen


def leer_marca():
    try:
        with open(MARCA, encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return {}


def publicar(cfg, forzar=False):
    h, origen = huella_excel(cfg)
    if not forzar and leer_marca() == h:
        return False
    actualizar.actualizar_una_vez(cfg)
    git('add', 'datos/datos.js', 'datos/datos.json')
    if git('status', '--porcelain', 'datos/datos.js', 'datos/datos.json'):
        git('commit', '-m', 'Actualiza datos del tablero (%s)' % time.strftime('%Y-%m-%d %H:%M'))
        try:
            git('pull', '--rebase', '--autostash')
        except RuntimeError:
            pass
        git('push')
        actualizar.log('Publicado en GitHub. La página se actualiza en 1 o 2 minutos.')
    else:
        actualizar.log('El Excel cambió pero las cifras son las mismas; no hay nada que publicar.')
    with open(MARCA, 'w', encoding='utf-8') as f:
        json.dump(h, f)
    return True


def main():
    cfg = actualizar.cargar_config()
    if '--ya' in sys.argv:
        publicar(cfg, forzar=True)
        return
    minutos = float(cfg.get('minutos_actualizacion', 10))
    actualizar.log('Vigilando el Excel cada %g minutos. Se publica en GitHub cuando cambie. Deja esta ventana abierta.' % minutos)
    while True:
        try:
            if not publicar(cfg):
                actualizar.log('Sin cambios en el Excel.')
        except Exception as e:
            actualizar.log('ERROR: %s' % e)
        time.sleep(minutos * 60)


if __name__ == '__main__':
    main()
