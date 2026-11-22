"""
Sirve el tablero en la red local (misma Wi-Fi) y mantiene los datos actualizados.
Uso: python scripts/servidor.py  [--puerto 8080]
"""
import http.server, os, socket, socketserver, sys, threading, time

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(RAIZ, 'scripts'))
import actualizar  # noqa: E402


def ip_local():
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        s.connect(('8.8.8.8', 80)); return s.getsockname()[0]
    except Exception:
        return '127.0.0.1'
    finally:
        s.close()


def bucle(cfg):
    minutos = float(cfg.get('minutos_actualizacion', 10))
    while True:
        try:
            actualizar.actualizar_una_vez(cfg)
        except Exception as e:
            actualizar.log('ERROR: %s (se conservan los últimos datos)' % e)
        time.sleep(minutos * 60)


class Silencioso(http.server.SimpleHTTPRequestHandler):
    def __init__(self, *a, **k):
        super().__init__(*a, directory=RAIZ, **k)

    def log_message(self, *a):
        pass

    def end_headers(self):
        self.send_header('Cache-Control', 'no-store')
        super().end_headers()


def main():
    puerto = int(sys.argv[sys.argv.index('--puerto') + 1]) if '--puerto' in sys.argv else 8080
    cfg = actualizar.cargar_config()
    threading.Thread(target=bucle, args=(cfg,), daemon=True).start()
    with socketserver.ThreadingTCPServer(('0.0.0.0', puerto), Silencioso) as srv:
        print('\n  Tablero Pasadena Flowers en línea')
        print('  En este computador:     http://localhost:%d' % puerto)
        print('  Otros en la misma red:  http://%s:%d\n' % (ip_local(), puerto))
        print('  Deja esta ventana abierta. Ctrl+C para detener.\n')
        srv.serve_forever()


if __name__ == '__main__':
    main()
