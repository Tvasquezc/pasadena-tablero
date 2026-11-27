# Pasadena Flowers · Tablero ejecutivo

Tablero de consulta del histórico de Pasadena Flowers: resumen, ventas, costos y gastos, análisis financiero, cartera y mapa de destinos. Se adapta a computador y celular, y muestra las cifras en pesos o en dólares.

Los datos se leen de **PasadenaRegistro.xlsx** y se actualizan solos.

---

## 1. Contenido de la carpeta

```
pasadena-tablero/
├── index.html                  ← el tablero (se abre con doble clic)
├── datos/
│   ├── datos.js                ← datos que lee el tablero (se generan solos)
│   └── datos.json              ← los mismos datos en formato JSON
├── scripts/
│   ├── actualizar.py           ← lee el Excel y regenera datos.js / datos.json
│   ├── transformar.py          ← reglas de cálculo (pedidos, cartera, flor, costos)
│   └── servidor.py             ← comparte el tablero en la red local
├── config.json                 ← enlace del Excel y cada cuánto actualizar (no se sube a internet)
├── config.ejemplo.json         ← la misma configuración sin el enlace (esta sí se puede publicar)
├── iniciar.bat                 ← doble clic en Windows: actualiza y abre el tablero
├── compartir_en_red.bat        ← doble clic: comparte el tablero en la misma Wi-Fi
├── iniciar.sh                  ← equivalente para Mac / Linux
├── requirements.txt            ← única librería necesaria: openpyxl
└── .github/workflows/          ← actualización automática en internet (GitHub)
```

---

## 2. Instalación (una sola vez)

1. Instala **Python 3.10 o superior** desde https://www.python.org/downloads/. Durante la instalación marca la casilla **“Add python.exe to PATH”**.
2. Instala **Visual Studio Code** desde https://code.visualstudio.com/ y, dentro de VS Code, la extensión **Python** de Microsoft.
3. Descomprime esta carpeta en `Documentos\mycode\pasadena-tablero`.

---

## 3. Ejecutar el tablero

### Opción rápida (doble clic)
Abre la carpeta y haz doble clic en **`iniciar.bat`**. El archivo:
1. instala lo necesario la primera vez,
2. lee el Excel y genera los datos,
3. abre el tablero en el navegador,
4. se queda actualizando cada 10 minutos. **Deja abierta esa ventana negra** mientras quieras que el tablero se actualice.

El tablero vuelve a leer los datos cada 5 minutos. Arriba a la derecha aparece **“Actualizado …”** con la hora de la última lectura del Excel.

### Desde VS Code
1. `Archivo → Abrir carpeta…` y elige `Documentos\mycode\pasadena-tablero`.
2. Abre la terminal (`Ctrl + ñ` o `Terminal → Nueva terminal`) y escribe:
   ```
   pip install -r requirements.txt
   python scripts/actualizar.py
   ```
3. Abre `index.html` en el navegador: clic derecho sobre el archivo → *Reveal in File Explorer* → doble clic.
4. Para que se actualice solo, usa `Terminal → Ejecutar tarea… → “Actualizar datos (automático)”`.

---

## 4. Cómo se conecta con el Excel

`scripts/actualizar.py` busca el Excel en este orden:

1. **`ruta_local`** en `config.json`. Si escribes ahí la ruta del archivo, por ejemplo
   `"C:/Users/TuUsuario/OneDrive/Pasadena/PasadenaRegistro.xlsx"`, se usa esa.
2. **OneDrive sincronizado en el computador** (`"buscar_en_onedrive": true`). Busca un archivo llamado `PasadenaRegistro.xlsx` dentro de tu carpeta de OneDrive. **Es la opción más confiable:** cada vez que alguien guarda el Excel, OneDrive lo baja al computador y el tablero lo toma en la siguiente actualización.
3. **El enlace compartido** (`"excel_link"` en `config.json`). Lo descarga directamente de internet. Para que funcione, el enlace debe estar compartido como **“Cualquier persona con el vínculo puede ver”**.

Otros datos de `config.json`:
- `minutos_actualizacion`: cada cuánto se vuelve a leer el Excel (10 por defecto).
- `nombre_archivo`: nombre del Excel que se busca en OneDrive.

> El Excel debe conservar las hojas y columnas actuales: **PEDIDOS, COSTOS, CARTERA, COMPRA_FLOR_EXT, COMPRA_FLOR_INT y EDR**. Puedes agregar filas, pedidos y periodos nuevos (los periodos se leen de las fechas *DESDE / HASTA* del EDR). Si cambias el nombre de una hoja o el orden de las columnas, hay que ajustar `scripts/transformar.py`.

Si la lectura falla (sin internet, archivo abierto con bloqueo, enlace sin permiso), el tablero **conserva los últimos datos** y la ventana muestra el error.

---

## 5. Compartirlo con otras personas

### A. Personas en la misma red (oficina o finca, misma Wi-Fi)
Doble clic en **`compartir_en_red.bat`**. La ventana muestra una dirección como `http://192.168.1.25:8080`. Envíala; quien esté en la misma red la abre en su computador o celular. El computador debe quedar encendido y con esa ventana abierta. Si Windows pregunta por el firewall, elige **Permitir**.

### B. Cualquier persona, desde cualquier lugar (internet), con actualización automática
Se usa **GitHub** (gratis). La página queda publicada y GitHub lee el Excel cada 30 minutos, aunque tu computador esté apagado.

1. Crea una cuenta en https://github.com.
2. Crea un repositorio nuevo, por ejemplo `pasadena-tablero`.
3. Sube la carpeta. La forma más sencilla es con **GitHub Desktop** (https://desktop.github.com): *File → Add local repository* → elige la carpeta → *Publish repository*. `config.json` no se sube porque está excluido a propósito.
4. Guarda el enlace del Excel como secreto: en GitHub, *Settings → Secrets and variables → Actions → New repository secret*. Nombre: `PF_EXCEL_LINK`. Valor: el enlace de OneDrive.
5. Activa la página: *Settings → Pages → Source: Deploy from a branch → Branch: `main` / `(root)` → Save*. En uno o dos minutos aparece la dirección, por ejemplo `https://tuusuario.github.io/pasadena-tablero/`. **Ese es el enlace para compartir.**
6. Revisa la actualización automática: pestaña *Actions → “Actualizar datos del tablero” → Run workflow*. Debe terminar en verde. Desde ahí corre sola cada 30 minutos.

### C. Mantener GitHub Pages al día cuando cambia el Excel (recomendado)
GitHub no siempre puede descargar un enlace de OneDrive personal, porque Microsoft exige iniciar sesión. La forma confiable es que **tu computador** publique los cambios:
1. Verifica que el Excel esté sincronizado en tu carpeta de OneDrive del computador.
2. Doble clic en **`publicar_automatico.bat`**. Revisa el Excel cada 10 minutos y, cuando cambia, regenera los datos y los sube a GitHub. La página se actualiza 1 o 2 minutos después.
3. Para que arranque solo al prender el computador: `Win + R` → escribe `shell:startup` → Enter, y pega ahí un **acceso directo** a `publicar_automatico.bat`.

Necesita Git, que ya viene con GitHub Desktop. Para publicar una vez a mano: `python scripts/publicar.py --ya`.

**Alternativa sin depender del computador:** sube el Excel a **Google Drive**, compártelo como *"Cualquier persona con el enlace: Lector"* y pon ese enlace en el secreto `PF_EXCEL_LINK`. GitHub sí puede descargar de Google Drive. La condición es que el archivo se edite en Google Drive y no en OneDrive.

> **Importante sobre privacidad:** en GitHub Pages la página es pública. Cualquiera que tenga el enlace ve las cifras, aunque no aparezca en buscadores. Si necesitas que solo entren personas autorizadas, publica la misma carpeta en **Cloudflare Pages** y activa **Cloudflare Access**. Es gratis hasta 50 usuarios: cada persona entra con un código que llega a su correo y tú decides qué correos tienen acceso.

---

## 6. Modificar el tablero

- **Diseño, textos y gráficos:** `index.html` (estilos al inicio, lógica al final).
- **Reglas de cálculo:** `scripts/transformar.py`.
- **Verificar después de un cambio:** ejecuta `python scripts/actualizar.py` y recarga el navegador (`Ctrl + F5`).

## 7. Notas

- Las cifras de utilidad son **aproximadas**. Salen del registro y pueden diferir de la contabilidad.
- Las cuentas bancarias del Excel no se leen. Tampoco se leen los NIT de los proveedores.
- La TRM de referencia del día se consulta en datos.gov.co (Superfinanciera). Los análisis usan la TRM de cada pedido.
