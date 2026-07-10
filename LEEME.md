# Enviador de Archivos por Mail — versión Web

Esta aplicación abre una página en tu navegador (Chrome, Edge, etc.) para enviar
todos los archivos de una carpeta, **cada uno a un mail distinto**, con el mismo
texto de mensaje. La página corre en tu propia computadora — no se sube nada a
internet salvo el envío final por Gmail.

La lista de "archivo → mail" la completás **cada vez que la abrís**, y si querés
podés guardarla para que la próxima vez aparezca precargada (siempre editable,
por si algún mail cambió).

---

## Paso 1: Instalar Python (una sola vez)

### Windows
1. Andá a https://www.python.org/downloads/
2. Descargá la versión para Windows e instalala.
3. **Muy importante:** en la primera pantalla del instalador, tildá la casilla
   **"Add Python to PATH"** antes de hacer clic en "Install Now".

### Mac
La mayoría de las Mac ya traen Python 3. Si al abrir la app te da error,
instalalo desde https://www.python.org/downloads/macos/

---

## Paso 2: Generar una "contraseña de aplicación" de Gmail

1. Entrá a https://myaccount.google.com/security
2. Activá la **Verificación en 2 pasos** si no la tenés activada (es obligatorio
   para poder generar la contraseña de aplicación).
3. Buscá **"Contraseñas de aplicaciones"** en esa misma página de seguridad.
4. Creá una nueva (por ejemplo, con el nombre "Enviador de mails") y generala.
5. Copiá el código de 16 letras. Esa es la contraseña que vas a usar en la app,
   **no** tu contraseña normal de Gmail.

---

## Paso 3: Abrir la aplicación

- **Windows:** doble clic en `Ejecutar_Windows.bat`
- **Mac:** doble clic en `Ejecutar_Mac.command`
  (si Mac no te deja la primera vez: clic derecho → Abrir, y confirmá)

Se va a abrir sola una ventana del navegador con la aplicación. No cierres la
ventana negra/de consola que se abre de fondo: es la que mantiene la app
funcionando mientras la usás. Cerrarla apaga la aplicación.

---

## Paso 4: Usar la aplicación

### 1. Carpeta y destinatarios
- Pegá la ruta completa de la carpeta con tus archivos (la podés copiar desde
  la barra de direcciones del Explorador de Windows o del Finder de Mac) y
  hacé clic en **"Buscar archivos"**.
- Va a aparecer una lista con cada archivo encontrado y un campo para escribir
  el mail de destino. Completala (si ya la habías guardado antes, va a aparecer
  precargada, y la podés modificar libremente).
- Si querés, hacé clic en **"Guardar lista para la próxima vez"**. Esto no es
  obligatorio: podés simplemente completarla y enviar sin guardarla.

### 2. Mensaje
Escribí el asunto y el cuerpo del mail (es el mismo texto para todos los envíos).
Usá `{archivo}` en el texto para que se reemplace por el nombre de cada archivo.

### 3. Enviar
1. Escribí tu mail de Gmail y pegá la contraseña de aplicación del Paso 2.
2. (Opcional) Hacé clic en **"Probar conexión"**.
3. Hacé clic en **"Enviar todos los mails"** y confirmá.
4. Vas a ver una barra de progreso y, abajo, una tabla con el resultado de
   cada envío (Enviado / Error).

---

## Preguntas frecuentes

**¿Se guarda mi contraseña?**
Solo si tildás la casilla **"Recordar contraseña en esta computadora"**. En
ese caso se guarda en el almacén de credenciales del sistema (Keychain en
Mac / Credential Manager en Windows), que es el mismo lugar seguro donde
tu computadora guarda las contraseñas de otras apps. La próxima vez que
abras la app va a estar precargada. Podés borrarla en cualquier momento
con el botón "Olvidar contraseña guardada". Si no tildás la casilla, se
usa solo para ese envío y hay que pegarla cada vez.

**¿La lista se actualiza sola después de enviar?**
Sí, después de cada envío se actualiza automáticamente el archivo
`lista_envio.csv` de esa carpeta con los mails usados, además de que podés
guardarla manualmente antes de enviar.

**¿Puedo editar la lista directamente en Excel?**
Sí, `lista_envio.csv` se puede abrir y editar con Excel. Solo respetá las
columnas `archivo` y `mail`.

**¿Qué tipos de archivo acepta?**
.xlsx, .xls, .pdf, .csv, .docx, .doc.

**¿Por qué se abre una ventana negra (consola)?**
Es el "motor" de la aplicación corriendo en tu compu. Es normal, y hay que
dejarla abierta mientras usás la app en el navegador.
