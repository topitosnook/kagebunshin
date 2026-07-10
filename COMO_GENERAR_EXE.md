# Cómo generar el .exe para Windows (para compartir con otras personas)

Objetivo: obtener un archivo `EnviadorDeMails.exe` que puedas mandar por
WhatsApp / Drive / mail a alguien con Windows. Ese `.exe` se abre con doble
clic, no necesita instalar Python, no muestra la consola negra, y arranca la
app directamente en el navegador.

Vos estás en Mac, así que no podés generar el `.exe` directamente desde tu
computadora — Windows lo tiene que compilar una máquina Windows. Vamos a
usar **GitHub Actions**, que te presta una Windows virtual gratis para
hacerlo por vos.

**Todo el código ya está listo**: `.github/workflows/build-windows.yml` y
`.gitignore` ya existen en esta carpeta. Solo hay que subir todo a GitHub
y esperar.

---

## Paso 1 — Crear el repositorio en GitHub (2 min)

1. Entrá a https://github.com/new (ya tenés cuenta).
2. **Repository name:** `enviador-de-mails` (o el nombre que quieras).
3. Marcalo como **Private** si no querés que otros vean el código
   (funciona igual en privado).
4. **NO** tildes "Add a README", "Add .gitignore" ni "Choose a license".
5. Clic en **"Create repository"**.

---

## Paso 2 — Subir los archivos (sin usar la terminal)

En la página del repo recién creado vas a ver un link que dice
**"uploading an existing file"**, o alternativamente el botón
**"Add file → Upload files"** arriba. Clic ahí.

Ahora, en otra ventana, abrí el Finder en esta carpeta
(`/Users/valeriaargomedo/Documents/Repositories/kagebunshin`).

**IMPORTANTE — mostrar archivos ocultos:** GitHub necesita también la
carpeta `.github` (que empieza con punto). El Finder la oculta por
defecto. Presioná en el Finder:

    Cmd + Shift + .   (Command + Shift + punto)

Vas a ver aparecer archivos y carpetas semi-transparentes, entre ellos
`.github` y `.gitignore`.

Arrastrá al drag-drop de GitHub **todos** estos elementos:

- `server.py`
- `LEEME.md`
- `Ejecutar_Mac.command`
- `Ejecutar_Windows.bat`
- `COMO_GENERAR_EXE.md` (este archivo)
- `.gitignore`
- La carpeta entera `.github`

Abajo, en "Commit changes", dejá el mensaje que viene por defecto y clic
en **"Commit changes"**.

---

## Paso 3 — Esperar el build (2-3 min)

1. En el repo, arriba, clic en la pestaña **"Actions"**.
2. Vas a ver un workflow llamado **"Build Windows exe"** corriendo
   (círculo amarillo girando). Esperá 2-3 minutos hasta que se ponga
   con un tick verde.
3. Si aparece con una X roja en vez de verde: clic en el workflow para
   ver el error. Lo más común es que falte algún archivo — volvé al Paso 2
   y verificá que hayas subido la carpeta `.github`.
4. Cuando esté verde: clic en el nombre del workflow (la última corrida
   listada).
5. Bajá hasta el final de la página. En la sección **"Artifacts"** hay
   un ZIP llamado **`EnviadorDeMails-Windows`**.
6. Clic para descargarlo. Adentro está **`EnviadorDeMails.exe`**.

---

## Paso 4 — Pasárselo a la persona

Le mandás **solo el archivo `EnviadorDeMails.exe`** por el canal que
prefieras (WhatsApp acepta archivos, Drive, mail, WeTransfer, etc.).

Del lado de ella:

1. Doble clic en `EnviadorDeMails.exe`.
2. Se abre el navegador con la app.
3. Sigue las instrucciones del **LEEME.md** para:
   - Generar su propia contraseña de aplicación de Gmail (con **su**
     cuenta, no la tuya).
   - Usar la app.

**Nota importante sobre Windows Defender:** la primera vez que abra el
`.exe`, Windows puede mostrar una pantalla azul que dice
**"Windows protegió tu PC"** o **"Aplicación no reconocida"**. Es normal
para ejecutables no firmados. Ella tiene que hacer:

- Clic en **"Más información"** (letras chiquitas)
- Clic en **"Ejecutar de todas formas"**

Esto solo pasa la primera vez. Después Windows la recuerda como confiable.

Si querés evitar esa pantalla habría que "firmar" el `.exe` con un
certificado de código, que cuesta ~$300 al año — no vale la pena si es
uso interno o con pocas personas.

---

## Cambios futuros

Cuando quieras modificar algo (cambiar el mensaje por defecto, colores,
agregar features, etc.):

1. Entrás al repo en GitHub.
2. Clic en `server.py`.
3. Arriba a la derecha, clic en el ícono de **lápiz** para editar.
4. Cambiás lo que necesites, clic en **"Commit changes"** abajo.
5. Andá a la pestaña **"Actions"** — se generó automáticamente un `.exe`
   nuevo. Esperás 2-3 min y descargás la nueva versión desde
   "Artifacts".

Nunca tenés que tocar la terminal ni instalar nada localmente para
generar nuevos `.exe`.

---

## Si algo sale mal en la Windows de la otra persona

Cuando el `.exe` corre sin consola, no se ve ningún error en pantalla.
Pero **crea un archivo de log** al lado del `.exe` llamado
`enviador_mails.log`. Si algo falla:

- Pedile que abra la carpeta donde está el `.exe`.
- Va a haber un archivo `enviador_mails.log`.
- Que te lo mande — ahí está el detalle del error.

---

## Resumen ultra corto

1. GitHub → New repo (privado) → subir todos los archivos incluyendo
   `.github`
2. Pestaña Actions → esperar tick verde → descargar el artifact
3. Mandar el `.exe` a la persona
4. Ella: doble clic → "Ejecutar de todas formas" la primera vez →
   listo

Para cambios futuros: editás en la web de GitHub, y en 3 min tenés
`.exe` nuevo.
