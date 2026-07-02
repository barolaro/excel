# Masnet → Excel

App Streamlit que convierte los correos de notificaciones **Masnet**
("Nuevas en [Mis productos]") en formato `.eml` a un archivo Excel
(`.xlsx`) ordenado, con:

- Hoja **Nuevas Publicaciones**: una fila por línea de producto (licitación,
  organismo demandante, fechas, categoría, descripción, unidades, precio, etc.),
  con resaltado según urgencia de cierre ("Cierra hoy" / "Cierra mañana") y
  autofiltro en el encabezado.
- Hoja **Resumen**: totales generales.

## Archivos del proyecto

- `app.py` — la app Streamlit
- `requirements.txt` — dependencias

## Cómo subir a GitHub

1. Crea un repositorio nuevo en GitHub (por ejemplo `masnet-a-excel`), vacío,
   sin README ni .gitignore (para evitar conflictos).
2. En tu computador, dentro de la carpeta con `app.py` y `requirements.txt`:

```bash
git init
git add app.py requirements.txt README.md
git commit -m "App Masnet a Excel"
git branch -M main
git remote add origin https://github.com/TU_USUARIO/masnet-a-excel.git
git push -u origin main
```

(Reemplaza `TU_USUARIO` y el nombre del repo por los tuyos.)

## Cómo desplegar en Streamlit Cloud

1. Entra a [share.streamlit.io](https://share.streamlit.io) con tu cuenta de GitHub.
2. Clic en **"New app"**.
3. Elige el repositorio `masnet-a-excel`, rama `main`, y como archivo principal `app.py`.
4. Clic en **"Deploy"**.

En unos minutos la app queda disponible en una URL tipo
`https://masnet-a-excel-TU_USUARIO.streamlit.app`, lista para que subas
cualquier correo `.eml` de Masnet y descargues el Excel directamente
desde el navegador, sin instalar nada en tu computador.

## Uso

1. Abre la app.
2. Sube el archivo `.eml` del correo de Masnet.
3. Descarga el Excel generado con el botón "Descargar Excel".
