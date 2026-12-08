# Catálogo Web de Joyas (con Excel + WhatsApp)

Sitio web estático minimalista de joyería que lee los productos y la configuración directamente desde **`catalogo.xlsx`**.

## Estructura del proyecto

- `catalogo.xlsx` — Archivo Excel editable con dos hojas:
  - **`Productos`**: listado de joyas (`Nombre`, `Foto`, `Precio`, `Descripcion`, `Genero`, `Categoria` y columnas opcionales como `Material`, `Disponible`, `Destacado`, `Foto2`, `Foto3`).
  - **`Configuracion`**: nombre de la tienda, subtítulo, **número de WhatsApp**, moneda (`CLP`), mensaje predeterminado, Instagram y ubicación.
- `imagenes/` — Carpeta donde guardas las fotos de tus joyas (`.jpg`, `.png`, `.webp`).
- `index.html`, `css/styles.css`, `js/app.js`, `js/xlsx-reader.js` — Código de la página (100% estático, sin dependencias externas ni compilación).
- `iniciar.sh` — Script para abrir la página en tu computador en `http://localhost:8000`.
- `scripts/regenerar_catalogo.py` — Script opcional para restaurar el `catalogo.xlsx` de ejemplo.

## Cómo usar y editar el catálogo

1. **Cambia tu número de WhatsApp**:
   - Abre `catalogo.xlsx` en Excel, LibreOffice Calc o Google Sheets.
   - Ve a la hoja **`Configuracion`** y reemplaza `Whatsapp` por tu número con código de país, sin `+` ni espacios (ej. `56987654321` para Chile).
   - También puedes personalizar `Nombre_Tienda`, `Subtitulo`, `Mensaje_Whatsapp`, `Instagram` y `Ubicacion`.

2. **Agrega o edita joyas**:
   - En la hoja **`Productos`**, agrega una fila por cada joya:
     - **`Nombre`**: nombre de la joya.
     - **`Foto`**: nombre del archivo dentro de `imagenes/` (ej. `anillo-oro.jpg`) o una URL completa (`https://...`).
     - **`Precio`**: número sin puntos ni signo (ej. `48990`, la página lo muestra como `$48.990`).
     - **`Descripcion`**: texto completo que aparece al hacer clic en la joya.
     - **`Genero`**: `Mujer`, `Hombre` o `Unisex` (las piezas `Unisex` aparecen tanto en Mujer como en Hombre).
     - **`Categoria`**: tipo de joya (`Anillos`, `Collares`, `Aros`, `Pulseras`, etc.) — al elegir Mujer u Hombre se muestran automáticamente sus categorías disponibles.
     - *(Opcionales)* `Material`, `Disponible` (`Sí`/`No`), `Destacado` (`Sí`/`No`), `Foto2`, `Foto3`.
   - Guarda las fotos nuevas dentro de la carpeta `imagenes/` con el mismo nombre exacto.

3. **Ver la página en tu computador**:
   ```bash
   cd ~/Pagina_Joyas
   ./iniciar.sh
   ```
   Luego abre `http://localhost:8000` en tu navegador. Cada vez que edites `catalogo.xlsx` y guardes, solo recarga la página (`F5`) para ver los cambios al instante.

   > **Nota:** Si abres `index.html` con doble clic (`file://`), el navegador bloquea la lectura automática de archivos locales por seguridad; en ese caso la página te mostrará un botón para seleccionar o arrastrar `catalogo.xlsx`.

## Cómo publicarlo gratis en Internet

Al ser un sitio 100% estático, puedes subir la carpeta completa `Pagina_Joyas` directamente a:
- **Netlify Drop** (`app.netlify.com/drop`): arrastra la carpeta `Pagina_Joyas` y obtendrás un enlace público en segundos.
- **GitHub Pages**: sube esta carpeta a un repositorio y activa Pages en la rama `main`.
- **Vercel / Cloudflare Pages**: conecta el repositorio sin necesidad de comando de build.
