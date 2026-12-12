# TallerPDF con servidor

App web de herramientas PDF (25 herramientas) con su propio servidor de conversiones.
Una sola dirección sirve la app y el servidor.

- **En tu dispositivo** (los archivos no salen de él): unir, dividir, organizar, eliminar y extraer páginas, comprimir, OCR, JPG a PDF, PDF a JPG, PDF a PowerPoint, PDF a Word (solo texto), rotar, números de página, marca de agua, editar, firmar, proteger y desbloquear.
- **En tu servidor** (el archivo se sube, se convierte y se borra): Word, Excel y PowerPoint a PDF (LibreOffice), HTML a PDF (Chromium), PDF a Word conservando el diseño (pdf2docx), PDF a Excel (pdfplumber), PDF a PDF/A (OCRmyPDF y Ghostscript) y reparar PDF (qpdf y Ghostscript).

## Publicarlo gratis en Render

1. **GitHub.** Entra en <https://github.com> (crea una cuenta si no tienes) y pulsa **New repository**. Ponle de nombre `tallerpdf`, déjalo en **Public** y créalo.
2. En el repositorio vacío, pulsa **uploading an existing file**, arrastra **todos** los archivos de esta carpeta y pulsa **Commit changes**.
3. **Render.** Entra en <https://render.com> y regístrate con tu cuenta de GitHub.
4. En el panel de Render pulsa **New → Blueprint**, conecta GitHub si te lo pide y elige el repositorio `tallerpdf`. Render lee el archivo `render.yaml` y propone un servicio web gratuito llamado `tallerpdf`. Pulsa **Apply** (o **Deploy Blueprint**).
5. La primera construcción tarda entre 10 y 15 minutos. Cuando el servicio diga **Live**, abre su dirección (algo como `https://tallerpdf.onrender.com`). En el pie de la app debe aparecer «Servidor conectado».

Render a veces pide una tarjeta para verificar la cuenta aunque el plan sea gratuito: hace un cobro de verificación de 1 dólar que devuelve de inmediato. El plan **Free** no cobra.

### Lo que hay que saber del plan gratuito

- Tiene 512 MB de memoria y una décima parte de un procesador: las conversiones tardan más que en un computador, y el servidor atiende los trabajos de uno en uno.
- Si nadie lo usa durante 15 minutos se duerme. La siguiente visita lo despierta en cerca de un minuto (Render muestra una pantalla de espera).
- Los archivos subidos se borran al descargar el resultado y, como tarde, a los 30 minutos.

## Opcional: proteger el servidor con una clave

Cualquiera que conozca la dirección puede usar las herramientas. Para exigir una clave:
en Render, abre el servicio → **Environment** → **Add Environment Variable**, con nombre
`TALLERPDF_CLAVE` y la clave que quieras como valor, y guarda. La app la pedirá una vez
en cada dispositivo (también se puede escribir en «Servidor» al pie de la página).

## Otras variables

| Variable | Para qué | Valor por defecto |
| --- | --- | --- |
| `TALLERPDF_MAX_MB` | Tamaño máximo de subida | `50` |
| `TALLERPDF_VIDA_MIN` | Minutos que se guardan los resultados | `30` |
| `TALLERPDF_SIMULTANEOS` | Trabajos a la vez (súbelo solo con más memoria) | `1` |
| `TALLERPDF_ORIGENES` | Sitios que pueden usar el servidor desde otro dominio (CORS) | GitHub Pages y Render de TallerPDF |
| `TALLERPDF_POR_HORA` / `TALLERPDF_POR_DIA` | Conversiones por persona (IP) | `30` / `150` |
| `TALLERPDF_ACTIVOS_POR_PERSONA` | Conversiones en curso a la vez por persona | `2` |
| `TALLERPDF_COLA_MAX` | Conversiones pendientes en total | `6` |
| `TALLERPDF_PETICIONES_MIN` | Peticiones a la API por persona y minuto | `240` |
| `TALLERPDF_MEMORIA_MB` | Memoria máxima de cada programa externo | `360` |

## Seguridad

El servidor es público, así que trata todo lo que recibe como hostil:

- **Límites contra el abuso.** Cada persona (su IP real, la que pone Cloudflare en
  `True-Client-IP`) tiene un tope de peticiones por minuto y de conversiones por hora, por día y
  en curso; además hay una cola total máxima. Quien se pasa recibe un aviso claro (429 o 503).
- **Programas vigilados.** LibreOffice, pdf2docx, OCRmyPDF, Ghostscript y Chromium corren en su
  propio grupo de procesos: se detienen si se pasan de tiempo o de memoria y no pueden escribir
  archivos gigantes. Así un archivo malicioso no tumba el servidor.
- **Archivos validados por dentro.** Se comprueba que cada archivo sea de verdad lo que dice su
  extensión (un .xls que en realidad es una página web se rechaza), se rechazan las «bombas zip»
  y se limita el número de páginas de los PDF.
- **LibreOffice aislado.** Sin red, sin macros y sin actualizar vínculos ni campos al abrir.
- **Chromium sin acceso a la red interna (SSRF).** Todo su tráfico pasa por un proxy propio que
  solo deja salir a direcciones públicas en los puertos 80 y 443, también en redirecciones y en
  los recursos de la página; JavaScript corre sin compilador JIT.
- **PDF a Excel sin fórmulas.** El texto del PDF que empieza por `=` se guarda como texto, para
  que un PDF malicioso no pueda colar fórmulas en tu hoja.
- **Cabeceras de seguridad y CORS cerrado.** CSP, HSTS, `nosniff`, sin incrustar en otros sitios;
  solo las páginas de TallerPDF pueden usar la API desde el navegador. Las librerías del CDN se
  cargan con huella SHA-384 (SRI).
- **Contenedor.** El código pertenece a root y el servicio corre con un usuario sin permisos para
  modificarlo; `tini` recoge los procesos huérfanos y la imagen instala los parches al compilarse.

Recomendado: activa la verificación en dos pasos en GitHub y en Render, y una vez al mes usa
**Manual Deploy → Clear build cache & deploy** en Render para recompilar con los últimos parches.

## Probarlo en tu computador

Con Docker instalado, desde esta carpeta:

```
docker build -t tallerpdf .
docker run --rm -p 10000:10000 tallerpdf
```

y abre <http://localhost:10000>.

## Actualizarlo

Sube a GitHub los archivos nuevos (por ejemplo, un `index.html` actualizado) y en Render pulsa
**Manual Deploy → Deploy latest commit**. GitHub Pages se actualiza solo.
