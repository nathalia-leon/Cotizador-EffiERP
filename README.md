# Cotizador Effi ERP → genera la propuesta (Vercel)

Página web donde el comercial **elige el plan y los servicios** (con/sin capacitación, con/sin factura electrónica, con/sin firma) y **genera la propuesta oficial** de Effi ERP en **PowerPoint (.pptx)** y en **PDF**.

- `PPTX`: el mismo motor del skill `propuesta-effi-erp` (9 páginas con la marca oficial).
- `PDF`: versión HTML imprimible (misma marca, datos y pantallas; **no idéntica** al .pptx, porque Vercel no corre LibreOffice).

## Estructura

```
public/index.html        Cotizador (frontend): formulario, plan, toggles y botones.
public/planes.json        Catálogo de planes para el frontend (precios y límites).
api/generate.js           Función serverless: POST /api/generate?format=pptx|pdf
lib/buildPptx.js          Motor del PowerPoint (pptxgenjs).
lib/buildHtml.js          HTML de la propuesta para el PDF.
lib/applyTheme.js         Aplica los colores de marca al .pptx.
assets/                   Logos, pantallas, mapa, fuente, config-effi.json, planes.json.
vercel.json               Config de la función (memoria, duración, archivos incluidos).
```

## Desplegar en Vercel

Necesitas una cuenta de Vercel (el despliegue lo haces tú).

**Opción A — con GitHub (recomendada):**
1. Sube esta carpeta a un repositorio de GitHub.
2. En vercel.com → *Add New → Project* → importa el repo.
3. Framework Preset: **Other**. Deja Build/Output vacíos. Deploy.

**Opción B — con la CLI:**
```bash
npm i -g vercel
vercel        # primer deploy (preview)
vercel --prod # a producción
```

Vercel instala las dependencias (`npm install`) automáticamente.

## Notas importantes

- **Plan de Vercel:** la generación usa Chromium (para el PDF) y rasteriza íconos (para el .pptx), así que conviene el plan **Pro** (la función está configurada a 60 s y ~1.8 GB en `vercel.json`). En el plan Hobby puede cortarse por tiempo.
- **Datos fijos de marca** (firma, cifras, condiciones): `assets/config-effi.json`. Solo la Gerencia los cambia.
- **Precios por país:** el catálogo multi-país está en `public/planes.json`: trae las 6 monedas (Colombia COP, Costa Rica CRC, Ecuador USD, Guatemala GTQ, Rep. Dominicana DOP, Otros países USD), todos los planes con su precio **mensual** por país (el anual se calcula con −20 %), y los adicionales. El cotizador tiene un **selector de país** que cambia moneda, precios y adicionales. Factura, firma y capacitación tienen valor real en Colombia y **estimado editable** en los demás países: confírmalos y edítalos en `public/planes.json`. Si cambian precios, edita ese archivo.
- **PDF vs PPTX:** el .pptx es el entregable oficial; el PDF es una versión HTML equivalente. Si quieres el PDF idéntico al .pptx, ábrelo en PowerPoint y “Guardar como PDF”.

## Local (opcional)

```bash
npm install
vercel dev   # abre el cotizador en http://localhost:3000
```
El respaldo de PDF usa el Chrome del sistema si no está Chromium (variable `CHROME_PATH` para indicar la ruta).
