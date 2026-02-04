# Verificador de Identidad (Offline)

Proyecto web sin backend que permite:

- Capturar con la **cámara** o subir **imagen** de DNI/NIE.
- Leer el **número de documento** (con letra) vía OCR y el **nombre** (priorizando MRZ si existe).
- Comparar contra tu **Excel** en local (`documento`, `nombre`, `apellido1`, `apellido2`).
- Mostrar **✅** si hay coincidencia (con **tolerancia** en el nombre) o **❌** si no.

## Cómo usar (sin instalar nada)

1. Sube estos archivos a un repositorio de GitHub vacio (web → Upload files).
2. En **Settings → Pages**, elige **Source: GitHub Actions** (ya hay workflow).
3. Espera a que termine el deploy en **Actions**. Se publicará en `https://TU-USUARIO.github.io/verificador-id/`.

## Librerías locales (opcional)

- `libs/tesseract.min.js` y `libs/xlsx.full.min.js` son opcionales. Si no están, se usarán CDNs automáticamente.

## Formato del Excel

Cabeceras requeridas:

- `documento` → DNI/NIE con letra (p.ej., `12345678Z`, `X1234567L`)
- `nombre`
- `apellido1`
- `apellido2` *(puede estar vacío)*

## Aviso legal

- Este sistema **no verifica autenticidad** del documento; solo compara texto extraído con tu base.
- Cumple **GDPR/LOPDGDD**: informar, consentimiento, y minimizar datos.
