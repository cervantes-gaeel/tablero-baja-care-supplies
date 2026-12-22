# Pruebas del portal (no se despliegan)

`npm install` una vez. Requiere Java para los emuladores.

- `npm test`: lee la T-129 y la T-130 (plantilla 1.3) y revisa totales, etapas, pasos, apartados, separación de precios, Excel original byte por byte, versión, "(EJEMPLO", Num 7.1, fechas relativas y etapa por fecha.
- `npm run test:reglas`: matriz de reglas de Licitaciones en el emulador (Colaborador lista, abre, marca, comenta y adjunta por liga; no carga, no ve precios ni el Excel original; Supervisor carga la T-129 en un lote; importaciones y Excel original inmutables...).
- `npx playwright-core install chromium` (una vez) y `npm run test:cliente` (o `CHROME=/ruta/a/chrome npm run test:cliente`). No necesita internet: el SDK de Firebase se sirve desde `node_modules`. la página real contra los emuladores (Firestore + Auth, proyecto demo-fase1): Colaborador ve y abre la licitación y marca un paso; rol bajado en plena sesión y recarga; lectura negada muestra aviso con Reintentar.

Los Excel de `datos/` NO traen nuestros precios (el repositorio es público); la prueba los inyecta en memoria. Ninguna prueba toca producción.
