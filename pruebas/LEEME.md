# Pruebas del portal (no se despliegan)

- `npm test`: lee la T-129 y la T-130 (plantilla 1.3) y revisa totales, etapas, pasos, apartados, separación de precios, versión, "(EJEMPLO", Num 7.1, fechas relativas y etapa por fecha.
- `npm run test:reglas`: matriz de reglas de la Fase 1 en el emulador (Colaborador no carga ni ve precios, Supervisor carga la T-129 en un solo lote, importaciones inmutables...). Requiere Java.

Los Excel de `datos/` NO traen nuestros precios (el repositorio es público); la prueba los inyecta en memoria.
