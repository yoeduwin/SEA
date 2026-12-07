# Notas para agentes

## Backend de Apps Script
- `BACKEND_FIXES.gs` se publica a mano en Apps Script (proyecto API_CENTRAL, archivo `API_Central.gs`). `TESTS_BACKEND.gs` corresponde a `TEST_BACKE.gs`.
- Cada publicación reemplaza el archivo completo. Las indicaciones para publicar deben usar el archivo de `main` **después** de integrar el PR, nunca el de una rama o PR abierto. Si hay otros PR abiertos que tocan `BACKEND_FIXES.gs`, avísalo: publicar sin ellos borra sus cambios de producción.
- Pasos completos: `MANUAL.md` §8.5 (runUnitTests con 0 FAIL, "Nueva versión" sobre la implementación existente, nunca "Nueva implementación").

## Datos
- El repositorio es público: no subas datos reales de clientes (nombres, RFC, correos). En pruebas usa datos ficticios.
