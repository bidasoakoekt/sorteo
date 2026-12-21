# Sorteo EKT

Aplicación de sorteo de números de Bidasoako Euskal Kultur Taldea (EKT), en un solo archivo HTML (`index.html`, con el logo incluido).

- Rango de números de un mínimo a un máximo.
- Números excluidos del sorteo, escritos a mano (`5, 12, 20-25`) o tocándolos en el tablero.
- Uno o varios números por tirada; por defecto un número ya sorteado no vuelve a salir.
- Azar con el generador criptográfico del navegador (`crypto.getRandomValues`), sin sesgo.
- Historial con hora, deshacer, copiar resultados y pantalla completa.
- Castellano y euskera.

Los ajustes y resultados se guardan en el navegador donde se usa.
