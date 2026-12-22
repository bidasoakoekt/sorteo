# ZDZ006 · Sorteo EKT

Aplicación de sorteo de números de Bidasoako Euskal Kultur Taldea (EKT), en un solo archivo HTML (`index.html`, con el logo incluido).

https://bidasoakoekt.github.io/sorteo/

- Rango de números de un mínimo a un máximo.
- Números excluidos del sorteo, escritos a mano (`5, 12, 20-25`) o tocándolos en el tablero.
- Uno o varios números por tirada; por defecto un número ya sorteado no vuelve a salir.
- Azar con el generador criptográfico del navegador (`crypto.getRandomValues`), sin sesgo.
- Nombre para cada sorteo e historial de sorteos anteriores.
- Resultados con hora, deshacer, copiar y pantalla completa.
- Castellano y euskera.

## Guardado en Drive

Las tiradas y los ajustes se guardan primero en el dispositivo y después en una hoja de cálculo de Drive (`ZDZ006. Sorteo - Base de datos`), a través de un script de Google Apps Script. Si no hay conexión, los cambios quedan en una cola y se reintentan solos. Cada tirada lleva un identificador único, así que un reintento no la duplica. Las tiradas deshechas no se borran: quedan como «Anulada».

La instalación está explicada al principio de [`scripts/ZDZ006.gs`](scripts/ZDZ006.gs).

**Las claves no están en este repositorio y no deben estarlo.** Cada usuario tiene la suya, en una hoja privada de Drive (`EKT. Usuarios y claves de las aplicaciones`) común a todas las apps, y la escribe una vez en cada dispositivo. Para dar de baja a alguien basta con poner «No» en la columna Activo. En cada tirada queda el nombre de quien la hizo.

Sortea desde un solo dispositivo a la vez: dos dispositivos que sorteen en el mismo momento podrían sacar el mismo número.
