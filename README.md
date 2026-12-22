# ZDZ006 · Sorteo EKT

Aplicación de sorteo de números de Bidasoako Euskal Kultur Taldea (EKT), en un solo archivo HTML (`index.html`, con el logo incluido).

https://bidasoakoekt.github.io/sorteo/

- Rango de números de un mínimo a un máximo.
- Números excluidos del sorteo, escritos a mano (`5, 12, 20-25`) o tocándolos en el tablero.
- Uno o varios números por tirada; por defecto un número ya sorteado no vuelve a salir.
- Azar con el generador criptográfico del navegador (`crypto.getRandomValues`), sin sesgo.
- Nombre para cada sorteo e historial de sorteos anteriores.
- No deja sortear sin nombre. Cada tirada lleva fecha, hora con segundos y quién la hizo.
- Las tiradas no se pueden borrar ni deshacer desde la app.
- Copiar resultados y pantalla completa.
- Castellano y euskera.

## Guardado en Drive

Con Drive conectado, los números los saca el script (`ZDZ006.gs`), no el dispositivo, y la tirada queda guardada en el momento en una hoja de cálculo (`ZDZ006. Sorteo - Base de datos`). El script atiende las peticiones de una en una: aunque dos personas sorteen a la vez, no sale dos veces el mismo número. Si se pierde la respuesta por mala conexión, al repetir la petición sale la misma tirada, no otra. Sin conexión no se sortea.

Las hojas solo admiten filas nuevas y están protegidas: quien tenga acceso a la carpeta puede verlas, pero solo la cuenta propietaria puede cambiarlas.

Un dispositivo sin conectar a Drive sortea por su cuenta y guarda en su navegador. Al conectarlo, sus tiradas se suben marcadas como «Hecha sin conexión a Drive».

La instalación está explicada al principio de [`scripts/ZDZ006.gs`](scripts/ZDZ006.gs).

**Las claves no están en este repositorio y no deben estarlo.** Cada usuario tiene la suya, en una hoja privada de Drive (`EKT. Usuarios y claves de las aplicaciones`) común a todas las apps, y la escribe una vez en cada dispositivo. Para dar de baja a alguien basta con poner «No» en la columna Activo. En cada tirada queda el nombre de quien la hizo.
