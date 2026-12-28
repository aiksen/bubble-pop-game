# Cómo activar el ranking (una sola vez, unos 5 minutos)

Los puntajes se guardan en una planilla de Google **tuya**. Puedes verla cuando quieras desde el computador o la app de Google Sheets del celular.

1. Entra a **https://sheets.new** con tu cuenta de Google. Se abre una planilla nueva. Ponle de nombre, por ejemplo, `Bubble Pop Ranking`.
2. En el menú de arriba: **Extensiones → Apps Script**. Se abre otra pestaña con un editor de código.
3. Borra todo lo que aparece ahí y pega el contenido completo del archivo **Codigo.gs**. Pulsa el ícono de guardar 💾.
4. Arriba a la derecha pulsa el botón azul **Implementar → Nueva implementación**.
   - En el engranaje ⚙️ junto a "Seleccionar tipo", elige **Aplicación web**.
   - **Ejecutar como:** Yo.
   - **Quién tiene acceso:** Cualquier persona.
   - Pulsa **Implementar**.
5. Google te pedirá permiso (es normal, es tu propio código): **Autorizar acceso** → elige tu cuenta → **Configuración avanzada** → **Ir a … (no seguro)** → **Permitir**.
6. Copia la **URL de la aplicación web** (termina en `/exec`) y pásamela. Yo la pongo en el juego y lo publico.

## Qué verás en la planilla

Una hoja llamada **Puntajes** con una fila por partida: Fecha, Nombre, Puntaje, Modo (Normal, Contrarreloj o Desafío diario), Nivel, Combo máximo, Burbujas reventadas y Día del desafío. Se crea sola con la primera partida.

- Si ves un puntaje falso o un nombre feo, **borra esa fila** y desaparece del ranking del juego.
- El botón 🏆 Rankings del juego muestra el mejor puntaje de cada jugador en cada modo (los 10 primeros).

## Filtro básico anti-trampa

El script rechaza nombres vacíos, puntajes imposibles (más de 5.000.000) y más de un envío cada 5 segundos con el mismo nombre. No es infalible: alguien con conocimientos técnicos podría mandar un puntaje inventado, por eso conviene mirar la planilla de vez en cuando.

## Si cambias el código más adelante

Después de editar el script: **Implementar → Gestionar implementaciones → ✏️ → Versión: Nueva versión → Implementar**. Así la URL sigue siendo la misma.
