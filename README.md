# The Coffee Experience — sitio web

Sitio estático de [thecoffeeexperience.vercel.app](https://thecoffeeexperience.vercel.app).
Vercel lo sirve tal cual desde la raíz de `main` (sin build).

- `index.html`: la página. La **configuración** está en el bloque `window.TCE_CONFIG` al inicio:
  - `SHEET_URL`: URL `/exec` de la App web de Google Apps Script (reservas en Google Sheets).
  - `DEMO`: dejar en `false` en producción.
- La reserva lee fechas, horarios, cupo y precio de la planilla (GET) y guarda cada reserva con `action: 'book'` (POST), igual que la versión anterior. El código de descuento se manda como `code`.
- Descuentos: se manejan en la planilla. Config tiene "Descuento general %", "Descuento general $" y la casilla "Mostrar codigo de descuento"; los códigos van en la pestaña Codigos (Código | Descuento % | Descuento $ por persona | Activo).
- `assets/img/propias/` y `assets/video/`: fotos y video del hero de la landing actual.
- `support.js`, `assets/*.jpeg`, `assets/hero.mp4`: de la versión anterior, sin uso en la landing actual.
- `vercel.json`: cache de `/assets` y URLs limpias.

Para cambiar el Sheet: editar `SHEET_URL` en `index.html` y hacer push a `main` (Vercel despliega solo).
