# Panel Paladino

App propia de Diego Paladino (instalable, funciona sin conexión):

- **`/`** · Panel: agenda (Google Calendar + pendientes), pendientes de Personal / DP / Nuvó, obras activas y accesos.
- **`/dp/`** · DP: obras particulares (derivada de la app de obras de Nuvó, sin cifrado; se sincroniza con el Sheet "DP · Panel Paladino").
- **`apps-script/panel-paladino.gs`** · script de Google que sincroniza DP, lee/escribe la Agenda, lee Nuvó y Calendar, y hace el backup semanal.

Los datos viven en Google Sheets del Drive de Diego; este repositorio solo tiene el código.
