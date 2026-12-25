# Historial de versiones

## v1.7.0 — Revisión completa: velocidad y fiabilidad

### Más rápido
- **Apertura**: los datos llegan dentro de la propia página, sin una segunda llamada al servidor, y la app arranca sin esperar a la librería de iconos.
- **Elegir recurso**: calendario y tramos aparecen al instante; la disponibilidad se refresca por detrás y solo se repinta si ha cambiado. *Mis reservas* también es inmediato.
- **Guardado**: los datos se preparan antes del bloqueo y los emails se envían después de soltarlo, así que varios profesores guardando a la vez se esperan menos. Recursos, tramos, cursos y disponibilidad se escriben de una vez, y de la disponibilidad solo se envían las casillas cambiadas.
- **Aprobar todas** las recurrentes: una sola llamada, con una única lectura y escritura de las reservas. Revocar una recurrencia tampoco lee ya las solicitudes dos veces.

### Corregido
- Tramos con guion en el ID (`T-006`, el formato que crea el propio panel): fallaban las recurrentes.
- Al reservar, un error de conexión dejaba bloqueado el botón *Confirmar*; al cancelar, el hueco no se liberaba en pantalla.
- El límite fijo de las 13:10 impedía reservar tramos de tarde para hoy: ahora manda `minutos_antelacion`. El calendario desactiva los días posteriores a `dias_vista_maximo`.
- Panel de administración:
  - Los cambios sin guardar se conservan al cambiar de pestaña, y se avisa al cambiar de recurso en Disponibilidad.
  - Pulsar *Admin* durante la precarga ya no deja la pantalla en blanco, ni pulsarlo justo después de un recurso muestra dos pantallas a la vez.
  - Los tramos nuevos no repiten ID, y se rechazan IDs duplicados o vacíos.
  - Al guardar usuarios no se pierden los que se hayan dado de alta mientras tanto, y siempre queda al menos un administrador activo.
- "Fin de curso" en recurrentes creadas desde julio apunta al año siguiente. Las fechas ya no se desplazan un día por la noche.
- Una recurrencia directa que no puede generar ninguna reserva da error en vez de quedar registrada vacía.
- Aprobar una solicitud recurrente ya no crea reservas de fechas pasadas ni en tramos bloqueados.
- Cambiar el ID de un tramo actualiza también las reservas y solicitudes recurrentes que lo usan.
- Los enlaces de los emails (cancelar, aprobar alta, aprobar recurrente) piden confirmación: antes actuaban solo con abrirse.
- Si un administrador cambia el horario mientras alguien reserva, se avisa en vez de guardar una reserva en un tramo que ya no existe. El ID de un recurso ya guardado no se puede cambiar.
- *Mis reservas* se actualiza también con lo hecho desde otro dispositivo. Cancelar una recurrencia entera respeta `horas_cancelacion`, y no se pueden cancelar reservas ya pasadas.
- Los tramos sin la antelación mínima o más allá del límite de días ya no aparecen como disponibles.
- Recurrentes: las creadas sobre un recurso en mantenimiento conservan la cantidad, el administrador ve las unidades pedidas y no se admite una fecha de fin pasada.
- Incidencias: ya no pueden quedar en un recurso distinto del elegido, ni la nota de una aparecer en otra.
- Una casilla de Config vacía usa el valor por defecto (antes podía bloquear las reservas).
- La instalación nunca borra ni sobrescribe hojas con datos.

### Seguridad
- Consultar la disponibilidad exige ser usuario autorizado; aprobar o listar recurrentes, ser administrador.
- Las notas de las reservas de otros profesores ya no se envían al navegador.
- Corregida una inyección de código posible desde las incidencias, y las notas que empiezan por `=` se guardan como texto.

### Limpieza
- Eliminadas unas 1.000 líneas de código sin uso o duplicado.

**Archivos a actualizar desde la v1.6.1** (todos a la vez): `AdminFunctions.gs`, `Codigo.gs`, `Incidencias.gs`, `ReservasRecurrentes.gs`, `Sesion.gs`, `Setup.gs`, `acceso.html`, `admin-panel.html`, `admin-scripts.html`, `index.html`, `registro.html`, `scripts.html`, `styles.html`. Después, crea una **nueva versión** de la implementación.

## v1.6.1 — Cantidad en reservas recurrentes

### Nuevo
- En los recursos **agrupados** (carros de portátiles, tablets…) las reservas recurrentes permiten elegir la **cantidad por sesión**, tanto al crearlas como administrador como al solicitarlas un profesor. El correo de solicitud al admin muestra la cantidad pedida.

### Corregido
- En recursos agrupados, una sola reserva existente (p. ej. 1 portátil) hacía saltarse la sesión recurrente entera aunque quedasen unidades libres. Ahora se comprueban las unidades disponibles.

**Archivos a actualizar desde la v1.6.0:** `ReservasRecurrentes.gs`, `admin-scripts.html`, `scripts.html` (y `Codigo.gs` solo si quieres que el pie muestre "v1.6.1").

## v1.6.0 — Acceso con código de verificación

### Nuevo
- **Acceso para cualquier cuenta**: si Google no facilita el email del usuario (otro dominio, cuentas @gmail.com…), aparece una pantalla de acceso que envía un **código de 6 cifras** por email. El navegador recuerda la sesión **30 días**; botón **Salir** para cerrarla (ordenadores compartidos).
- Quien entra con su cuenta de Google del mismo dominio no nota ningún cambio.
- Registro de nuevos usuarios también por esta vía (el correo queda verificado con el código).
- Config opcional `dominios_acceso` para limitar a qué dominios se envían códigos.
- Herramienta `diagnosticarArchivos` (ejecutar desde el editor) para comprobar que los HTML se han copiado completos y sin errores.

### Seguridad
- Códigos válidos 10 minutos, bloqueo tras 5 intentos, máximo 3 envíos por correo cada 15 minutos y 60 por hora en total.
- Sesión firmada (HMAC); desactivar a un usuario en *Usuarios* le corta el acceso al instante.
- Los enlaces de aprobación de los emails al administrador (altas y recurrentes) van firmados y funcionan aunque el admin entre con código.

## v1.5.0 — Auditoría completa (septiembre 2026)

### Nuevo
- **Multitramo**: con `permitir_multitramo` activado en *Config*, al reservar se puede elegir cuántos tramos seguidos coger (hasta `max_tramos_simultaneos`). Solo se ofrecen tramos libres consecutivos; en recursos agrupados la cantidad máxima es la menor disponible entre ellos. La reserva es "todo o nada", cada tramo cuenta como una reserva para el límite, y el email incluye un enlace de cancelación por tramo.
- **Motivo obligatorio** (`exigir_motivo`): si se activa, las notas de la reserva pasan a ser obligatorias (se valida también en el servidor).
- **Tope de cancelación** (`horas_cancelacion`): un usuario no puede cancelar con menos de X horas de antelación al inicio del tramo, ni desde la app ni desde el enlace del email. Los administradores quedan exentos. No afecta a cancelar una recurrencia completa.
- **Usuarios en bloque**: botón *Importar* para pegar la lista desde Excel/Sheets/Séneca o subir un CSV (detecta sola la columna del email; "admin"/"sí" marca administrador; ignora cabecera, repetidos y los que ya existen). Botón para **vaciar la lista** de una vez (conserva siempre a los administradores). Nada se aplica hasta pulsar *Guardar*.
- Tabla de usuarios más compacta (una línea por usuario).
- **Guardado en segundo plano** en el panel admin (recursos, horarios, usuarios, cursos, tramos y configuración): ya no bloquea la pantalla; aparece "Guardando…" y un aviso al terminar. Si falla, los cambios quedan pendientes y la barra de Guardar vuelve a aparecer.
- Si el logo del centro no carga, se oculta en vez de mostrar una imagen rota.

### Corregido
- El panel de Configuración mostraba 2 h de tope de cancelación y 30 min de antelación cuando el valor guardado era 0 (al guardar se habría cambiado sin querer).
- **Bucle de registro**: cuando Google no facilita el email del usuario (app implementada desde otro dominio o cuenta @gmail.com) se muestra una pantalla que explica la causa en lugar de pedir el registro una y otra vez.
- **Modo mantenimiento** y **copia de reservas al admin** no funcionaban nunca (los valores de Config se leían mal). ⚠️ Revisa sus valores en la hoja *Config* al actualizar.
- La antelación mínima se calculaba en UTC (1-2 h de desfase): se podía reservar un tramo ya empezado.
- Bloquear un tramo en *Disponibilidad* no cancelaba las reservas recurrentes afectadas.
- Editar los tramos de una recurrencia cancelaba también reservas normales de otros usuarios.
- Usuarios marcados como "FALSE"/"No" se reactivaban al guardar desde el panel; la columna *Especialidad* se desplazaba al borrar usuarios.
- "Sí" con tilde no se reconocía en *Activo*/*Admin*.
- Incidencias: spinner infinito para usuarios no administradores.
- Selector de cursos ignoraba el modo "listado" para no administradores.
- Buscador de cursos del panel admin daba error; los cursos guardados reaparecían con la versión antigua al cambiar de pestaña.
- Los paneles de solicitudes recurrentes pendientes no se refrescaban tras aprobar/rechazar.
- Área/especialidad del usuario no aparecía en la matriz de disponibilidad.
- Al aprobar un usuario por email no se limpiaba la caché correcta.

### Seguridad
- Aprobar/rechazar recurrentes, cambiar el logo y reinstalar el sistema requieren ser administrador.
- Las funciones internas (envío de emails, generación/cancelación masiva de reservas) ya no se pueden invocar desde el navegador.
- Los enlaces de cancelación de los emails van firmados: nadie puede cancelar reservas ajenas. Los enlaces de emails antiguos solo funcionan para el dueño de la reserva o un admin.
- Los usuarios no registrados ya no pueden leer reservas ni emails de otros.
- Textos de usuario escapados en la app y en todos los emails (evita inyección de HTML).
- Cantidad reservada validada (≥ 1).
- Bloqueo (LockService) en todas las escrituras concurrentes.

### Rendimiento
- Tailwind CSS precompilado (antes se compilaba en el navegador en cada carga) y sin dependencia de CDN externo.
- El código del panel admin (~300 KB) solo se envía a administradores.
- Iconify se carga en diferido.
- Menos lecturas de hojas al cargar la página, reservar y guardar en el panel admin; el email de confirmación se envía tras liberar el bloqueo.
- La migración de datos del panel admin se ejecuta una sola vez.

### Limpieza
- Eliminadas ~2.600 líneas de código y CSS sin uso.
- Eliminado el modal "Editar tramos" de recurrencias (no era accesible y el detalle de la recurrencia ya permite quitar tramos uno a uno).
- Reglas CSS duplicadas unificadas; el foco vuelve a verse al navegar con teclado.
- Versión visible al pie de la página.
- Favicon propio (calendario con check, mismo estilo que la cabecera) en todas las páginas de la app.

## v1.4.1
Versión estable previa a la auditoría.
