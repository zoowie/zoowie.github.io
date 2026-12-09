# Mis Finanzas

App web instalable (PWA) para controlar ingresos, gastos, cuotas y ahorros. Funciona en el iPhone sin servidor propio:

- **App:** GitHub Pages (archivos estáticos).
- **Datos:** se guardan en el teléfono (localStorage). Nada personal va a este repositorio.
- **Excel / Google Sheets:** un Apps Script dentro de tu hoja recibe los movimientos (un solo sentido, app a hoja).
- **Avisos:** el mismo script revisa cada mañana las cuotas por vencer y te avisa por ntfy.

## Estructura

```
index.html              la app completa
manifest.webmanifest    nombre, colores e íconos para instalarla
sw.js                   service worker: la app abre sin internet
icons/                  íconos 192, 512 y apple-touch-icon
apps-script/Code.gs     puente con Google Sheets y avisos diarios
.nojekyll               evita que GitHub procese los archivos
tests/                  pruebas automáticas (no hacen falta para publicar)
package.json            solo para correr las pruebas
```

## 1. Dónde está publicada

La app vive en la carpeta `mis-finanzas/` del repositorio `zoowie.github.io`, así que GitHub Pages la sirve en:

**https://zoowie.github.io/mis-finanzas/**

El repositorio es público: nunca pongas la URL del script ni la clave en estos archivos. Se escriben después, dentro de la app, y quedan solo en tu teléfono.

## 2. Instalar en el iPhone

1. Abre la dirección anterior en **Safari**.
2. Compartir > **Añadir a pantalla de inicio**.
3. Abre la app desde el ícono nuevo y **empieza a registrar ahí**.

Importante: en iOS, lo que registres en Safari no pasa a la app instalada (cada una guarda sus datos aparte). Por eso conviene instalarla primero y usar siempre el ícono.

## 3. Conectar tu hoja de Google

1. Abre tu hoja (la plantilla **Control Finanzas** o una hoja nueva y vacía) > Extensiones > Apps Script.
2. Borra lo que haya y pega `apps-script/Code.gs`.
3. Define tu clave y tu tema de avisos. Lo recomendado: en Apps Script, Configuración del proyecto (engranaje) > **Propiedades de la secuencia de comandos** > agrega `CLAVE` (una contraseña larga inventada por ti) y `NTFY_TEMA` (un nombre largo y difícil de adivinar, por ejemplo `finanzas-k39x-pq72-mw`). También puedes escribirlas en las constantes del inicio del código. Mientras la clave siga siendo `CAMBIA-ESTA-CLAVE`, el script rechaza todo.
4. Implementar > Nueva implementación > tipo **Aplicación web**. Ejecutar como: tú. Quién tiene acceso: **Cualquier usuario**. Autoriza los permisos.
5. Copia la URL que termina en `/exec`.
6. En la app: pestaña **Ajustes** > tarjeta "Excel, Google Sheets y avisos". Pega la URL y la clave, y toca **Activar**.

Si la hoja está vacía, el script crea solo las pestañas **Movimientos** (encabezados en la fila 4, datos desde la fila 5) y **Resumen** (saldo inicial en C3, mes de inicio en C4, categorías en B32:B43 y presupuestos en F32:F43). Si ya existen, no cambia nada fuera de esas celdas.

Cada movimiento nuevo, editado, pagado o borrado se copia a la hoja al instante. Si algo falla, aparece un aviso rojo arriba con el botón **Reintentar**.

**Mismos datos en cualquier navegador:** la hoja guarda también una copia completa de tus datos (pestaña oculta `_app`). Al abrir la app en otro navegador o dispositivo (Chrome, Edge, otro teléfono), pega la misma URL y clave en Ajustes y toca Activar: tus datos se cargan solos. Cada vez que abres la app, trae lo más nuevo de la hoja. Si cambias datos en dos navegadores sin conexión a la vez, gana el cambio más reciente. Además, mientras la app está abierta se sincroniza sola cada 15 minutos (y al abrirla, si pasaron más de 15 minutos desde la última vez). iOS no deja que una app web trabaje con la app cerrada, así que en ese caso se pone al día apenas la abres. Si no hay internet, la app recuerda que quedó algo pendiente y lo reintenta al volver la conexión o al abrirla de nuevo. La app reescribe la tabla Movimientos, el saldo inicial, el mes de inicio y las categorías con sus presupuestos. Las fórmulas y los gráficos de Resumen no se tocan.

## Avisos por correo

El script te escribe al correo de tu cuenta de Google:
- cada vez que registras un ingreso o un gasto, y cada vez que marcas un pago o un cobro como hecho;
- cada mañana a las 9:00 (hora de Lima), con las cuotas de deudas, servicios y suscripciones, y con los ingresos planificados que vencen hoy, mañana o ya vencieron.

El aviso diario se instala solo en la primera sincronización. Para usar otro correo agrega la propiedad `CORREO`; para apagarlos, `CORREO_AVISOS = no`. Al actualizar el script, Google pide aceptar el permiso para enviar correos.

## 4. Avisos en el teléfono (ntfy, opcional)

1. Instala la app **ntfy** desde el App Store.
2. Suscríbete al mismo tema que pusiste en `NTFY_TEMA`.
3. En Apps Script, selecciona la función `instalarAvisoDiario`, toca Ejecutar y acepta los permisos. Queda un aviso diario a las 9:00 (hora de Lima).
4. En la app, toca **Probar aviso**: debe llegar un mensaje a ntfy.

El aviso diario lista las cuotas de Deudas, Servicios y Suscripciones que están "Planeado" y vencen hoy, mañana o ya vencieron. Quien conozca el nombre del tema puede leer los avisos, por eso debe ser largo y privado.

## Recordatorios de pago por Telegram (con respuestas)

El script puede escribirte por Telegram los pagos que vencen hoy (o ya vencieron) de Deudas, Servicios y Suscripciones, y tú respondes con botones: qué pagaste, si fue completo o parcial (el monto se escribe), y si hiciste otro pago. Lo que marques se guarda en la hoja y en la app, igual que "Ya pagué" o "Pago parcial". Nunca borra movimientos.

1. En Telegram, escríbele a **@BotFather** > `/newbot` y copia el token.
2. En Apps Script > Propiedades de la secuencia de comandos > agrega `TELEGRAM_TOKEN` con ese token. **Nunca lo pegues en el código ni en este repositorio.**
3. Ejecuta `instalarTelegram` una vez (o abre la app: se instala sola en la siguiente sincronización).
4. Escríbele `/start` a tu bot. Ese chat queda vinculado (te llega un correo) y el bot no responde a nadie más. `/pagos` muestra lo pendiente cuando quieras.

Comandos: `/pagos` (pagos de hoy y vencidos), `/cobros` (tus 3 cobros planificados más próximos, sin el sueldo, para marcarlos como recibidos), `/semana` (pagos y cobros de los próximos 7 días; además llega solo cada lunes a las 9:00) y `/ayuda`. `instalarTelegram` también publica este menú en Telegram.

El recordatorio llega a las 9:00 (Lima). Si respondes "No, todavía no" o no respondes, se repite a las 14:00 y a las 20:00 (cambia `HORA_AVISO` y `HORAS_REPASO` y ejecuta `instalarTelegram`). Google lo envía en algún momento dentro de esa hora. El bot revisa tus respuestas cada minuto, así que puede tardar hasta un minuto en contestar.

## Actualizar la app

Sube el nuevo `index.html` y cambia el número de `CACHE` en `sw.js` (por ejemplo de `mis-finanzas-v2` a `mis-finanzas-v3`) para que el teléfono descargue la versión nueva.

## Pruebas

Desde la carpeta `mis-finanzas`:

```
npm install
npx playwright install chromium
npm test
```

Prueban que la app arranque vacía, que registre y guarde movimientos, la sincronización con Google Sheets (envío, clave incorrecta, URL inválida y reintento sin internet), la exportación a Excel y el script `Code.gs` con una hoja simulada (crea las pestañas, valida la clave y arma los avisos).

## Respaldo y vuelta atrás (rollback)

Antes de cada despliegue se guarda la versión que estaba publicada en una rama de respaldo (`respaldo/mis-finanzas-v1`, `respaldo/mis-finanzas-v2`, …). Para volver a esa versión:

```
git fetch origin respaldo/mis-finanzas-v1
git checkout origin/respaldo/mis-finanzas-v1 -- mis-finanzas
# sube el número de CACHE en mis-finanzas/sw.js para que el teléfono descargue la versión restaurada
git commit -am "Volver a la versión de respaldo v1" && git push
```

Tus datos no se pierden al cambiar de versión: viven en el teléfono y en tu hoja de Google.

## Límites

- La hoja soporta hasta 990 movimientos.
- Los datos viven en un solo dispositivo. La hoja y el botón "Exportar a Excel" sirven de respaldo.
- Los avisos son diarios, no al instante.

## Registro automático: salidas por reconocer e ingresos por Telegram

**Salidas (gastos):** cada 15 minutos el script lee los correos de Yape, Interbank y BCP y toma todo lo que indique una salida de dinero: yapeos y pagos con Yape, Plin, transferencias, pagos con débito o crédito, pagos de servicios y retiros. Ignora rechazos, cambios de moneda, avisos de clave o de cuenta y publicidad. Solo lee: no borra ni marca tus correos. Cada salida queda en la pestaña oculta `_pend`, te avisa por Telegram y aparece en la **campana** de la app como "por reconocer". **No cuenta en tu saldo hasta que tocas Reconocer** (o Editar y Guardar). "No es mío / descartar" la quita sin registrar nada. Los pases entre tus propias cuentas (por ejemplo, Plin a tu propio Yape) se marcan aparte y no se cuentan como gasto.

**Ingresos:** a las 3 p. m. y 9 p. m. el bot de Telegram pregunta si recibiste algún ingreso. Puedes mandarle la captura (la lee Gemini) o escribirlo ("50 Juan Yape"), confirmar o cambiar la categoría. También puedes mandar una captura cuando quieras o usar `/ingreso`. Lo confirmado también llega a la campana para tu segunda verificación.

Propiedades del script (Configuración del proyecto > Propiedades):
- `TITULAR`: tu nombre completo, para reconocer los pases entre tus cuentas (no lo escribas en el código).
- `GEMINI_KEY`: clave de Google AI Studio para leer capturas. Sin ella, el bot pide el ingreso por texto. Opcional `GEMINI_MODELO` (por defecto `gemini-flash-lite-latest`).
- `LEER_CORREOS = no` apaga el lector de correos.

Instalación: ejecuta `instalarTelegram` (instala también el lector cada 15 min y las preguntas de las 3 p. m. y 9 p. m.) y acepta el permiso nuevo para leer Gmail. Para probar sin guardar nada, ejecuta `probarLectorCorreos` y mira el registro de ejecución. Google ejecuta los activadores "a las 3" en algún minuto entre las 3:00 y las 3:59.
