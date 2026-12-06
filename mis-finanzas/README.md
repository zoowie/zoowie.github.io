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
```

## 1. Publicar en GitHub Pages

1. Crea un repositorio **público** (el plan gratuito de Pages lo exige) llamado, por ejemplo, `mis-finanzas`.
2. Sube todos los archivos de esta carpeta a la rama `main`.
3. En el repositorio: Settings > Pages > Source: "Deploy from a branch", rama `main`, carpeta `/ (root)`.
4. Espera un minuto. La app queda en `https://TU-USUARIO.github.io/mis-finanzas/`.

No pongas la clave del script ni la URL en los archivos: se escriben después, dentro de la app.

## 2. Instalar en el iPhone

1. Abre la dirección anterior en **Safari**.
2. Compartir > **Añadir a pantalla de inicio**.
3. Abre la app desde el ícono nuevo y **empieza a registrar ahí**.

Importante: en iOS, lo que registres en Safari no pasa a la app instalada (cada una guarda sus datos aparte). Por eso conviene instalarla primero y usar siempre el ícono.

## 3. Conectar tu hoja de Google

1. Abre la hoja **Control Finanzas** > Extensiones > Apps Script.
2. Borra lo que haya y pega `apps-script/Code.gs`.
3. Cambia `CLAVE` (una contraseña larga inventada por ti) y `NTFY_TEMA` (un nombre largo y difícil de adivinar, por ejemplo `finanzas-k39x-pq72-mw`).
4. Implementar > Nueva implementación > tipo **Aplicación web**. Ejecutar como: tú. Quién tiene acceso: **Cualquier usuario**. Autoriza los permisos.
5. Copia la URL que termina en `/exec`.
6. En la app: pestaña **Ajustes** > tarjeta "Excel, Google Sheets y avisos". Pega la URL y la clave, y toca **Activar**.

Cada movimiento nuevo, editado o borrado se copia a la hoja unos segundos después. La app reescribe la tabla Movimientos, el saldo inicial, el mes de inicio y las categorías con sus presupuestos. Las fórmulas y los gráficos de Resumen no se tocan.

## 4. Avisos en el teléfono (ntfy)

1. Instala la app **ntfy** desde el App Store.
2. Suscríbete al mismo tema que pusiste en `NTFY_TEMA`.
3. En Apps Script, selecciona la función `instalarAvisoDiario`, toca Ejecutar y acepta los permisos. Queda un aviso diario a las 8:00 (hora de Lima).
4. En la app, toca **Probar aviso**: debe llegar un mensaje a ntfy.

El aviso diario lista las cuotas de Deudas, Servicios y Suscripciones que están "Planeado" y vencen hoy, mañana o ya vencieron. Quien conozca el nombre del tema puede leer los avisos, por eso debe ser largo y privado.

## Actualizar la app

Sube el nuevo `index.html` y cambia el número de `CACHE` en `sw.js` (por ejemplo `mis-finanzas-v2`) para que el teléfono descargue la versión nueva.

## Límites

- La hoja soporta hasta 990 movimientos.
- Los datos viven en un solo dispositivo. La hoja y el botón "Exportar a Excel" sirven de respaldo.
- Los avisos son diarios, no al instante.
