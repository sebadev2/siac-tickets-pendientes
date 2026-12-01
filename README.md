# Tickets abiertos DIMAAO

Página para buscar y filtrar todos los tickets abiertos de DIMAAO (Aseo, Ornato e Higiene) del SIAC, preparada para el Memorándum N° 30196/2026.

- Filtros combinables: departamento, trámite, plazo, días de atraso, dónde está detenido, acción, situación de pago y cubicación.
- Cada opción muestra cuántos tickets quedarían.
- Consultas rápidas, orden por columna, copia de números y exportación a Excel.
- Los números de ticket abren el ticket en `https://siacapp.cerronavia.cl/tickets/{id}` (configurable en la página).

## Requisitos

- Node.js 22.23.4 o superior (recomendado 24).

## Uso local

```bash
npm install
npm run dev       # http://localhost:4321
npm run build     # genera dist/
npm run preview   # sirve dist/ para revisarlo
```

## Publicar en Vercel

1. Subir esta carpeta a un repositorio de GitHub (privado).
2. En Vercel: **Add New → Project**, importar el repositorio. Vercel detecta Astro solo (build `npm run build`, salida `dist`).
3. Antes de compartir el enlace, activar **Settings → Deployment Protection** (contraseña o acceso con cuenta Vercel).

O desde la terminal: `npx vercel` (vista previa) y `npx vercel --prod`.

## Datos

`public/data/tickets.json` se generó con consultas de solo lectura a la base de producción del SIAC, con corte al 01-12-2026. Contiene número de ticket, trámite, estado de tareas, situación de pago y montos; **no** contiene nombres, RUT, direcciones ni otros datos personales de vecinos.

La situación de pago usa la misma lógica que el módulo de Pagos del SIAC (`app/Services/PagosTickets.php`): pagado si caja registró el pago (`PagoAutomatico`), gratuidad si el cobro es $0, orden emitida sin pago, monto sin orden de ingreso, o sin monto.

Formato de cada fila de `rows`:

| Posición | Campo |
|---|---|
| 0 | Número de ticket |
| 1 | Plazo: `v` vencido, `n` en plazo |
| 2 | Días de atraso (vencido) o días para vencer (en plazo) |
| 3 | Etapa: `A` nadie lo tomó, `B` detenido a mitad de camino, `C` hecho y falta cerrar |
| 4 | Acción (solo etapa A): `z` cero movimiento, `v` vecino cumplió y nadie revisó, `e` editado sin avanzar |
| 5 | Días desde el ingreso |
| 6 | Id del trámite (ver `tramites`) |
| 7 | Situación de pago |
| 8 | Monto (`-1` sin cobro) |
| 9 | Orden de ingreso emitida (1/0) |
| 10 | Rebaja aprobada (1/0) |
| 11 | Cubicación realizada en escombros (1/0, `null` si no aplica) |
