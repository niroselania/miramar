# Miramar Gastos

App web simple para cargar, consultar y exportar gastos mensuales de Miramar.

## Deploy con Docker Compose

Subir estos archivos a GitHub:

- `server.py`
- `Dockerfile`
- `docker-compose.yml`
- `.gitignore`
- `README.md`

En Portainer o similar, elegir este repositorio y usar `docker-compose.yml` como compose file.

La app queda disponible en:

```text
http://IP_DEL_SERVIDOR:8765
```

## Datos

La base SQLite se guarda en el volumen Docker `miramar_data`, por eso no se pierde al reiniciar el contenedor.

No subir a GitHub:

- `miramar.db`
- `exports/`
- archivos `.log`

## Novedades (diciembre 2026)

- Nuevo diseño: encabezado estilo playa, tarjetas por mes, colores e íconos por concepto y modo oscuro automático.
- Se quitaron las estadísticas del inicio.
- Selector de año y vista Tarjetas / Tabla (se recuerda la elección).
- Tocar un importe abre el gasto para editarlo (la edición guarda el importe tal cual, sin dividir).
- Aviso previo de cómo se reparte EDEA / Expensas entre dos meses.
- Subtotal "Bimestre" (equivalente a TOTAL 2 MESES del Excel).
- Historial plegable con buscador y filtros; confirmación antes de borrar.
- Importar Excel con ventana y arrastrar y soltar; mensajes de error claros.
- Datos del departamento en tarjetas con botón para copiar.
- La descarga del Excel se genera al momento y ya no acumula archivos en `exports/`.
- Se reemplazó el módulo `cgi` (eliminado en Python 3.13) para que la app siga funcionando en versiones nuevas.
