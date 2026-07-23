# Segmentador de Órdenes

Aplicación web local para segmentar bases grandes de órdenes o retenciones en formato CSV o XLSX. El procesamiento se realiza completamente en el equipo, detecta automáticamente la estructura y genera un CSV unificado con las columnas `SEGMENTO` y `CAMPANAS`.

## Iniciar en Windows

1. Instala Python 3.11 o superior si todavía no está disponible.
2. Haz doble clic en `iniciar.bat`.
3. La aplicación abrirá `http://127.0.0.1:5000` en el navegador.
4. Selecciona la base, define la fecha de ejecución o corte y pulsa **Procesar base**.

También puede iniciarse desde una terminal:

```powershell
python app.py
```

No requiere Flask, pandas, openpyxl ni otras dependencias externas.

## Ejecutar con Docker

1. Copia `.env.example` como `.env` y reemplaza `APP_PASSWORD` por una clave larga y única.
2. Construye e inicia el servicio local:

```powershell
docker compose -f compose.yaml -f compose.local.yaml up --build -d
```

3. Abre `http://127.0.0.1:5000` e ingresa el usuario y la contraseña configurados.
4. Para detenerlo:

```powershell
docker compose -f compose.yaml -f compose.local.yaml down
```

El volumen nombrado `segmentador_jobs` conserva los CSV y resúmenes durante los reinicios. No uses `down -v` salvo que quieras eliminar también esos resultados.

## Desplegar en Dokploy

La configuración de producción está en `compose.yaml` y no publica el puerto 5000 directamente en el VPS.

1. Sube este proyecto a un repositorio Git accesible desde Dokploy.
2. En Dokploy crea un servicio **Docker Compose**, selecciona el repositorio y usa `compose.yaml`.
3. En **Environment** configura obligatoriamente:

```dotenv
APP_USERNAME=tu_usuario
APP_PASSWORD=una_clave_larga_y_unica
```

4. Despliega el servicio.
5. En **Domains**, agrega el dominio al servicio `segmentador` y selecciona el puerto interno `5000`.
6. Activa HTTPS antes de cargar bases reales. La autenticación básica solo debe usarse sobre HTTPS.
7. Configura copias de seguridad para el volumen nombrado `segmentador_jobs` si necesitas conservar los resultados ante una migración del VPS.

> **Bases grandes y Cloudflare:** la carga actual envía cada archivo en una sola petición. Si el dominio está detrás del proxy de Cloudflare, sus límites de carga pueden impedir archivos grandes (100 MB en Free/Pro, 200 MB en Business y 500 MB por defecto en Enterprise). Para conservar el límite de 2 GB usa un registro DNS sin proxy (DNS only) o accede directamente al dominio servido por Dokploy.

La ruta `/health` permanece sin autenticación para que Docker y Dokploy puedan comprobar el estado del contenedor. El resto de la aplicación exige las credenciales configuradas. Dokploy inyecta sus variables mediante las referencias `${APP_USERNAME}` y `${APP_PASSWORD}` presentes en el Compose.

Documentación oficial: [Docker Compose en Dokploy](https://docs.dokploy.com/docs/core/docker-compose) y [dominios para Docker Compose](https://docs.dokploy.com/docs/core/docker-compose/domains).

## Reglas configuradas

| Segmento | Descripción | Estado |
|---|---|---|
| Cambio de Plan | Cambio de Plan | Todos; `FECHA_MODIFICACION` = día actual de Bogotá |
| Traslado Exitoso | Traslado | RM-CA Exitoso; `FECHA_MODIFICACION` = día actual de Bogotá |
| Cancelación Completada | Cancelación Voluntaria | Estado exitoso; `FECHA_EJECUCION` = día actual de Bogotá |
| Cancelación Pendiente | Cancelación Voluntaria | Estado pendiente; `FECHA_CREACION + 1 día` = día actual de Bogotá |
| Retenciones | Retenido | Familia Acción: Cesión, Oferta o Suspensión; Tecnología obligatoria FTTH; FECHA_CREACIONI = D-1 |

Para las bases de órdenes, la fecha de corte no se utiliza. El motor toma automáticamente el día actual de Bogotá y aplica el campo diario correspondiente a cada segmento. En cancelaciones pendientes, `FECHA_EJECUCION` conserva el valor original y variable de cada registro.

Cada registro incluye `CAMPANAS` según el segmento: `Exp_Cierre_Ciclo_CambioPlan`, `Exp_Cierre_Ciclo_Traslado`, `Exp_Cierre_Ciclo_CancelacionCompletada`, `Exp_Cierre_Ciclo_CancelacionPendiente` o `Exp_Cierre_Ciclo_Retenciones`. El CSV no incluye la antigua columna `CUMPLE_FILTRO_1_DIA`.

Para bases de retenciones se toma la hoja o tabla que contenga `FAMILIA_ACCION`, `DESCRIPCION`, `TECNOLOGIA_AGR` (también acepta `TECNOLOGIA` o `TECNOLOGIA_PL`) y `FECHA_CREACIONI`. Solo se incluyen filas del día calendario anterior a la fecha de corte elegida y la tecnología debe ser exactamente FTTH. Para `Oferta` y `Cesión`, `FECHA_EJECUCION` se reemplaza por la fecha de corte; para `Suspensión`, se conserva la ejecución real (`FECHA_EJECUCION` o, si no existe, `FECHA_MODIFICACION`).

Las comparaciones ignoran mayúsculas, espacios duplicados y tildes, pero el CSV conserva los textos originales.

## Columnas obligatorias

- `FECHA_CREACION`
- `FECHA_MODIFICACION`
- `ESTADO_ORDEN`
- `DESCRIPCION_TIPO_TRAMITE`
- `PRECIO_CON_IVA`
- `ID_CUENTA_FACTURACION`
- `FECHA_EJECUCION`
- `NOMBRE_ANT`
- `PRODUCTO_BUNDLE`

`NUMERO_ORDEN` es opcional. También se reconocen encabezados equivalentes con espacios o tildes.

Para Retenciones son obligatorias `FAMILIA_ACCION`, `DESCRIPCION`, una columna de tecnología y `FECHA_CREACIONI`. `NUMERO_RETENCION`, `CUENTA_FACTURACION`, `FECHA_CREACION` y la ejecución real se incluyen cuando están disponibles.

## Precisión e integridad

La exclusión por motivo aplica tanto a Cancelación Voluntaria como a Retenciones. Si la base principal de Retenciones contiene `MOTIVO`, el filtro se ejecuta directamente; también puede adjuntarse una base de intenciones RF para hacer el cruce por cuenta. En órdenes se cruza `ID_CUENTA_FACTURACION` y en Retenciones `CUENTA_FACTURACION`; se excluyen las cuentas cuyo `MOTIVO` normalizado sea `Negación contractual - No contactar`. La base RF adicional debe incluir `CUENTA_FACTURACION` y `MOTIVO`.

- Los archivos se leen por flujo para soportar bases grandes.
- Los identificadores se mantienen como texto para evitar pérdida de ceros iniciales.
- El CSV se escribe en UTF-8 con BOM para que Excel reconozca correctamente las tildes.
- Antes de habilitar la descarga, la aplicación vuelve a leer el CSV y reconcilia sus conteos por segmento.
- También compara una huella SHA-256 calculada por fila para detectar cualquier alteración de contenido durante la escritura.
- Los CSV con filas desalineadas, delimitadores incorrectos o comillas rotas se rechazan en lugar de rellenarse silenciosamente.
- Si faltan columnas o el XLSX está dañado, el proceso se detiene con un mensaje claro y no entrega un resultado parcial.
- Los archivos temporales se conservan localmente durante 24 horas.

## Ejecutar las pruebas

```powershell
python -m unittest discover -s tests -v
```
