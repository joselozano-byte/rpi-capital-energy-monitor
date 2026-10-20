# Capital Energy — Vigilancia diaria del Registro Público Concursal (RPC)

**RPI · Strategic Intelligence · Confidencial.** Versión 1.1 — 2026-10-08 (añade envío diario por SMTP).

## Qué hace

Cada día a las **08:00** (hora del Mac) el script `rpc_monitor.py`:

1. Consulta el buscador público del RPC (`www.publicidadconcursal.es`) por NIF para cada sociedad de la lista
   `WATCHLIST` (por defecto Capital Energy Holding Company, S.A., A88514724). Usa los mismos endpoints JSON
   que la web; no requiere sesión, cookies ni captcha.
2. Normaliza todas las publicaciones de las secciones I, II y III y las compara con el estado guardado.
3. Si hay publicaciones **nuevas o modificadas**:
   - descarga los PDF adjuntos a `descargas/`;
   - genera `notas/AAAA-MM-DD_Capital_Energy_RPC_Update_Note.docx` (formato RPI; Markdown si no hay `python-docx`);
   - escribe `CAMBIOS_PENDIENTES.json` (cola de novedades que Claude integra en el informe principal);
   - muestra una notificación de macOS.
4. Siempre: `logs/AAAA-MM-DD_rpc_check.json` (incluye el JSON bruto del RPC, para auditoría),
   una línea en `RPC_Monitor_Log.csv` y `latest_status.json`.
5. **Correo diario por SMTP** desde la cuenta grupoloor.es a `joselozano@rpi-e.com` con la última versión del
   informe principal (`informe/*_vN.docx`), la nota del día y los PDF descargados cuando hay novedades, y un
   resumen del estado del registro en el cuerpo. Asunto: `[RPI] Capital Energy — RPC AAAA-MM-DD — sin novedades`
   o `— NOVEDADES (n)`.

## Correo: configuración

- Las credenciales **no** están en el script. Se leen de un `.env` (KEY=VALUE) con `SMTP_HOST`, `SMTP_PORT`,
  `SMTP_USER`, `SMTP_PASSWORD`, `SMTP_FROM` (opcional) y `SMTP_SECURITY` (`ssl` o `starttls`). Se usa el primero
  que exista: `Capital_Energy_RPC_Monitor/.env` y, si no, `~/RPI/SCADA_Asiener/.env` (el del pipeline diario RPI,
  cuenta joselozano@grupoloor.es en smtp.serviciodecorreo.es:465).
- Parámetros al inicio de `rpc_monitor.py`: `EMAIL_ENABLED`, `EMAIL_MODE` (`daily` = todos los días;
  `on_change` = solo con novedades), `EMAIL_TO`, `EMAIL_CC`, `SMTP_RETRIES` (3) y `SMTP_WAIT_S` (60 s).
- Prueba inmediata del envío: `/usr/bin/python3 ~/RPI/Capital_Energy_RPC_Monitor/rpc_monitor.py --email-test`.
- Ejecución sin correo: `--no-email`. El resultado del envío queda en `latest_status.json` (campo `email`) y
  en `RPC_Monitor_Log.csv`; si falla tras 3 intentos, se muestra una notificación de macOS.

La actualización analítica del informe principal
(`2026-10-08_Capital_Energy_Comprehensive_Corporate_and_Financial_Report_v2.docx`) la realiza la tarea
programada de Claude de las 08:15, que lee `CAMBIOS_PENDIENTES.json` y, si hay novedades, reescribe la
sección 13 y la cronología, y deja la nueva versión en `~/RPI/Capital_Energy_RPC_Monitor/informe/`.

## Instalación (una vez)

```zsh
zsh ~/RPI/Capital_Energy_RPC_Monitor/install.sh
```

El instalador: comprueba Python 3, intenta instalar `python-docx`, hace una primera consulta en modo `--reset`
(semilla del estado: la publicación ya conocida del 22-09-2026 no se marcará como novedad) e instala el agente
`launchd` `com.rpi.rpc-monitor` en `~/Library/LaunchAgents`.

Si el Mac está dormido a las 08:00, launchd ejecuta la tarea al despertar. Si está apagado, se ejecuta en el
siguiente arranque. Para que se ejecute con el equipo dormido, en *System Settings > Energy* activar
*Wake for network access* o programar el despertar con `sudo pmset repeat wakeorpoweron MTWRFSU 07:55:00`.

## Uso manual

```zsh
/usr/bin/python3 ~/RPI/Capital_Energy_RPC_Monitor/rpc_monitor.py            # consulta normal
/usr/bin/python3 ~/RPI/Capital_Energy_RPC_Monitor/rpc_monitor.py --force    # genera la nota aunque no haya cambios
/usr/bin/python3 ~/RPI/Capital_Energy_RPC_Monitor/rpc_monitor.py --reset    # reconstruye el estado sin nota ni correo
/usr/bin/python3 ~/RPI/Capital_Energy_RPC_Monitor/rpc_monitor.py --email-test  # envía ahora el correo de prueba
/usr/bin/python3 ~/RPI/Capital_Energy_RPC_Monitor/rpc_monitor.py --no-email    # consulta sin enviar correo
```

## Añadir sociedades vigiladas

Editar el diccionario `WATCHLIST` al inicio de `rpc_monitor.py` (NIF: nombre). Ejemplos de interés:
Green Capital Power, S.L. (B85945475); Capital Energy Engineering, S.L.; Capital Energy Services, S.L.
(B83410183); las SPV con DUP/AAC; Quantum/Box2Bit si se obtiene su NIF.

## Estructura

```
Capital_Energy_RPC_Monitor/
├── rpc_monitor.py              script principal (solo librería estándar; python-docx opcional)
├── install.sh                  instalador del agente launchd (08:00)
├── com.rpi.rpc-monitor.plist   definición del agente launchd
├── README.md
├── state/rpc_state.json        estado conocido (clave = NIF|sección|id publicación + hash de contenido)
├── logs/                       un JSON por día + salida de launchd
├── descargas/                  PDF adjuntos (AAAA-MM-DD_<id>_<nombre>.pdf)
├── notas/                      notas de actualización en formato RPI
├── informe/                    versiones del informe principal actualizadas por Claude
├── latest_status.json          resumen de la última ejecución
├── CAMBIOS_PENDIENTES.json     cola de novedades pendientes de integrar en el informe
└── RPC_Monitor_Log.csv         histórico de ejecuciones
```

## Qué significa cada tipo de publicación nueva (guía rápida)

| Publicación en el RPC | Lectura |
|---|---|
| Comunicación de apertura de negociaciones (art. 585 TRLC) por el deudor | Suspensión de ejecuciones hasta 3 meses (prorrogable); la compañía busca tiempo para un plan |
| Auto de nombramiento de experto (ya publicado el 22-09-2026) | Experto a petición de acreedores >50 % del pasivo |
| Solicitud u homologación de plan de reestructuración | Plan propuesto (por acreedores o deudor); posible arrastre de clases y cambio de control |
| Sección I — auto de declaración de concurso | Insolvencia declarada; nombramiento de administración concursal |
| Sección II — publicidad registral | Inscripción de resoluciones en el Registro Mercantil |

## Limitaciones

- El RPC publica lo que remiten juzgados, registradores y administradores; puede haber retrasos (el auto de
  31-07-2026 se publicó el 22-09-2026) y errores de grabación (el expediente aparece como 632/2023 cuando
  los autos citan 632/2026).
- Los cambios de estructura del portal (Liferay) pueden romper los endpoints; el script registra el error en
  `logs/` y en la notificación, sin modificar el estado guardado.
- El script no sustituye la consulta del expediente judicial ni el asesoramiento legal.

## Réplica en SharePoint / OneDrive (v1.2 — 2026-10-19)

Al final de cada ejecución, `rpc_monitor.py` replica **toda la carpeta** (informes, notas, descargas, logs, estado y
código; nunca el `.env`) en dos carpetas sincronizadas por OneDrive:

1. SharePoint `RPIP - Documentos / 13_DEV / 06_M&A / 10_M&A_DEV / 2026_Capital_Energy`
2. OneDrive `01_Dirección / 2026_GEP Business Plan / 2026_Estudios_Compañías / Capital_Energy`

- Solo copia ficheros nuevos o modificados (tamaño o fecha); no borra nada en destino.
- Rutas y activación en `MIRROR_DIRS` / `MIRROR_ENABLED`, al inicio del script.
- Tarea adicional de launchd `com.rpi.rpc-monitor-mirror` a las **08:30** (`--mirror-only`), para subir la versión del
  informe que deja la tarea de Claude de las 08:15.
- Réplica manual: `/usr/bin/python3 ~/RPI/Capital_Energy_RPC_Monitor/rpc_monitor.py --mirror-only`
- El resultado queda en `latest_status.json` (campo `mirror`) y en `logs/launchd_mirror_stdout.log`; si falla, aviso de macOS.
- Copia de seguridad previa al cambio: `rpc_monitor.py.bak_20261019` y `com.rpi.rpc-monitor.plist.bak_20261019`.
