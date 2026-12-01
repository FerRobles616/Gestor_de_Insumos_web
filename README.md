# Gestor de Insumos — Empresa Demo (versión en red) v4.7

> **Nota:** este repositorio no incluye datos reales. La base SQLite se crea vacía en `datos/` al iniciar el servidor; para PostgreSQL copiá `postgresql/postgres.ejemplo.json` a `datos/postgres.json`.

*(Antes se llamaba "Generador de Documentos".)*

Gestor web de insumos y generador de documentos: ahora se instala **una sola vez en
una PC** (la que quede prendida, o un servidor) y todos los demás, desde
cualquier PC o celular de la misma red, entran con el navegador — sin instalar
nada.

Incluye, además de generar documentos desde plantillas Word/Excel:

- **Sucursales** precargadas (24, con su encargado y contacto), tomadas de la
  planilla que pasaste y de la lista vigente del sistema de monitoreo de
  impresoras (agrupadas en EMPRESA DEMO, GRUPO B, OTRAS SUCURSALES y MONTA).
- **Insumos**: cargá los modelos de tóner y demás consumibles que manejás
  (arranca vacío, lo vas completando vos).
- **Envío de insumos**: registrá qué se mandó, a qué sucursal, cuándo y quién
  lo envió, y marcá cuándo llegó. Queda un historial filtrable por sucursal y
  estado (enviado / recibido).
- **Administrar plantillas**: igual que antes, subís el .docx/.xlsx, definís
  qué textos se reemplazan (a mano o "detectando" los textos del documento) y
  las columnas repetibles para plantillas Excel.

---

## 1. Instalación (en la PC que va a hacer de servidor)

1. Necesitás Python 3.9 o más nuevo instalado (`python --version` en CMD). Si
   no lo tenés, bajalo de python.org marcando **"Add Python to PATH"**.
2. Copiá toda esta carpeta (`generador_documentos_web`) a esa PC, por ejemplo
   en `C:\GeneradorDocumentos\`.
3. La primera vez que arranque el servidor instala solo las dos librerías que
   necesita (`python-docx` y `openpyxl`) si no las tenés. Si tu red no tiene
   salida a internet, o si el Python que tenés instalado bloquea el
   `pip install` automático (pasa con algunas instalaciones, por ejemplo la
   de MSYS2), instalalas vos a mano desde CMD, parado en esta carpeta:
   ```
   pip install python-docx openpyxl
   ```
   Si eso da error de permisos, probá con `pip install --user python-docx
   openpyxl`, o `pip install --break-system-packages python-docx openpyxl`.
   Si tenés más de un Python instalado (por ejemplo el de python.org y el de
   MSYS2), lo más simple suele ser usar el de **python.org**
   (`https://python.org`, marcando "Add Python to PATH" al instalar) en vez
   del de MSYS2.
4. Copiá tus plantillas reales (los archivos `ACUSE_ENVIO_ENTREGA.docx` y
   `FL-ADM-10_R01_Constancia_de_Recepción_de_Bienes_de_Uso_.xlsx`, o los que
   uses) dentro de la carpeta `plantillas/`. También podés subirlas después
   desde la pestaña **Administrar Plantillas** del panel.

## 2. Arrancar el servidor

```
python servidor_documentos.py
```

Vas a ver algo así:

```
Panel en esta PC   : http://localhost:8090
Desde la red       : http://192.168.1.50:8090
```

La segunda dirección es la que le pasás a cada persona de la oficina: la
escriben en el navegador (Chrome, Edge, el que sea) y entran al mismo panel,
con los mismos datos, en tiempo real.

Para que solo se vea desde esa PC (sin compartir en la red):
```
python servidor_documentos.py --solo-local
```

Para cambiar el puerto:
```
python servidor_documentos.py --puerto 9000
```

**Dejalo corriendo** mientras la gente lo use (podés minimizar la ventana).
Si necesitás que arranque solo con Windows, se puede armar una tarea
programada tal como se explica para el monitor de tóner (Programador de
tareas → Crear tarea → Desencadenador "Al iniciar el equipo" → Acción
`python.exe servidor_documentos.py`, con "Iniciar en" apuntando a esta
carpeta) — avisame si querés que te arme ese instalador.

## 3. Cómo se guardan los datos

Desde la v4.7 todo queda en una base **SQLite**: `datos/gestor_insumos.db`
(ver más abajo, "Base de datos SQLite"), o en **PostgreSQL** si existe
`datos/postgres.json` (ver "Base de datos PostgreSQL"). Los archivos adjuntos (acuses
escaneados, documentos generados) quedan en la carpeta `comprobantes/`.

Como todos los usuarios hablan con el mismo servidor, todos ven los mismos
datos al instante — no hay que sincronizar nada a mano. El servidor guarda
solo una copia diaria en `datos/respaldos/`; igual conviene, de vez en
cuando, copiar `datos/` y `comprobantes/` a otro lado (con el servidor cerrado).

## 4. Sucursales precargadas

Las sucursales se cargan desde el panel (sección Sucursales), agrupadas por
empresa. El repositorio no incluye datos reales: la base se crea vacía en
`datos/` la primera vez que se inicia el servidor.


## 5. Insumos y envío de insumos

- Cargá primero los modelos en **Insumos** (por ejemplo "Toner Brother
  TN1000").
- En **Envío de Insumos**, elegís la sucursal y el insumo (o escribís la
  descripción a mano si es algo puntual), y se guarda con fecha y
  responsable. Se marca "Recibido" con un clic cuando confirman que llegó.
- La tabla se puede filtrar por sucursal y por estado, para ver de un
  vistazo a quién le falta llegar el tóner.

### Inicio automático con Windows

En la carpeta `inicio_automatico/` hay scripts para que el servidor arranque
**solo, en segundo plano (sin ventana), cada vez que se prende el equipo**,
aunque nadie inicie sesión:

| Script | Qué hace |
|---|---|
| `instalar_inicio_automatico.bat` | Se ejecuta **una sola vez** (pide administrador). Crea la tarea programada "Gestor de Insumos" (al iniciar el equipo, como SYSTEM), abre el puerto 8090 en el Firewall y arranca el servidor en ese momento. |
| `reiniciar_servidor.bat` | Lo detiene y lo vuelve a iniciar (usalo después de actualizar el programa). |
| `detener_servidor.bat` | Lo detiene hasta el próximo reinicio del equipo. |
| `ver_registro.bat` | Abre `datos/servidor.log` (lo que antes se veía en la ventana negra). |
| `quitar_inicio_automatico.bat` | Deshace todo (tarea y regla del firewall). No toca los datos. |

Con el inicio automático instalado **ya no hace falta abrir
`iniciar_servidor.bat`**: el panel se abre con `abrir_panel.bat` o entrando a
`http://<nombre-de-esta-PC>:8090` desde otra PC. Si movés la carpeta del
programa, volvé a ejecutar el instalador.

### Base de datos SQLite (nuevo en v4.7)

Los datos ahora se guardan en una base **SQLite**: un solo archivo,
`datos/gestor_insumos.db` (no hay que instalar nada, viene con Python).

- **Migración automática:** la primera vez que arranca el servidor v4.7,
  importa los `.json` de antes y los mueve a `datos/json_migrados_<fecha>/`
  (quedan como respaldo, no se borran).
- **Tablas:** `sucursales`, `insumos`, `envios` (los tickets), `envio_items`,
  `comprobantes`, `movimientos_stock`, `plantillas` y `config`. Se pueden
  mirar o exportar con **DB Browser for SQLite** (sqlitebrowser.org) —
  mejor con el servidor cerrado, o solo para leer.
- **Respaldo diario automático:** cada vez que arranca, si todavía no hay
  copia del día, guarda una en `datos/respaldos/` (conserva las últimas 14).
- Para hacer una copia a mano: cerrá el servidor y copiá la carpeta `datos/`
  completa junto con `comprobantes/`.
- Los archivos `gestor_insumos.db-wal` y `-shm` son parte de la base mientras
  el servidor está abierto: no los borres.

### Base de datos PostgreSQL (opcional)

En lugar de SQLite, los datos pueden ir a la base **`gestor_insumos`** de
PostgreSQL (esquema `insumos`, creada con `postgresql/01_esquema.sql`).

- **Cómo se activa:** copiá `postgresql/postgres.ejemplo.json` a
  `datos/postgres.json`, completá la contraseña y reiniciá el servidor
  (`inicio_automatico/reiniciar_servidor.bat`). Al arrancar tiene que decir
  `Base de datos : PostgreSQL gestor_insumos en localhost:5432 (esquema insumos)`.
  La contraseña también puede ir en la variable de entorno
  `GESTOR_PG_PASSWORD` en lugar del archivo.
- **La primera vez** copia sola todo lo que había en SQLite (sucursales,
  insumos, tickets, movimientos, plantillas y el número de ticket). Lo hace
  una sola vez: después `gestor_insumos.db` queda quieto y ya no se usa.
- **Librería:** necesita `psycopg`; si falta, el servidor la instala solo
  (o a mano: `pip install "psycopg[binary]"`).
- **Si PostgreSQL no responde, el servidor no arranca** y explica por qué (así
  los datos nunca quedan repartidos entre dos bases).
- **Volver a SQLite:** renombrá `datos/postgres.json` (o poné `"activo": false`
  adentro) y reiniciá. Ojo: SQLite vuelve con los datos que tenía el día que
  se pasó a PostgreSQL; lo cargado después queda solo en PostgreSQL.
- **Respaldo diario automático:** con `pg_dump` (lo busca en
  `C:\Program Files\PostgreSQL\<versión>\bin`) en
  `datos/respaldos/gestor_insumos_pg_<fecha>.backup` (conserva los últimos 14).
  Para restaurar uno: `pg_restore -U postgres -d gestor_insumos --clean -n insumos <archivo>`.
- Se puede consultar con pgAdmin o psql sin cerrar el servidor. Hay vistas
  listas: `insumos.v_envios`, `insumos.v_envios_por_sucursal` e
  `insumos.v_insumos_bajo_stock`. Si se edita algo a mano, que sea con el
  servidor cerrado o sabiendo que el panel puede pisarlo al guardar.
- Si se elimina una sucursal o un insumo, los tickets y movimientos que lo
  usaban quedan sin el vínculo (se conserva el nombre escrito).

### Nuevo diseño (v4.6)

Interfaz clara con menú lateral azul (en el celular se abre con el botón
flotante de abajo), tarjetas con resumen en **Envío de insumos** (tickets
abiertos, cerrados en 30 días, sucursales a verificar, stock bajo) y la
tipografía Nunito Sans incluida en `static/vendor/fonts/` (funciona sin
internet). Los mensajes de abajo se ocultan solos a los pocos segundos.

### Stock de insumos (nuevo en v4.5)

- El stock **se descuenta solo al crear cada ticket** (al generar el
  documento o al registrar un envío a mano), porque es cuando el insumo sale
  del depósito. Si **eliminás** el ticket, lo descontado **se devuelve**.
  Cerrar o reabrir un ticket no cambia el stock.
- Solo se descuentan los ítems que coinciden con un insumo de la lista: el
  modelo cargado en Insumos ("TN1000", "MP 301") tiene que aparecer en el
  contenido del documento. Lo que no coincide queda como texto libre y el
  sistema avisa "Sin descontar".
- Si no alcanza el stock, **avisa antes** de generar o registrar, pero deja
  seguir (el stock queda en negativo hasta que cargues el ingreso).
- En **Insumos**: stock en colores (rojo agotado, amarillo debajo del mínimo),
  recuadro de **stock bajo**, botón **＋ Ingreso** (suma lo que llegó) o
  **Ajuste** (dejar el stock en lo que contaste) y el **historial de
  movimientos** de cada insumo, con el ticket de cada salida.
- Los movimientos quedan en `datos/movimientos_stock.json`.
- Los números de ticket **nunca se repiten**, aunque elimines un ticket
  (`datos/contador_tickets.json`), para que un papel impreso no termine
  asociado a otro envío.

### Tickets de envío (nuevo en v4.4)

Cada vez que **generás un documento** (Acuse de Envío, Constancia de Bienes…)
se abre un **ticket** en **Envío de Insumos** (ENV-0001, ENV-0002…) con la
sucursal, el contenido, la fecha y el responsable que cargaste. El número se
**imprime en el documento** ("Ticket N° ENV-0012": debajo del título en el
acuse, arriba a la derecha en la constancia).

- El ticket queda **Abierto** hasta que cargás su comprobante (el acuse
  firmado escaneado). Al cargarlo se **cierra solo** — ya no hay que "marcar
  recibido".
- Al **escanear** el acuse firmado, el sistema lee el número de ticket y
  ofrece **📎 Adjuntar y cerrar ticket**. Si el número no se lee (o es un
  documento viejo sin número), propone los tickets abiertos que más se
  parecen (misma sucursal, mismo contenido, misma fecha).
- En la tabla, cada ticket abierto tiene **📎 Cerrar con comprobante**, y los
  cerrados **Reabrir**. Se puede filtrar por Abiertos / Cerrados y buscar por
  número de ticket.
- En el visor del ticket se puede descargar de nuevo el **documento generado**
  (para reimprimirlo) y, en "Datos leídos", se marca con ✔ si el número de
  ticket del papel coincide.
- Si generás un documento que **no** es un envío (o lo reimprimís), destildá
  **🎫 Crear ticket de envío** antes de generar.
- Los envíos que se registran a mano también son tickets: quedan abiertos, o
  cerrados directamente si les adjuntás el comprobante al registrarlos.

### Escanear un acuse (nuevo en v4.1)

En **Envío de Insumos** está el botón **📷 Escanear acuse**. Subís la foto o el
escaneo del *Acuse de Envío* ya impreso (JPG, PNG o PDF; desde el celular
también podés sacar la foto en el momento) y el sistema lee el texto y completa
solo:

- **Cantidad e insumo**, desde "Contenido del envió: (1) Toner DR TN1000". Si el
  modelo coincide con uno cargado en **Insumos**, lo elige de la lista; si no,
  lo deja como descripción libre. Si el acuse trae varios ítems, ofrece
  registrarlos todos juntos o elegir uno.
- **Sucursal**, desde "Local/Sucursal a enviar".
- **Fecha** y **responsable** ("yo Nombre Apellido…").
- "Para" y "Área" quedan en **Observaciones**.

Los campos que se completaron solos quedan resaltados en violeta: revisalos y
tocá **Registrar envío**. La lectura (OCR) se hace en el navegador de cada
usuario con las librerías de `static/vendor/`, así que no hace falta instalar
nada ni tener internet. La primera vez tarda unos segundos más porque carga el
idioma español (~2 MB). Funciona con texto impreso; lo escrito a mano
(por ejemplo una cantidad corregida con birome) puede no leerse bien.

**Nuevo en v4.3:** también lee la **Constancia de Recepción de Bienes de Uso**
(FL-ADM-10): toma de la fila impresa la fecha, "(1) Mouse con Cable", el área y
los responsables de entrega y de uso (la sucursal se elige a mano, porque la
constancia no la trae con nombre). Si la hoja se escaneó **de costado o al revés**
la endereza sola. Las filas escritas a mano no se pueden leer.

Si el panel muestra una franja amarilla diciendo que **el servidor es otra
versión**, es porque sigue abierto un servidor viejo: cerralo (o finalizá
`python.exe` en el Administrador de tareas), abrí de nuevo `iniciar_servidor.bat`
y recargá con Ctrl + F5. El servidor nuevo, si encuentra otro usando el mismo
puerto, no arranca y lo avisa en la ventana negra.

### Comprobantes de cada envío (nuevo en v4.2)

- El acuse que escaneás **queda guardado como comprobante** del envío.
- En el formulario, **📎 Adjuntar archivos** te deja sumar más documentos antes
  de registrar (remito, foto de la entrega, el acuse de recepción firmado…).
  Se aceptan imágenes, PDF, Word y Excel.
- En la tabla, la columna **Comprob.** muestra cuántos tiene cada envío
  (`📎 2`). Al tocarla se abre el **visor**:
  - a la izquierda, la vista previa del documento (imágenes y PDF; Word/Excel
    se descargan; botón **⟳ Girar** si quedó de costado) y pestañas para pasar de un comprobante a otro o
    **＋ Agregar** más;
  - a la derecha, los **datos importantes**: sucursal (con encargado y
    contacto), insumo, cantidad, fecha y días transcurridos, responsable,
    estado (con botón para marcar recibido) y los **datos leídos del
    documento**, con ✔ si coinciden con el registro o ⚠ si no (por ejemplo,
    si el acuse dice 1 unidad y se registraron 2).
- Los archivos se guardan en la carpeta `comprobantes/` (se crea sola). Al
  eliminar un envío se borran también sus comprobantes. **Cuando hagas copia
  de `datos/`, copiá también `comprobantes/`.**
- Las fotos de más de 1,5 MB se achican automáticamente al subirlas para no
  llenar el disco, sin que dejen de leerse bien.

## 6. Seguridad

Igual que el panel del monitor de tóner: **no pide usuario ni contraseña**,
pensado para uso dentro de la red interna de la empresa. No lo expongas a
internet ni le abras el puerto en el firewall de borde.

## 7. Estructura de archivos

```
generador_documentos_web/
├── servidor_documentos.py   ← arrancar esto (o usar inicio_automatico/)
├── inicio_automatico/       ← scripts para que arranque solo con Windows
├── motor_documentos.py      ← motor de generación (no tocar)
├── base_datos.py            ← elige SQLite o PostgreSQL (no tocar)
├── base_datos_sqlite.py     ← acceso a la base SQLite (no tocar)
├── base_datos_pg.py         ← acceso a la base PostgreSQL (no tocar)
├── postgresql/              ← esquema SQL, ejemplo de postgres.json y scripts
├── datos/                   ← gestor_insumos.db, postgres.json y respaldos/
├── comprobantes/            ← archivos adjuntos a los envíos (hacer copia)
├── plantillas/              ← tus archivos .docx / .xlsx originales
├── generados/                ← carpeta temporal (se vacía sola)
└── static/
    ├── panel.html            ← el panel web
    └── vendor/               ← librerías del lector de acuses (no tocar)
```
