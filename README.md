# Inventario desde el celular (ejemplo)

Ejemplo básico para controlar desde el celular, en cualquier parte, un inventario que vive en un Excel del PC, y ver la cámara del PC.

- **Página del celular:** carpeta `docs`, publicada gratis con GitHub Pages.
- **Puente:** `puente/servidor.py` corre en el PC. Lee y escribe el Excel, toma la foto de la cámara y pide una clave para todo.
- **Túnel:** `cloudflared` crea una dirección `https://...trycloudflare.com` gratuita que llega al puente sin abrir puertos del router.

El Excel, la clave y los respaldos quedan en la carpeta `datos`, que no se sube a GitHub.

## Uso

1. Doble clic en `Iniciar puente.bat`. La primera vez crea `datos/inventario.xlsx` con productos de ejemplo.
2. Se abre una página con un código QR. Escanéelo con la cámara del celular.
3. En el iPhone, en Safari: Compartir > Agregar a pantalla de inicio. Queda como una app.

Mientras la ventana del puente esté abierta, desde el celular se puede:

- registrar lo producido, lo empacado (descuenta el granel y suma las unidades) y lo descontado;
- ver el inventario y los últimos movimientos, que se actualizan cada 5 segundos;
- ver la cámara del PC (se apaga sola si nadie la mira).

## Dos perfiles: dueña y empleada

La página del puente en el PC muestra dos códigos QR, uno por persona. Cada uno lleva su propia clave.

- **Dueña:** todos los permisos.
  - Registra todo.
  - Ve la bandeja **Por revisar** con lo que hizo la empleada y lo aprueba, uno por uno o todo junto.
  - Puede anular un registro. Al anularlo el inventario vuelve a como estaba y queda una fila "Anulación".
  - Ve la cámara.
  - Desconecta el celular de la empleada con un botón. Eso le pone una clave nueva y el celular viejo ya no entra.
- **Empleada:** registra producción, empaque y salidas.
  - Lo suyo cuenta en el inventario al instante y queda marcado "Por revisar".
  - No ve la cámara, no aprueba ni anula, y no desconecta celulares.

En la hoja Movimientos, las columnas **Quién** y **Revisión** dicen quién hizo cada registro y si ya se aprobó o se anuló. La clave que ya existía quedó como la de la dueña.

`python puente/servidor.py --nueva-clave-empleada` cambia solo la clave de la empleada desde el PC.

## Sticker NFC de producción

Un sticker pegado en producción abre directo la pantalla para registrar una tanda: qué se preparó, cuántas canecas salieron y qué insumos se gastaron (alcohol, cloro, esencias...). Todo queda en el Excel en un solo registro: el producto suma y cada insumo resta.

- Dirección que se graba en el sticker: `https://ingenieriabyd07-tech.github.io/inventario-celular-demo/#produccion`
- Grabarlo con la app **NFC Tools** (Android o iPhone): Escribir > Agregar un registro > URL/URI > pegar la dirección > Escribir y acercar el sticker. Sirve un NTAG213 o mayor.
- Cada celular se conecta una sola vez escaneando el QR del puente. Si tocan el sticker antes de conectarlo, la página lo pide y después sigue sola a producción.
- La etiqueta para imprimir y pegar encima del sticker es `sticker-produccion.png`. Trae el mismo enlace en QR para los celulares sin NFC.
- En el Excel, la columna **Caneca** dice cuánto trae una caneca de cada granel (20 L, 45 kg...). El puente la agrega sola a un Excel viejo.

## Requisitos del PC

- Python 3 con `openpyxl`, `opencv-python` y `qrcode[pil]`.
- `cloudflared` en el PATH o en la carpeta `herramientas`.

## Cuidados

- Si el Excel está abierto en el PC, el registro avisa que hay que cerrarlo.
- Cada día, antes del primer cambio, se guarda una copia en `datos/respaldos`.
- `python puente/servidor.py --nueva-clave` cambia la clave. Los celulares conectados tienen que volver a escanear.
- La dirección del túnel cambia cada vez que se reinicia el puente. El puente la publica en `docs/servidor.json` y la página la busca sola.
