# Cotizador Logístico Autónomo

## Nueva versión simplificada

Esta versión ya incluye internamente:

- Matriz de direcciones DIR
- Base de tarifas
- Lista desplegable de clientes

Por lo tanto el usuario solamente debe:

1. Seleccionar cliente
2. Subir planilla de cotización
3. Procesar

## Archivos integrados

Dentro de la carpeta `data/` se almacenan:

- `DIR_master.xlsx`
- `BASE_TARIFAS_2026.xlsx`

## Cómo actualizar clientes o tarifas

Solo debes reemplazar esos archivos dentro de `data/`.

## Reglas incluidas

- RM cobra una sola vez
- Interior cobra adicional una vez
- Consolidación eficiente por capas
- Máximo 25kg físicos
- Peso volumétrico
- Parante madera separado
- Bond/adhesivo separado en rollo
- Altura máxima rollo configurable
- Espesor automático
- Cálculo detallado por bulto


## Actualización: espesor redondeado y rollos tipo tubo

- Todos los bultos normales redondean el espesor final hacia arriba al entero superior.
- Los materiales tipo bond/adhesivo/vinilo/sticker se calculan como rollo/tubo.
- Altura del rollo = medida menor del material a enrollar.
- Si la medida menor supera 180 cm, se limita a 180 cm.
- El diámetro se estima automáticamente según largo, cantidad y espesor.
- Volumétrico del rollo = alto x diámetro x diámetro x factor volumétrico.


## Nueva función: comuna directa desde columna A

Para clientes nuevos no registrados en la matriz DIR:

1. Activar:
   "Tomar comuna directamente desde columna A"

2. La app utilizará automáticamente las comunas escritas en la columna A
   de la planilla de cotización.

Esto permite cotizar clientes nuevos sin actualizar la matriz DIR.


## Nueva función: cotización manual sin planilla

La app ahora permite cotizar sin subir una planilla de campaña.

Datos solicitados:
- Comuna destino
- Alto/largo cm
- Ancho cm
- Espesor cm
- Peso real kg
- Cantidad de bultos

La app calcula:
- Peso volumétrico
- Peso cobrado
- Tipo de destino
- Tarifa base
- Adicional interior si corresponde
- Costo base
- Costo +5%
- Valor final
- Excel de cotización manual


## Actualización: resumen ejecutivo y detalle M²

- Barrido resumido de bultos calculados.
- Medidas generales y peso cobrado.
- Resumen ejecutivo de contenido.
- Cálculo exacto de m2 por material.
- Nueva hoja Excel: RESUMEN_M2.


## Corrección M² para rollos

- Los M² siempre se calculan desde la medida original del material y cantidad.
- El formato rollo/tubo solo afecta la medida del bulto y el peso volumétrico.
- Un mismo material debe entregar los mismos M², esté en rollo o en bulto plano.
- La hoja RESUMEN_M2 incluye total general.


## Actualización: base referencial de materiales

Se incorporó la base:

```text
data/BASE_REFERENCIAL_MATERIALES.xlsx
```

La app ahora calcula el peso real del material con esta prioridad:

1. Peso explícito indicado en la planilla.
2. Gramaje indicado en la planilla.
3. Peso kg/m² desde base referencial.
4. Gramaje g/m² desde base referencial.
5. Si no encuentra dato, deja observación/alerta de material sin peso.

También usa el espesor referencial como respaldo cuando la planilla no indica espesor en mm.

El detalle de materiales indica si el peso fue tomado desde:
- planilla,
- gramaje,
- base referencial,
- o si quedó sin dato.


## Corrección final M² + base referencial

### M²
El cálculo de M² queda fijado exclusivamente por:
- ancho original del material,
- alto original del material,
- cantidad.

El formato del bulto, rollo o tubo ya no puede alterar los M².

### Base referencial
Se robusteció la lectura de:
- Material
- Palabras clave
- Gramaje g/m2
- Peso kg/m2
- Espesor mm

Ahora acepta variaciones de nombres de columna y busca coincidencias por palabras clave normalizadas.


## Corrección definitiva M² invariable

Los M² ahora se guardan como `m2_base_material` al momento de leer cada material, antes de separar en rollo, bulto plano o consolidado.

Esto asegura que:
- el tipo de bulto no modifica los M²,
- el rollo/tubo solo afecta el peso volumétrico,
- el resumen M² y la hoja RESUMEN_M2 usan siempre el material base.


## Corrección rollos incluidos en M² total

Se agregó un control independiente de M² base:

- Cada material se registra en `m2_base_rows` antes de separar por tipo de bulto.
- Bond/adhesivo en rollo queda incluido en el total de M².
- El resumen de M² usa exclusivamente las filas `CONTROL M2 BASE MATERIAL`.
- Esto evita que el total cambie al activar/desactivar la separación de rollos.
- El tipo de bulto solo afecta el cálculo volumétrico, no los M² ni la inclusión del material.

## Actualización: destinos aéreos + rediseño visual

### Destinos aéreos
Costo aéreo = kg a cotizar x valor kg exceso. No se usan tramos.

### Rediseño visual
Paleta azul, verde y amarillo, tarjeta principal dinámica, métricas mejoradas y botones destacados.


## Actualización: normalización de comunas

Se incorporaron dos mejoras para comunas tomadas desde columna A o desde DIR:

1. Normalización:
   - elimina tildes,
   - convierte a mayúsculas,
   - Ñ -> N,
   - limpia puntos, comas, guiones y espacios dobles.

Ejemplos:
- SAN JOAQUÍN -> SAN JOAQUIN
- ÑUÑOA -> NUNOA
- CONCEPCIÓN -> CONCEPCION

2. Búsqueda aproximada:
   Si no encuentra coincidencia exacta, intenta encontrar la comuna más parecida en la base de tarifas.

Esto mejora cotizaciones de clientes nuevos cuando la comuna viene escrita manualmente.

## Actualización visual dashboard

Se ajustó la interfaz para que:
- la información del sistema quede colapsada y menos visible,
- el diseño use tarjetas modernas,
- el sidebar tenga branding e indicadores,
- la paleta sea azul, verde y amarillo,
- la sección cliente y subir campaña queden en cards limpias.

## Actualización: cubicación de camiones

Se agregó cálculo de camiones cerrados:

| Camión | m3 | pallets | valor | servicio |
|---|---:|---:|---:|---|
| S | 5 | 2 | 30.000 | Inser |
| M | 15 | 6 | 90.000 | Externo |
| L | 22 | 9 | 120.000 | Externo |
| XL | 30 | 12 | 150.000 | Externo |

Reglas:
- Carga a granel: agrega 1 peoneta de $30.000.
- Carga paletizada: calcula pallets SHEP 100x120 cm y agrega 1 hora de grúa de $20.000.
- La app recomienda el camión más conveniente según m3, pallets y costo total.


## Actualización: visualización gráfica camión

Se agregó:
- vista superior del camión,
- layout automático de acomodo,
- distribución visual de bultos,
- porcentaje estimado de ocupación,
- mapa gráfico interactivo.

Compatible con:
- carga granel,
- carga paletizada,
- camiones S / M / L / XL.


## Corrección: cubicación de camiones como módulo independiente

El módulo de camiones ya no depende de la cotización por planilla.

Ahora funciona como un cubicador aparte para cargas de un único destino en Santiago:

- Usuario ingresa manualmente tipos de bultos.
- Cantidad por tipo.
- Medidas largo/ancho/alto.
- Peso unitario opcional.
- Selecciona carga granel o paletizada.
- Granel agrega 1 peoneta.
- Paletizada calcula pallets SHEP 100x120 cm y agrega 1 hora de grúa.
- Genera mapa de acomodo y Excel independiente.


## Actualización: optimización de pallets

Para carga paletizada, la app ahora:
- Calcula cuántos bultos caben dentro de un pallet SHEP 120x100 cm.
- Prueba orientaciones de base:
  - largo x ancho,
  - largo x alto,
  - ancho x alto.
- Considera la altura del paquete como posible base, según la regla solicitada.
- Unifica bultos dentro de pallets usando un algoritmo aproximado de acomodo por filas.
- Calcula pallets reales estimados y con eso determina el camión necesario.
- Exporta hojas adicionales:
  - ORIENTACION_PALLET
  - RESUMEN_PALLETS
  - DETALLE_PALLETS


## Corrección: eliminación de visualización física del camión

Se eliminó:
- mapa físico del camión,
- gráficos Plotly,
- visualización de layout físico,
- dependencias gráficas innecesarias.

Se mantiene:
- cubicación independiente para Santiago,
- carga granel con peoneta,
- carga paletizada con optimización de pallets SHEP 120x100,
- cálculo de camión recomendado,
- resumen de pallets,
- detalle de acomodo en tabla,
- descarga Excel.


## Actualización: peoneta y grúa por camión/viaje

Se corrigió la regla de costos adicionales del módulo de camiones:

- Carga granel:
  - peoneta = valor peoneta x cantidad de camiones/viajes.

- Carga paletizada:
  - grúa = valor hora grúa x cantidad de camiones/viajes.

Ejemplo:
- 10 camiones granel = 10 peonetas.
- 10 camiones paletizados = 10 horas de grúa.


## Actualización: PDF disponible en los 3 formatos

La app ahora genera respaldo PDF profesional en:

1. Cotización por planilla.
2. Cotización manual sin planilla.
3. Cubicación/cotización independiente de camiones para Santiago.

Cada PDF incluye resumen ejecutivo, detalle de cálculo y observaciones operacionales.


## Actualización PDF ejecutivo acotado

El PDF de cotización por planilla ahora incluye solo información ejecutiva:

- Resumen general de costos.
- Cantidad de destinos por categoría: RM, Región, Interior y Aéreo.
- Bultos, peso cobrado y gasto por categoría.
- Resumen de M2 por material y total general.

El detalle completo por destino, bulto y material queda en el Excel.


## Corrección categorización PDF

Se corrigió la clasificación de destinos del PDF ejecutivo:

Prioridad de categorización:
1. Aéreo
2. RM
3. Interior
4. Región

La clasificación ahora usa campos logísticos como tipo_destino, tipo y medio,
evitando clasificar erróneamente por textos de comuna u observaciones genéricas.

También se corrigió el conteo de destinos únicos para evitar duplicar destinos
cuando existen varios bultos asociados al mismo código/comuna.


## Nueva interfaz Usuario / Admin

### Usuario
- Ingresa datos de contacto.
- Sube planilla Excel.
- Indica filas y columnas relevantes para cotización.
- Agrega comentarios.
- Envía solicitud a bandeja de espera.

### Admin
- Accede con clave.
- Visualiza solicitudes pendientes.
- Descarga planillas enviadas.
- Revisa instrucciones de columnas y filas.
- Cambia estado de la solicitud.
- Cotiza usando el módulo completo.

Clave admin inicial:

```text
admin123
```

Las solicitudes se guardan localmente en:

```text
solicitudes/
```


## Actualización Usuario/Admin v2

Mejoras:
- Vista Usuario y Admin con el mismo estilo visual.
- Usuario solo ingresa nombre, correo y cliente.
- Cliente se selecciona desde listado de DIR_master.xlsx.
- Se permite cliente nuevo/no registrado.
- Usuario puede enviar 3 tipos de solicitud:
  1. Cotización con planilla.
  2. Cotización individual a 1 destino.
  3. Cubicación de camiones para Santiago.
- Admin ve el tipo de solicitud y sus datos correspondientes.


## Ajuste visual Usuario/Admin v3

- La vista Usuario y Admin ahora comparten la misma base visual:
  - tipografía Inter,
  - tarjetas,
  - hero principal,
  - colores azul/verde/amarillo,
  - botones y paneles homogéneos.
- El panel lateral queda oculto en modo Usuario.
- El panel lateral queda disponible solo en modo Admin.

## Almacenamiento de solicitudes

Actualmente las planillas y solicitudes se guardan en:

```text
solicitudes/
```

Esto está dentro del servidor donde corre Streamlit.

Si compartes el link de la app, otra persona puede abrirlo desde otro dispositivo y cargar planillas.  
El admin podrá verlas en la bandeja, siempre que la app esté corriendo en el mismo entorno.

Importante:
- En Streamlit Cloud este almacenamiento puede perderse si la app se reinicia, se redeploya o se limpia el entorno.
- Para producción se recomienda migrar solicitudes a Google Drive, Supabase, S3 o una base de datos persistente.


## Actualización: procesamiento automático oculto para usuario

Cuando un usuario envía una solicitud:

- La app procesa internamente la cotización.
- El usuario NO ve valores ni resultados.
- El admin ve el resultado al seleccionar la solicitud.
- El admin puede validar, descargar Excel/PDF y cambiar estado.

Estados recomendados:
- Pendiente
- Procesada automáticamente
- En revisión
- Validada
- Cotizada
- Rechazada
- Finalizada

## Actualización: DIR con región + resumen regional admin
- Se reemplazó DIR_master.xlsx por la base definitiva con columna región.
- En Admin se muestra resumen por región para cotizaciones de planilla procesadas:
  destinos, kg, m², costo total, $/kg y $/m².
- En Usuario se fuerza ocultamiento total del sidebar y se mantiene la línea visual del Admin.


## Corrección DIR: cliente y ruta de despacho

Se corrigieron dos puntos:

1. Listado de clientes:
   - Mantiene el nombre real del cliente.
   - No usa Ruta de despacho como nombre de cliente.
   - Excluye columnas logísticas para evitar confusión.

2. Resumen Admin:
   - Usa el campo **Ruta de despacho** como agrupador.
   - Ya no usa Región para el resumen de despacho.
   - El resumen muestra:
     - Ruta de despacho
     - Destinos
     - Kg despachados
     - M2 despachados
     - Costo total
     - $/kg promedio
     - $/m2 promedio

Columnas detectadas en la nueva DIR:
['CodCliente', 'Nombre del cliente', 'Codigo', 'Comuna', 'RutaDespacho']


## Actualización correlativo por cliente

Cada solicitud ahora genera automáticamente un nombre de cotización:

```text
CLIENTE_00001
CLIENTE_00002
CLIENTE_00003
```

Características:
- correlativo independiente por cliente,
- automático,
- visible para Admin y Usuario,
- usado también en nombres de descarga Excel/PDF.


## Corrección cliente/RUT + correlativo

Correcciones aplicadas:
- Se agregó `import re` para resolver el NameError del correlativo.
- El nombre de cotización usa solo el nombre del cliente, no el RUT ni la ruta.
- El desplegable de cliente usa estrictamente `Nombre cliente | RUT`.
- Se excluyen columnas logísticas como:
  - Ruta de despacho
  - Región
  - Comuna
  - Dirección
  - Código/local

Columnas detectadas en DIR:
['CodCliente', 'Nombre del cliente', 'Codigo', 'Comuna', 'RutaDespacho']


## Corrección final cliente / ruta despacho

Se aplicó la lógica solicitada:

1. Desplegable de cliente:
   - Formato obligatorio: `RUT | NOMBRE`.
   - Columnas usadas desde DIR: `RUT` y `NOMBRE`.
   - No usa `REGION`, `COMUNA`, `CODIGO` ni ruta como nombre de cliente.

2. Resumen Admin por ruta/región despacho:
   - Usa `REGION` de la DIR definitiva como ruta/región de despacho.
   - Relaciona por `CODIGO` y como respaldo por `COMUNA`.
   - Calcula:
     - Destinos
     - Kg despachados
     - M2 despachados
     - Costo total
     - $/kg promedio
     - $/m2 promedio

Columnas detectadas en la nueva DIR:
['RUT', 'NOMBRE', 'CODIGO', 'COMUNA', 'REGION']


## FIX correlativo cliente

Se agregó la función faltante `generar_nombre_cotizacion`.

- Selector cliente: `RUT | NOMBRE`.
- Correlativo usa solo `NOMBRE`.
- No usa ruta, región ni comuna.
- Se asegura `import re`.


## Corrección Admin selección + M2 por ruta

Cambios:
- El selector Admin ahora muestra `nombre_cotizacion | estado | tipo`.
- El ID interno queda oculto.
- El resumen por ruta de despacho vuelve a calcular M2 usando el detalle completo.
- El promedio $/m2 se calcula como `Costo total / M2 despachados`.
- Se guarda el detail_df completo para no perder M2 en solicitudes grandes.


## Actualización: aprobar y enviar cotización por correo

En la vista Admin se agregó la función:

```text
Aprobar valor cotizado y enviar PDF al cliente
```

Funcionamiento:
- Usa el correo registrado por el usuario al cargar la solicitud.
- Adjunta el PDF de respaldo calculado.
- Envía un correo formal al solicitante.
- Cambia el estado de la solicitud a `Enviada al cliente`.

### Configuración SMTP requerida

En Streamlit Cloud debes agregar Secrets:

```toml
[smtp]
host = "smtp.gmail.com"
port = 587
user = "correo@empresa.cl"
password = "clave_app_o_password_smtp"
sender_name = "Cotizador Logístico"
sender_email = "correo@empresa.cl"
```

También se incluye archivo de ejemplo:

```text
.streamlit/secrets.toml.example
```


## Actualización: PDF para los 3 tipos de solicitud

Ahora todas las solicitudes procesadas generan PDF adjunto:

1. Cotización con planilla.
2. Cotización individual a 1 destino.
3. Cubicación / cotización de camiones.

El botón Admin `Aprobar valor cotizado y enviar PDF al cliente` queda habilitado para los tres formatos siempre que exista PDF generado.


## Actualización: valor aprobado por Admin

En la vista Admin se agregó sección de validación:

- Muestra valor automático calculado.
- Permite ingresar valor final aprobado manualmente.
- Permite registrar observación del ajuste.
- Guarda el valor aprobado en la solicitud.
- El correo al cliente incluye el valor final aprobado si existe.

Esto permite corregir o ajustar cotizaciones antes de enviarlas.


## Actualización: PDF con valor aprobado por Admin

Cuando Admin guarda un valor aprobado distinto al automático:

- El PDF de envío se regenera antes de mandar el correo.
- El valor final oficial del PDF pasa a ser el valor aprobado por Admin.
- Se recalculan:
  - Costo base equivalente.
  - Costo +5% equivalente.
  - Valor final aprobado.
- En resumen por ruta, si aplica, se redistribuye el valor aprobado proporcionalmente al costo original para recalcular:
  - Costo total por ruta.
  - $/kg promedio.
  - $/m2 promedio.

El cliente siempre recibe el PDF con el valor aprobado, no el automático original.


## Corrección: recalculo PDF con valor Admin

El valor ingresado por Admin ahora se interpreta como **valor base aprobado**.

Cuando existe ajuste Admin, el PDF ya no muestra los valores automáticos originales.

Se recalcula así:

```text
Costo base aprobado Admin = valor ingresado por Admin
Costo +5% recalculado = costo base aprobado x 1.05
Valor final con margen 25% = costo +5% / 0.75
```

El PDF enviado al cliente muestra solo estos valores recalculados.


## Actualización: orden de despacho / producción

Se agregó en la vista Admin el botón:

```text
Generar orden de despacho
```

El PDF generado incluye:
- Cotización / correlativo.
- Cliente.
- Solicitante.
- Tipo de solicitud.
- Estado.
- Valor final aprobado si existe.
- Resumen técnico no comercial.
- Resumen por ruta de despacho.
- Resumen operativo de bultos.
- Resumen de M2 materiales.
- Observaciones operativas.

El archivo queda guardado en la carpeta de resultados de la solicitud.


## Órdenes de producción por material
Genera una OP independiente por cada material detectado, con OP aleatoria de 5 dígitos, cliente, cantidad, medidas y m2.


## Órdenes de producción desde estructura 3 filas

La app ahora genera OP usando esta estructura:

- Fila 1: Área / proceso.
- Fila 2: Material / producto.
- Fila 3: Detalle técnico con medidas.
- Fila 4 en adelante: cantidades.

Por cada columna/material se genera una orden independiente con:
- OP aleatoria de 5 dígitos.
- Cliente.
- Área/proceso.
- Material/producto.
- Detalle técnico.
- Cantidad total.
- Medidas.
- M2 total.

Se genera ZIP con OP individuales y PDF combinado.
