# 🧾 Facturador semiautomático — Psicología Sanitaria

Un facturador **alojado 100% en tu Google Workspace** (Google Sheets + Apps Script +
Drive). Tus datos y los de tus pacientes **nunca salen de tu entorno de Google**, por
lo que mantienes el control y el cumplimiento del RGPD.

## ¿Qué hace?

- Guarda **tus datos de emisor** como una plantilla fija y editable (pestaña *Mis Datos*).
- Guarda la **ficha de cada paciente/cliente** para no reescribirla cada vez (pestaña *Clientes*).
- Lleva un **registro correlativo** de todas las facturas (pestaña *Facturas*).
- Genera un **PDF azul índigo / blanco** por cada factura y lo guarda en la carpeta
  `Facturas PDF` de tu Drive.
- Cumple con los requisitos legales de una factura de **psicología sanitaria** en España
  (ver más abajo).

---

## Instalación (unos 5 minutos)

1. Entra en [Google Drive](https://drive.google.com) con tu cuenta de Workspace.
2. Crea una **Hoja de cálculo de Google** nueva y ponle nombre, p. ej. *"Facturación Fersaras"*.
3. En el menú de la hoja: **Extensiones → Apps Script**. Se abre el editor.
4. Copia el contenido de cada archivo de esta carpeta en el editor:
   - Borra lo que haya en `Código.gs` y pega el contenido de **`Codigo.gs`**.
   - Pulsa **➕ → HTML**, nómbralo exactamente **`FormularioFactura`** y pega el contenido de **`FormularioFactura.html`**.
   - Pulsa **➕ → HTML**, nómbralo exactamente **`FormularioCliente`** y pega el contenido de **`FormularioCliente.html`**.
   - *(Opcional pero recomendado)* En ⚙️ *Configuración del proyecto* marca "Mostrar el archivo de manifiesto `appsscript.json`" y pega el contenido de **`appsscript.json`**.
5. Pulsa **Guardar** (💾).
6. Vuelve a la hoja de cálculo y **recárgala** (F5). Aparecerá un menú nuevo: **🧾 Facturador**.
7. Menú **🧾 Facturador → ⚙️ Configuración inicial**. La primera vez Google te pedirá
   **autorizar los permisos** (para leer la hoja y crear PDFs en tu Drive): acepta con tu cuenta.
8. Se crean las 3 pestañas. Ve a **Mis Datos** y **rellena tus datos reales** en la
   columna *Valor*.

> Los nombres de los archivos HTML **deben ser exactos** (`FormularioFactura` y
> `FormularioCliente`), sin `.html`, o el menú dará error.

---

## Uso diario

### Crear un cliente/paciente
**🧾 Facturador → 👤 Nuevo / editar cliente** → rellena y guarda. Se reutiliza en cada factura.

### Emitir una factura
**🧾 Facturador → ➕ Nueva factura**:
1. Elige el cliente.
2. Añade uno o varios conceptos (p. ej. "Sesión de psicología individual").
3. Ajusta IVA por línea (por defecto **Exento**) e IRPF si procede.
4. **Generar factura (PDF)**.

Se asigna el número correlativo automáticamente, se registra en la pestaña *Facturas* y
se guarda el PDF en `Facturas PDF`. Obtienes el enlace al PDF al instante.

---

## La plantilla (pestaña *Mis Datos*)

Edita **solo la columna "Valor"**. Campos:

| Clave | Qué es |
|---|---|
| `nombre` | Tu nombre y apellidos o razón social |
| `nif` | Tu NIF/DNI |
| `direccion`, `cp`, `ciudad`, `provincia` | Domicilio fiscal |
| `num_colegiado` | Nº de colegiado/a (recomendado en sanitaria) |
| `email`, `telefono` | Contacto |
| `iban` | Para el cobro por transferencia |
| `serie` | Prefijo del número de factura (por defecto el año) |
| `irpf_default` | Retención IRPF por defecto (0 = sin retención) |
| `metodo_pago` | Forma de pago por defecto |
| `texto_exencion` | Mención legal de exención de IVA |
| `aviso_rgpd` | Cláusula de protección de datos que sale en la factura |
| `color` | Color de marca en HEX (por defecto índigo `#4F46E5`) |
| `logo_url` | (Opcional) URL pública de tu logo |

Cambiar cualquier valor afecta **solo a las facturas futuras**; las ya emitidas
quedan congeladas en su PDF.

---

## Cumplimiento legal (factura de psicología sanitaria en España)

La factura incluye todos los elementos obligatorios del **Reglamento de facturación
(RD 1619/2012)**:

- **Número y serie** correlativos.
- **Fecha de expedición**.
- **Datos del emisor**: nombre/razón social, NIF y domicilio fiscal (y nº de colegiado/a).
- **Datos del destinatario**: nombre, NIF y domicilio.
- **Descripción** del servicio prestado.
- **Base imponible**.
- **Tipo de IVA e importe**, o la **mención de exención**.
- **Total**.

**IVA — exención sanitaria.** Los servicios de asistencia sanitaria a personas físicas
prestados por profesionales sanitarios (la psicología general sanitaria lo es) están
**exentos de IVA** en virtud del **art. 20.Uno.3º de la Ley 37/1992 del IVA**. Por eso el
facturador pone el IVA como *Exento* por defecto e imprime la mención legal. Para
servicios **no sanitarios** (talleres, formación, coaching, ebooks…) puedes marcar el IVA
que corresponda (normalmente 21%) en cada línea.

**IRPF — retención.** Si facturas a **particulares/pacientes**, **no** se aplica retención
de IRPF (déjalo en 0). Solo se practica retención cuando facturas a **empresas o
profesionales**; en ese caso pon el porcentaje que te corresponda (habitualmente 15%,
o 7% durante el año de inicio de actividad y los dos siguientes). Consulta tu caso con
tu asesoría.

> ⚠️ Este software cubre los requisitos formales de la factura, pero **no sustituye el
> asesoramiento fiscal**. Confirma con tu asesoría tu situación concreta (recargo de
> equivalencia, alta censal, epígrafe IAE, etc.).

---

## Notas técnicas

- El PDF se genera con `Utilities.newBlob(...).getAs('application/pdf')`, que interpreta
  CSS básico (tablas, colores, fuentes). Por eso el diseño usa estilos en línea sencillos.
- La numeración correlativa se calcula leyendo el mayor número existente de la serie
  activa en la pestaña *Facturas*. No borres filas de esa pestaña para no romper el
  correlativo.
- Copia de seguridad: al estar todo en tu Drive, se respalda con tu Workspace. Puedes
  además duplicar la hoja periódicamente.
