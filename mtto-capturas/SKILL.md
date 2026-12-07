---
name: mtto-capturas
model: sonnet
description: Genera capturas de pantalla reales de formularios Delphi 7 "en funcionamiento" sin instalar ni configurar el sistema. Compila un programa de demostración que carga el DFM real de la punta de la rama, lo llena con datos simulados verosímiles y captura la ventana viva (íconos, glyphs, logotipos y barra de título reales). Sirve para llenar los [CAPTURA: …] del informe de /mtto-docu, para manuales o para mostrar un cambio a soporte. Usar cuando digan "/mtto-capturas", "genera las capturas del TT", "saca la captura del formulario", "llena las capturas del informe" o pidan una imagen de cómo se ve una pantalla Delphi con datos.
argument-hint: "<ruta del repo> [rama|commit] [formularios… | informe.json]"
---

# Capturas de formularios Delphi (/mtto-capturas)

**Versión: 1.0 (06/12/2026)** · Responsable: jefe del departamento de mantenimiento.

Produce una captura PNG por formulario (o por estado de un formulario) que no se distingue de la del ejecutable real,
porque **es** la VCL dibujando el DFM real: solo cambian los datos, que son simulados.

**Carpeta de la skill** (`$CAP`): `$env:USERPROFILE\.claude\skills\mtto-capturas`. Scripts en `$CAP\scripts`.

## Reglas

1. **Solo lectura sobre los repositorios**: el DFM, el PAS y el `.res` se leen con `git show <tip>:<ruta>` (los scripts lo hacen con `-Repo`/`-Tip`). Sin checkout ni ediciones.
2. **La demo no es un módulo del proyecto**: se compila en su carpeta de trabajo, nunca en las rutas del `.dof`, y **no se empaca en `.rar`**. Dilo en la entrega.
3. **Datos inventados pero verosímiles y coherentes** (importe = litros × precio, fechas recientes, folios consecutivos). Sin RFC, nombres de personas, correos ni teléfonos reales; usa nombres genéricos ("CLIENTE MOSTRADOR", "ESTACIÓN DEMO").
4. Se captura lo que entrega la rama: DFM de la **punta de la rama** (`tip`), no de la copia de trabajo, salvo que pidan lo contrario.
5. No modifiques el diseño del formulario para que "se vea mejor": posiciones, tamaños, fuentes y colores quedan como en el DFM.

## Requisitos

- Delphi 7 en `C:\Program Files (x86)\Borland\Delphi7` (o `-Delphi <ruta>`). Si el módulo es de otra versión de Delphi (`.dproj`, propiedades `Explicit*` en el DFM), esta skill no aplica: deja el marcador para pegar a mano.
- Sesión de escritorio abierta (la ventana debe mostrarse) y `powershell.exe` 5.1 (el `Add-Type` con `System.Drawing` falla en PowerShell 7).
- Desde Bash: `powershell.exe -NoProfile -ExecutionPolicy Bypass -File "<script>" <parámetros>`.

## Entrada

- `<ruta del repo>` y la rama o commit (`tip`). Si viene de `/mtto-docu`, usa el `tip` de `%TEMP%\InformesTT\TT#####\resumen.json`.
- Qué capturar: una lista de formularios (unidad o clase, p. ej. `UDISGATEWAY` / `TFDISGATEWAY`) o el `informe.json` de `/mtto-docu`; en ese caso, un paso del `detalle` = una captura (el campo `captura` dice qué debe verse).
- Carpeta de trabajo: `%TEMP%\InformesTT\TT#####\capturas\` si hay TT; si no, el scratchpad de la sesión.

## Paso 1. Ubicar cada formulario

Por cada captura determina:

- el `.dfm` y el `.pas` del formulario (si viene de una opción de menú, busca el caption en `U???MENU.dfm` y sigue al `Create`/`ShowModal` en el `.pas`);
- el `.res` del proyecto principal que lo usa (el `.dpr` que lista la unidad, p. ej. `PDISMENU.res`), para el ícono real de la ventana;
- **el estado que debe mostrarse**: qué pestaña, qué registro, qué campo nuevo lleno, qué mensaje.

Varias capturas del mismo formulario con distinto estado comparten DFM: genera una carpeta por estado (`FDISGATEWAY_1`, `FDISGATEWAY_2`).

## Paso 2. Preparar la demo

```powershell
& "$CAP\scripts\New-DemoFormulario.ps1" -Repo "<repo>" -Tip <tip> -Dfm <ruta\UNIDAD.dfm> -Res <ruta\PROYECTO.res> -Carpeta "<trabajo>\<Forma>"
```

Genera `UDEMO.dfm` (DFM limpio), `UDEMO.pas` (misma clase y campos, con `FormShow` vacío), `DEMO.dpr` y `DEMO.res`.
El script quita los componentes que no son VCL estándar (consultas, tablas, bases de datos, sockets, componentes de terceros), los eventos `On*` y las referencias a otros módulos (`DataSource = DMCONS.DSQ…`), y lista lo que quitó. Revisa esa lista:

- **No visual** (TQuery, TTable, TIBDatabase, sockets, tray icon…): se ignora; sus datos se simulan en `FormShow`.
- **Visual y relevante** (p. ej. un `TwwDBGrid` o `TRxLabel` que se ve en la captura): vuelve a ejecutar con `-Conservar TClase -Usos Unidad` y pasa su biblioteca con `-Rutas` al capturar. Si la biblioteca no está, avisa que ese control no aparecerá.

## Paso 3. Escribir los datos simulados

Lee el `.pas` original (`git show <tip>:<ruta>.pas`) para ver **cómo llena el formulario el sistema** (FormShow, timers, rutinas tipo `Despliega…`) y reprodúcelo en `TForma.FormShow` de `UDEMO.pas` con datos fijos: mismos formatos (`FormatFloat`), mismos `ImageIndex`, colores, captions y textos que asigna el código según cada estado. Puedes agregar campos o métodos auxiliares en la sección `private`. Deja el foco y la pestaña como los deja el sistema (`ActivePage`, `SetFocus`).

Rejillas y controles DB: crea un `TClientDataSet` en memoria con los nombres de campo del DFM (`FieldName` de las columnas o `DataField`):

```pascal
CDS := TClientDataSet.Create(Self);
CDS.FieldDefs.Add('NOMBRE', ftString, 20);
CDS.FieldDefs.Add('PRECIOFISICO', ftFloat);
CDS.CreateDataSet;
CDS.AppendRecord(['MAGNA', 23.49]);
CDS.AppendRecord(['PREMIUM', 25.89]);
CDS.First;
DS := TDataSource.Create(Self);
DS.DataSet := CDS;
DBGrid1.DataSource := DS;
TFloatField(CDS.FieldByName('PRECIOFISICO')).DisplayFormat := '#,0.00';
```

Un diálogo (`MessageDlg`, otra forma modal): ábrelo desde un `TTimer` creado en `FormShow` (intervalo ~300 ms, se desactiva al disparar) y captura con `-Clase TMessageForm` o la clase de esa forma.

## Paso 4. Compilar y capturar

```powershell
& "$CAP\scripts\Capturar-Formulario.ps1" -Carpeta "<trabajo>\<Forma>" -Salida "<trabajo>\<nombre>.png" [-Clase TClase] [-Rutas <bibliotecas>]
```

Compila con dcc32 en la carpeta de la demo, la ejecuta, espera la ventana, la captura con `PrintWindow` recortada al marco visible y cierra el programa. Si no compila, muestra los errores de dcc32: corrige `UDEMO.pas` (no el DFM) y repite.

**Revisa cada PNG** (ábrelo con Read) antes de darlo por bueno: sin controles vacíos que en operación tendrían datos, sin diálogos de excepción, con los datos coherentes y mostrando lo que pide el paso. Hasta 2 correcciones por captura; si sigue mal, repórtalo.

## Paso 5. Entrega

- Ruta completa de cada PNG y de la carpeta de cada demo.
- Componentes visuales que no se pudieron mostrar, si los hubo.
- Recordatorio de que los datos son simulados y que la demo no se empaca (no es un módulo del proyecto).
- **Si viene de `/mtto-docu`**: agrega a cada paso del `informe.json` el campo `"imagen": "<ruta del PNG>"` (deja `captura` como está). `New-InformeDistribuidor.ps1` inserta las imágenes y deja como marcador solo los pasos sin imagen.

## Límites

- Funciona para el estado de cualquier formulario o diálogo con `.dfm`, pestañas de `TPageControl`, menús principales visibles y mensajes con `-Clase`.
- No cubre: menús desplegados, vistas previas de QuickReport/FastReport, formularios con herencia visual (`inherited`), pantallas que no son Delphi 7 (.NET, Tablet, web). Esos pasos quedan como marcador para pegar a mano.

## Solución de problemas

- **"Property X does not exist" al abrir la demo**: el DFM se guardó con otra versión de Delphi o la propiedad es de un componente de terceros; si es de un componente conservado, falta su biblioteca.
- **"Class TXxx not found"**: un componente sin nombre en el DFM no genera campo; agrega `RegisterClass(TXxx)` en la sección `initialization` de `UDEMO.pas`.
- **La ventana sale en blanco**: aumenta `-Espera` (milisegundos antes de capturar).
- **`FindWindow` no encuentra la ventana**: la clase de la ventana es la del formulario (`TFDISGATEWAY`), no el nombre del componente; para diálogos usa `-Clase`.
