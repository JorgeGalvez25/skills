<#
.SYNOPSIS
  Prepara un proyecto Delphi de demostración que carga el DFM real de un formulario, para
  capturarlo funcionando con datos simulados.

.DESCRIPTION
  Copia el DFM (de la punta de una rama con -Repo/-Tip, o de un archivo) y le quita lo que
  impide abrirlo fuera del sistema: componentes que no son VCL estándar (consultas, bases de
  datos, sockets, componentes de terceros), eventos On*, referencias a otros módulos
  (DataSource = DMCONS.DSQ...) y referencias a los componentes quitados. Posiciones, fuentes,
  colores, imágenes e ImageList quedan intactos.
  Genera en -Carpeta: UDEMO.dfm, UDEMO.pas (clase con los mismos campos y un FormShow vacío
  donde van los datos simulados), DEMO.dpr y DEMO.res (si se indica -Res, para el ícono real).
  No modifica el repositorio.

.PARAMETER Dfm
  Ruta del .dfm. Con -Tip es relativa a la raíz de -Repo.
.PARAMETER Res
  .res del proyecto principal (P???MENU.res) para que la ventana lleve el ícono real. Con -Tip, relativa a -Repo.
.PARAMETER Conservar
  Clases no estándar que se deben conservar (su biblioteca se pasa después con -Rutas al capturar).
.PARAMETER Usos
  Unidades adicionales para el uses de UDEMO.pas (las de las clases de -Conservar).
#>
[CmdletBinding()]
param(
  [Parameter(Mandatory)][string]$Dfm,
  [Parameter(Mandatory)][string]$Carpeta,
  [string]$Repo,
  [string]$Tip,
  [string]$Res,
  [string[]]$Conservar = @(),
  [string[]]$Usos = @(),
  [string]$Delphi = "${env:ProgramFiles(x86)}\Borland\Delphi7"
)
$ErrorActionPreference = 'Stop'
$enc = [Text.Encoding]::GetEncoding(1252)   # Las fuentes Delphi 7 están en Windows-1252.

# VCL estándar de Delphi 7 (unidades incluidas en el uses de UDEMO.pas).
$estandar = @'
TPanel TLabel TEdit TMemo TButton TBitBtn TSpeedButton TCheckBox TRadioButton TRadioGroup TGroupBox
TListBox TComboBox TScrollBar TStaticText TImage TShape TBevel TSplitter TScrollBox TPaintBox
TPageControl TTabSheet TTabControl TListView TTreeView TStatusBar TToolBar TToolButton TCoolBar
TControlBar TProgressBar TTrackBar TUpDown TDateTimePicker TMonthCalendar TRichEdit THeaderControl
TAnimate THotKey TStringGrid TDrawGrid TMaskEdit TCheckListBox TLabeledEdit TColorBox TValueListEditor
TNotebook TPage THeader TTabSet TSpinEdit TSpinButton TImageList TMainMenu TPopupMenu TMenuItem TTimer
TActionList TAction TApplicationEvents TOpenDialog TSaveDialog TFontDialog TColorDialog TPrintDialog
TFindDialog TDataSource TDBGrid TDBEdit TDBText TDBMemo TDBComboBox TDBLookupComboBox TDBCheckBox
TDBNavigator TDBRadioGroup TDBListBox TDBImage TDBRichEdit TDBLookupListBox
'@ -split '\s+' | Where-Object { $_ }
$permitidas = @($estandar + $Conservar | ForEach-Object { $_.ToUpper() })

New-Item -ItemType Directory -Force -Path $Carpeta | Out-Null
$Carpeta = (Resolve-Path $Carpeta).Path

function Get-ArchivoGit([string]$Ruta, [string]$Destino) {
  # Se lee el flujo binario de git show para no alterar bytes (DFM en 1252, .res binario).
  $psi = New-Object Diagnostics.ProcessStartInfo 'git', ('-C "{0}" show "{1}:{2}"' -f $Repo, $Tip, ($Ruta -replace '\\', '/'))
  $psi.UseShellExecute = $false; $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true
  $p = [Diagnostics.Process]::Start($psi)
  $fs = [IO.File]::Create($Destino); $p.StandardOutput.BaseStream.CopyTo($fs); $fs.Close()
  $err = $p.StandardError.ReadToEnd(); $p.WaitForExit()
  if ($p.ExitCode -ne 0) { throw "git show ${Tip}:$Ruta falló: $err" }
}

function Copy-Origen([string]$Ruta, [string]$Destino) {
  if ($Tip) { Get-ArchivoGit $Ruta $Destino } else { Copy-Item -LiteralPath $Ruta -Destination $Destino -Force }
}

$orig = Join-Path $Carpeta 'original.dfm'
Copy-Origen $Dfm $orig
if ([IO.File]::ReadAllBytes($orig)[0] -eq 0xFF) {
  # DFM binario: se pasa a texto con la utilería de Delphi.
  & (Join-Path $Delphi 'bin\convert.exe') -i -t $orig | Out-Null
}
$lineas = $enc.GetString([IO.File]::ReadAllBytes($orig)) -split "`r?`n"

$reObj = '^(\s*)(object|inherited|inline) (\w+): (\w+)'
if ($lineas[0] -notmatch $reObj) { throw "No parece un DFM de texto: $Dfm" }
if ($Matches[2] -ne 'object') { throw "El formulario usa herencia visual ($($Matches[2])); no se puede abrir sin su ancestro." }
$forma = $Matches[3]; $clase = $Matches[4]

# Paso 1: componentes que se quitan (con sus hijos).
$quitados = New-Object System.Collections.Generic.List[string]
$resumen = New-Object System.Collections.Generic.List[string]
$salto = $null
for ($i = 1; $i -lt $lineas.Count; $i++) {
  $l = $lineas[$i]
  if ($null -ne $salto) {
    if ($l -match $reObj) { $quitados.Add($Matches[3]) }
    if ($l -eq "${salto}end") { $salto = $null }
    continue
  }
  if ($l -match $reObj -and $permitidas -notcontains $Matches[4].ToUpper()) {
    $salto = $Matches[1]; $quitados.Add($Matches[3]); $resumen.Add("$($Matches[3]): $($Matches[4])")
  }
}

# Paso 2: DFM limpio y lista de campos.
$salida = New-Object System.Collections.Generic.List[string]
$campos = New-Object System.Collections.Generic.List[string]
$salto = $null
for ($i = 0; $i -lt $lineas.Count; $i++) {
  $l = $lineas[$i]
  if ($null -ne $salto) { if ($l -eq "${salto}end") { $salto = $null }; continue }
  if ($i -gt 0 -and $l -match $reObj) {
    if ($quitados -contains $Matches[3]) { $salto = $Matches[1]; continue }
    $campos.Add("    $($Matches[3]): $($Matches[4]);")
  }
  if ($l -match '^\s+On\w+ = ') { continue }
  if ($l -match '^\s+[\w.]+ = (\w+)(\.\w+)?\s*$') {
    # Referencia a otro módulo (Unidad.Componente) o a un componente quitado.
    if ($Matches[2] -or $quitados -contains $Matches[1]) { continue }
  }
  if ($l -match '^\s+FormStyle = fsMDIChild\s*$') { $l = $l -replace 'fsMDIChild', 'fsNormal' }
  $salida.Add($l)
}
[IO.File]::WriteAllBytes((Join-Path $Carpeta 'UDEMO.dfm'), $enc.GetBytes(($salida -join "`r`n")))
Remove-Item $orig

$uses = @('Windows', 'Messages', 'SysUtils', 'Variants', 'Classes', 'Graphics', 'Controls', 'Forms', 'Dialogs',
  'StdCtrls', 'Buttons', 'ComCtrls', 'ExtCtrls', 'Menus', 'ImgList', 'Grids', 'ValEdit', 'Mask', 'CheckLst',
  'Spin', 'Tabs', 'ActnList', 'AppEvnts', 'Db', 'DBClient', 'MidasLib', 'DBGrids', 'DBCtrls', 'jpeg') + $Usos

$pas = @"
unit UDEMO;

interface

uses
  $($uses -join ', ');

type
  $clase = class(TForm)
$($campos -join "`r`n")
    procedure FormShow(Sender: TObject);
  private
  end;

var
  ${forma}: $clase;

implementation

{`$R *.dfm}

procedure $clase.FormShow(Sender: TObject);
begin
  // DATOS SIMULADOS
end;

end.
"@
[IO.File]::WriteAllBytes((Join-Path $Carpeta 'UDEMO.pas'), $enc.GetBytes(($pas -replace "`r?`n", "`r`n")))

$dpr = @"
program DEMO;

uses
  Forms,
  UDEMO in 'UDEMO.pas' {$forma};

$(if ($Res) { '{$R *.res}' })

begin
  Application.Initialize;
  Application.CreateForm($clase, $forma);
  $forma.OnShow := $forma.FormShow;
  Application.Run;
end.
"@
[IO.File]::WriteAllBytes((Join-Path $Carpeta 'DEMO.dpr'), $enc.GetBytes(($dpr -replace "`r?`n", "`r`n")))

if ($Res) { Copy-Origen $Res (Join-Path $Carpeta 'DEMO.res') }

Write-Host "Demo preparada en $Carpeta (clase $clase, $($campos.Count) componentes)."
if ($resumen.Count) {
  Write-Host 'Componentes quitados (no son VCL estándar; los visuales que importen se conservan con -Conservar/-Usos o se simulan):'
  $resumen | ForEach-Object { Write-Host "  - $_" }
}
Write-Host 'Siguiente: escribir los datos simulados en FormShow de UDEMO.pas y ejecutar Capturar-Formulario.ps1.'
