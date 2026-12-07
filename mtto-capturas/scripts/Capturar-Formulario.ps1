<#
.SYNOPSIS
  Compila la demo que preparó New-DemoFormulario.ps1, la ejecuta y guarda la captura de la
  ventana viva en PNG (incluye la barra de título de Windows y sus íconos reales).

.DESCRIPTION
  Compila DEMO.dpr con dcc32 en la misma carpeta de la demo (no es un módulo del proyecto:
  no se compila en las rutas del .dof ni se empaca). Ejecuta DEMO.exe, espera la ventana,
  la captura con PrintWindow recortada al marco visible (DWM) y cierra el programa.

.PARAMETER Carpeta
  Carpeta de la demo (UDEMO.pas/.dfm y DEMO.dpr).
.PARAMETER Salida
  Ruta del .png.
.PARAMETER Clase
  Clase de la ventana a capturar. Por omisión, la del formulario del DFM; p. ej. 'TMessageForm'
  para un MessageDlg que la demo abra en FormShow.
.PARAMETER Rutas
  Carpetas de unidades de terceros (-U de dcc32) para las clases que se conservaron.
.PARAMETER Espera
  Milisegundos que se espera tras aparecer la ventana, antes de capturar.
#>
[CmdletBinding()]
param(
  [Parameter(Mandatory)][string]$Carpeta,
  [Parameter(Mandatory)][string]$Salida,
  [string]$Clase,
  [string[]]$Rutas = @(),
  [int]$Espera = 1500,
  [string]$Delphi = "${env:ProgramFiles(x86)}\Borland\Delphi7"
)
$ErrorActionPreference = 'Stop'
$Carpeta = (Resolve-Path $Carpeta).Path
$Salida = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Salida)

if (-not $Clase) {
  $primera = [IO.File]::ReadLines((Join-Path $Carpeta 'UDEMO.dfm')) | Select-Object -First 1
  if ($primera -notmatch '^object \w+: (\w+)') { throw 'No se pudo leer la clase del formulario de UDEMO.dfm.' }
  $Clase = $Matches[1]
}

$dcc = Join-Path $Delphi 'bin\dcc32.exe'
if (-not (Test-Path $dcc)) { throw "No se encontró dcc32: $dcc" }
$exe = Join-Path $Carpeta 'DEMO.exe'
Remove-Item $exe -ErrorAction SilentlyContinue
$opc = @('-Q', '-B', '-N.', '-E.')
if ($Rutas) { $opc += "-U$($Rutas -join ';')" }
Push-Location $Carpeta
try { $compila = & $dcc @opc 'DEMO.dpr' 2>&1 } finally { Pop-Location }
if (-not (Test-Path $exe)) { $compila | Write-Host; throw 'La demo no compiló (errores arriba).' }

Add-Type -ReferencedAssemblies System.Drawing @'
using System; using System.Runtime.InteropServices; using System.Drawing;
public class CapturaVentana {
  [DllImport("user32.dll")] public static extern IntPtr FindWindow(string c, string t);
  [DllImport("user32.dll")] static extern bool PrintWindow(IntPtr h, IntPtr dc, uint f);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
  [DllImport("dwmapi.dll")] static extern int DwmGetWindowAttribute(IntPtr h, int a, out RECT r, int s);
  struct RECT { public int L, T, R, B; }
  public static void Guardar(IntPtr h, string archivo) {
    RECT w, d; GetWindowRect(h, out w);
    if (DwmGetWindowAttribute(h, 9, out d, 16) != 0) d = w;   // 9 = DWMWA_EXTENDED_FRAME_BOUNDS
    using (var b = new Bitmap(w.R - w.L, w.B - w.T)) {
      using (var g = Graphics.FromImage(b)) { var dc = g.GetHdc(); PrintWindow(h, dc, 2); g.ReleaseHdc(dc); }   // 2 = PW_RENDERFULLCONTENT
      using (var c = b.Clone(new Rectangle(d.L - w.L, d.T - w.T, d.R - d.L, d.B - d.T), b.PixelFormat)) c.Save(archivo, System.Drawing.Imaging.ImageFormat.Png);
    }
  }
}
'@
[void][CapturaVentana]::SetProcessDPIAware()
$p = Start-Process $exe -WorkingDirectory $Carpeta -PassThru
try {
  $h = [IntPtr]::Zero
  for ($i = 0; $i -lt 60 -and $h -eq [IntPtr]::Zero; $i++) {
    Start-Sleep -Milliseconds 250
    if ($p.HasExited) { throw "La demo se cerró sola (código $($p.ExitCode)); revise FormShow." }
    $h = [CapturaVentana]::FindWindow($Clase, [NullString]::Value)
  }
  if ($h -eq [IntPtr]::Zero) { throw "No apareció ninguna ventana de clase $Clase." }
  Start-Sleep -Milliseconds $Espera
  [void][CapturaVentana]::SetForegroundWindow($h)
  Start-Sleep -Milliseconds 500
  New-Item -ItemType Directory -Force -Path (Split-Path $Salida -Parent) | Out-Null
  [CapturaVentana]::Guardar($h, $Salida)
  Write-Host "Captura guardada: $($Salida)"
} finally {
  if (-not $p.HasExited) { Stop-Process $p -Force }
}
