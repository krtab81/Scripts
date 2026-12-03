param(
    [Parameter(Mandatory=$true)]
    [string]$Origen,

    [Parameter(Mandatory=$true)]
    [string]$Destino,

    # Version de hardware VMware a la que se convierte la VM.
    # vmx-19 = Workstation 16+/ESXi 7.0 ; vmx-17 = Workstation 15.5 ; vmx-14 = Workstation 14
    [ValidatePattern('^vmx-\d+$')]
    [string]$HardwareVersion = "vmx-19",

    # Tipo de SO de VMware (guestos). Si se omite, se deduce del tipo de SO de VirtualBox.
    # Ejemplos: windows9-64 (Win10), windows11-64, ubuntu-64, otherlinux-64
    [string]$GuestOS,

    [switch]$KeepOVA
)

$ErrorActionPreference = "Stop"

# ==========================================================
# CONFIGURACION
# ==========================================================

$VBoxManage = "C:\Program Files\Oracle\VirtualBox\VBoxManage.exe"
$OVFTool    = "C:\Program Files\VMware\VMware OVF Tool\ovftool.exe"

# ==========================================================
# FUNCIONES
# ==========================================================

function Write-Log {
    param([string]$Message)

    $Line = "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') - $Message"
    Write-Host $Line
    Add-Content -Path $script:LogFile -Value $Line
}

function Invoke-External {
    param(
        [string]$Executable,
        [string[]]$Arguments
    )

    $PreviousPreference = $ErrorActionPreference
    try {
        $ErrorActionPreference = "Continue"
        $Output   = @(& $Executable @Arguments 2>&1)
        $ExitCode = $LASTEXITCODE
    }
    finally {
        $ErrorActionPreference = $PreviousPreference
    }

    if ($ExitCode -ne 0) {
        $Details = ($Output | Out-String)
        throw "Error ejecutando $Executable (codigo $ExitCode): $Details"
    }

    return $Output
}

function Get-VmwareGuestOS {
    param([string]$VBoxOSType)

    switch -Regex ($VBoxOSType) {
        '^Windows11'          { return "windows11-64" }
        '^Windows10_64'       { return "windows9-64" }
        '^Windows10$'         { return "windows9" }
        '^Windows81_64|^Windows8_64' { return "windows8-64" }
        '^Windows8'           { return "windows8" }
        '^Windows7_64'        { return "windows7-64" }
        '^Windows7'           { return "windows7" }
        '^WindowsXP'          { return "winxppro" }
        '^Windows2022'        { return "windows2019srvnext-64" }
        '^Windows2019'        { return "windows2019srv-64" }
        '^Windows2016'        { return "windows9srv-64" }
        '^Ubuntu_64'          { return "ubuntu-64" }
        '^Ubuntu$'            { return "ubuntu" }
        '^Debian_64'          { return "debian10-64" }
        '^Fedora_64'          { return "fedora-64" }
        '^RedHat_64|^Oracle_64' { return "rhel7-64" }
        '^(Linux|ArchLinux|OpenSUSE|Gentoo).*_64$' { return "otherlinux-64" }
        '^Linux'              { return "other26xlinux" }
        '_64$'                { return "other-64" }
        default               { return "other" }
    }
}

function Set-VmxValue {
    param(
        [string[]]$Lines,
        [string]$Key,
        [string]$Value
    )

    $Pattern = '^\s*' + [regex]::Escape($Key) + '\s*='
    $NewLine = "$Key = `"$Value`""
    $Found   = $false

    $Out = foreach ($l in $Lines) {
        if ($l -match $Pattern) { $Found = $true; $NewLine } else { $l }
    }
    $Out = @($Out)
    if (!$Found) { $Out += $NewLine }

    return ,$Out
}

# ==========================================================
# COMPROBACIONES INICIALES
# ==========================================================

if (!(Test-Path $VBoxManage)) { throw "No se encuentra VBoxManage.exe: $VBoxManage" }
if (!(Test-Path $OVFTool))    { throw "No se encuentra OVF Tool: $OVFTool" }
if (!(Get-Command tar.exe -ErrorAction SilentlyContinue)) {
    throw "No se encuentra tar.exe (incluido en Windows 10/11)."
}
if (!(Test-Path $Origen -PathType Container)) {
    throw "La carpeta de origen no existe: $Origen"
}

$Origen = (Resolve-Path $Origen).Path

New-Item -ItemType Directory -Force -Path $Destino | Out-Null
$Destino = (Resolve-Path $Destino).Path

$VboxFiles = @(Get-ChildItem -Path $Origen -Filter "*.vbox" -File)
if ($VboxFiles.Count -ne 1) {
    throw "Debe existir exactamente un archivo .vbox en la carpeta de origen. Encontrados: $($VboxFiles.Count)"
}
$VboxFile = $VboxFiles[0]

[xml]$Config = Get-Content -LiteralPath $VboxFile.FullName -Raw
$MachineNode = $Config.SelectSingleNode("//*[local-name()='Machine']")
if ($null -eq $MachineNode) {
    throw "No se encuentra Machine. Revisa la estructura XML del archivo VBOX."
}

$UUID       = $MachineNode.GetAttribute("uuid").Trim("{}")
$VMName     = $MachineNode.GetAttribute("name")
$VBoxOSType = $MachineNode.GetAttribute("OSType")

if ([string]::IsNullOrWhiteSpace($UUID)) {
    throw "No se ha podido obtener el UUID de la maquina."
}
if ([string]::IsNullOrWhiteSpace($VMName)) {
    $VMName = $VboxFile.BaseName
}

Write-Host "Maquina detectada: $VMName"
Write-Host "UUID: $UUID"

$SafeName = $VMName -replace '[\\/:*?"<>|]', '_'

$FinalFolder = Join-Path $Destino $SafeName
if (Test-Path $FinalFolder) {
    throw "La carpeta destino ya existe. No se sobrescribira: $FinalFolder"
}

# Estructura temporal:  Stage\work (OVA + OVF extraido)   Stage\out (salida de ovftool)
$StageFolder = Join-Path $Destino (".migration_" + [guid]::NewGuid().ToString("N"))
$WorkFolder  = Join-Path $StageFolder "work"
$OutFolder   = Join-Path $StageFolder "out"
New-Item -ItemType Directory -Path $WorkFolder, $OutFolder -Force | Out-Null

$script:LogFile = Join-Path $StageFolder "conversion.log"

# ==========================================================
# PROCESO
# ==========================================================

try {

    Write-Log "INICIO DE CONVERSION"
    Write-Log "Maquina: $VMName"
    Write-Log "Origen: $Origen"
    Write-Log "Destino: $FinalFolder"
    Write-Log "UUID: $UUID"
    Write-Log "Hardware VMware objetivo: $HardwareVersion"

    # --- Registro y estado ---------------------------------
    $RegisteredVMs = @(Invoke-External $VBoxManage @("list", "vms"))

    $Registered = $false
    foreach ($Entry in $RegisteredVMs) {
        if ($Entry -match '\{(?<id>[0-9a-fA-F-]+)\}' -and $Matches.id -eq $UUID) {
            $Registered = $true
            break
        }
    }
    if (!$Registered) {
        throw "La maquina no esta registrada en VirtualBox. Registrala antes de continuar."
    }

    $Info = @(Invoke-External $VBoxManage @("showvminfo", $UUID, "--machinereadable"))

    $StateLine = $Info | Where-Object { $_ -match '^VMState=' } | Select-Object -First 1
    if ($StateLine -notmatch '^VMState="([^"]+)"$') {
        throw "No se pudo determinar el estado de la maquina."
    }
    if ($Matches[1] -ne "poweroff") {
        throw "La maquina debe estar completamente apagada. Estado actual: $($Matches[1])"
    }
    Write-Log "Estado comprobado: apagada."

    # Datos de hardware relevantes para diagnostico y ajustes posteriores
    $Firmware = ($Info | Where-Object { $_ -match '^firmware=' } | Select-Object -First 1)
    $IsEFI = ($Firmware -match 'EFI')
    Write-Log "Firmware: $(if ($IsEFI) { 'EFI' } else { 'BIOS' })"

    $Info | Where-Object { $_ -match '^(nic\d+|storagecontrollername\d+|storagecontrollertype\d+|ostype)=' -and $_ -notmatch '="none"' } |
        ForEach-Object { Write-Log "  VBox: $_" }

    # --- 1) Exportar a OVA ---------------------------------
    $OVA = Join-Path $WorkFolder "$SafeName.ova"
    Write-Log "Exportando VirtualBox a OVA..."
    Invoke-External $VBoxManage @("export", $UUID, "--output=$OVA") | Out-Null

    if (!(Test-Path $OVA) -or (Get-Item $OVA).Length -eq 0) {
        throw "El archivo OVA no se ha generado correctamente."
    }
    Write-Log "Exportacion OVA completada."

    # --- 2) Extraer OVA y adaptar el hardware en el OVF ----
    # Causa habitual del fallo: VirtualBox escribe <VirtualSystemType>virtualbox-2.2</...>
    # y ovftool no conoce esa "familia de hardware".
    $ExtractFolder = Join-Path $WorkFolder "ovf"
    New-Item -ItemType Directory -Path $ExtractFolder | Out-Null

    Invoke-External "tar.exe" @("-xf", $OVA, "-C", $ExtractFolder) | Out-Null

    $OVFFile = @(Get-ChildItem -Path $ExtractFolder -Filter "*.ovf" -File) | Select-Object -First 1
    if ($null -eq $OVFFile) { throw "El OVA no contiene ningun archivo .ovf." }

    $Utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    $OvfText   = [System.IO.File]::ReadAllText($OVFFile.FullName)

    # Diagnostico de dispositivos que VMware no soporta bien
    if ($OvfText -match '(?i)virtio')  { Write-Log "AVISO: la VM usa adaptador/controlador virtio; VMware no lo soporta. Cambialo en VirtualBox (Intel PRO/1000 y SATA/LSI Logic)." }
    if ($OvfText -match '(?i)nvme')    { Write-Log "AVISO: la VM usa controlador NVMe; puede fallar o requerir ajuste manual." }

    $Original = [regex]::Match($OvfText, '(?<=VirtualSystemType>)[^<]+').Value
    Write-Log "VirtualSystemType original: $Original"

    $OvfText = [regex]::Replace($OvfText, '(?<=VirtualSystemType>)[^<]+', $HardwareVersion)
    [System.IO.File]::WriteAllText($OVFFile.FullName, $OvfText, $Utf8NoBom)

    # El manifiesto ya no coincide con el OVF modificado
    Get-ChildItem -Path $ExtractFolder -Filter "*.mf" -File | Remove-Item -Force
    Write-Log "OVF adaptado a $HardwareVersion (manifiesto eliminado)."

    # --- 3) Convertir con ovftool --------------------------
    $VMXTarget = Join-Path $OutFolder "$SafeName.vmx"
    $Common    = @("--acceptAllEulas", "--overwrite")

    Write-Log "Convirtiendo OVF a formato VMware..."

    try {
        Invoke-External $OVFTool ($Common + @($OVFFile.FullName, $VMXTarget)) | Out-Null
    }
    catch {
        Write-Log "Conversion normal fallida. Motivo:"
        ($_.Exception.Message -split "`r?`n") | Where-Object { $_.Trim() } | ForEach-Object { Write-Log "    $_" }
        Write-Log "Reintentando en modo --lax."

        Get-ChildItem -Path $OutFolder -Force | Remove-Item -Recurse -Force

        Invoke-External $OVFTool ($Common + @("--lax", $OVFFile.FullName, $VMXTarget)) | Out-Null
    }

    # ovftool puede crear una subcarpeta con el nombre de la VM: buscar el VMX recursivamente
    $VMXFile = Get-ChildItem -Path $OutFolder -Filter "*.vmx" -File -Recurse | Select-Object -First 1
    if ($null -eq $VMXFile) { throw "OVF Tool no ha generado el archivo VMX." }

    $VMDKFiles = @(Get-ChildItem -Path $VMXFile.DirectoryName -Filter "*.vmdk" -File)
    if ($VMDKFiles.Count -eq 0) { throw "No se han encontrado discos VMDK." }

    Write-Log "VMX encontrado: $($VMXFile.Name)"
    Write-Log "Discos VMDK encontrados: $($VMDKFiles.Count)"

    # --- 4) Ajustes finales del VMX ------------------------
    $VmxLines = [System.IO.File]::ReadAllLines($VMXFile.FullName)
    Copy-Item $VMXFile.FullName "$($VMXFile.FullName).orig"

    # a) Tipo de SO (evita que VMware trate la VM como "other")
    if ([string]::IsNullOrWhiteSpace($GuestOS)) {
        $GuestOS = Get-VmwareGuestOS $VBoxOSType
    }
    $VmxLines = Set-VmxValue $VmxLines "guestOS" $GuestOS
    Write-Log "guestOS fijado a '$GuestOS' (VirtualBox: '$VBoxOSType')."

    # b) EFI
    if ($IsEFI) {
        $VmxLines = Set-VmxValue $VmxLines "firmware" "efi"
        Write-Log "firmware = efi (la VM original usaba EFI)."
    }

    # c) CD/DVD: no conectar al arrancar (evita el aviso "Cannot connect the virtual device")
    $CdPrefixes = @(
        $VmxLines |
            Where-Object { $_ -match '^\s*((?:sata|ide|scsi|nvme)\d+:\d+)\.deviceType\s*=\s*"(?:atapi-cdrom|cdrom-raw|cdrom-image)"' } |
            ForEach-Object { $Matches[1] }
    )
    foreach ($p in $CdPrefixes) {
        $VmxLines = Set-VmxValue $VmxLines "$p.startConnected" "FALSE"
        Write-Log "Unidad CD/DVD $p configurada para no conectarse al arrancar."
    }

    [System.IO.File]::WriteAllLines($VMXFile.FullName, $VmxLines, $Utf8NoBom)
    Write-Log "VMX actualizado (copia del original: $($VMXFile.Name).orig)."

    # --- 5) Finalizar --------------------------------------
    if ($KeepOVA) {
        Copy-Item $OVA -Destination $VMXFile.DirectoryName
        Write-Log "OVA conservado por solicitud del usuario."
    }

    Write-Log "VALIDACION COMPLETADA."
    Write-Log "CONVERSION CORRECTA."

    # Mover la carpeta final de la VM y el log; limpiar temporales
    Move-Item -Path $VMXFile.DirectoryName -Destination $FinalFolder
    Copy-Item $script:LogFile -Destination $FinalFolder
    Remove-Item $StageFolder -Recurse -Force

    Write-Host ""
    Write-Host "CONVERSION FINALIZADA CORRECTAMENTE" -ForegroundColor Green
    Write-Host "Maquina: $VMName"
    Write-Host "VMX: $(Join-Path $FinalFolder $VMXFile.Name)"
    Write-Host "Destino: $FinalFolder"
    Write-Host ""
    Write-Host "Siguientes pasos:" -ForegroundColor Cyan
    Write-Host " 1. Abre el VMX en VMware. La primera arrancada puede tardar: Windows detecta hardware nuevo."
    Write-Host " 2. Instala VMware Tools (VM > Install VMware Tools)."
    Write-Host " 3. Desinstala VirtualBox Guest Additions desde el sistema invitado."
}
catch {

    $ErrorMessage = $_.Exception.Message

    Write-Host ""
    Write-Host "ERROR EN LA CONVERSION" -ForegroundColor Red
    Write-Host $ErrorMessage

    if (Test-Path $StageFolder) {
        if ($script:LogFile -and (Test-Path $script:LogFile)) {
            Add-Content -Path $script:LogFile -Value "ERROR: $ErrorMessage"
        }
        Write-Host "Archivos temporales conservados en: $StageFolder"
    }

    throw
}
