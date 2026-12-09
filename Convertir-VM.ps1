param(
    [Parameter(Mandatory=$true)]
    [string]$Origen,

    [Parameter(Mandatory=$true)]
    [string]$Destino,

    # Version de hardware VMware a la que se convierte la VM.
    # vmx-19 = Workstation 16.2+/ESXi 7.0 U2+ ; vmx-17 = Workstation 16.0+/ESXi 7.0 ; vmx-14 = Workstation 14/ESXi 6.7
    # Ajusta el valor a la version de Workstation/ESXi que vaya a abrir la VM.
    [ValidatePattern('^vmx-\d+$')]
    [string]$HardwareVersion = "vmx-19",

    # Tipo de SO de VMware (guestos). Si se omite, se deduce del tipo de SO de VirtualBox.
    # Ejemplos: windows9-64 (Win10), windows11-64, ubuntu-64, otherlinux-64
    [string]$GuestOS,

    [switch]$KeepOVA,

    # Permite eliminar automaticamente cualquier ResourceType rechazado por ovftool,
    # incluidos posibles controladores. Sin este switch solo se elimina el tipo 35 (sonido).
    [switch]$AllowUnsafeDeviceRemoval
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
    Add-Content -LiteralPath $script:LogFile -Value $Line -Encoding UTF8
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
        '^WindowsXP_64'       { return "winxppro-64" }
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

function Remove-OvfItemType {
    param(
        [string]$Text,
        [string]$Type
    )

    $EscapedType = [regex]::Escape($Type)
    $ItemEnd = '</(?:[\w.-]+:)?Item>'
    $Pattern = '(?s)[ \t]*<(?:[\w.-]+:)?Item\b[^>]*>(?:(?!' + $ItemEnd + ').)*?<(?:\w+:)?ResourceType>\s*' + $EscapedType + '\s*</(?:\w+:)?ResourceType>(?:(?!' + $ItemEnd + ').)*' + $ItemEnd + '[ \t]*\r?\n?'
    $Count = [regex]::Matches($Text, $Pattern).Count

    return [pscustomobject]@{ Text = [regex]::Replace($Text, $Pattern, ''); Count = $Count }
}

function Clear-OutputFolder {
    param([string]$Path)

    Get-ChildItem -LiteralPath $Path -Force | ForEach-Object {
        Remove-Item -LiteralPath $_.FullName -Recurse -Force
    }
}

# ==========================================================
# COMPROBACIONES INICIALES
# ==========================================================

if (!(Test-Path -LiteralPath $VBoxManage)) { throw "No se encuentra VBoxManage.exe: $VBoxManage" }
if (!(Test-Path -LiteralPath $OVFTool))    { throw "No se encuentra OVF Tool: $OVFTool" }
if (!(Get-Command tar.exe -ErrorAction SilentlyContinue)) {
    throw "No se encuentra tar.exe (incluido en Windows 10/11)."
}
if (!(Test-Path -LiteralPath $Origen -PathType Container)) {
    throw "La carpeta de origen no existe: $Origen"
}

$Origen = (Resolve-Path -LiteralPath $Origen).Path

New-Item -ItemType Directory -Force -Path $Destino | Out-Null
$Destino = (Resolve-Path -LiteralPath $Destino).Path

$VboxFiles = @(Get-ChildItem -LiteralPath $Origen -Filter "*.vbox" -File)
if ($VboxFiles.Count -ne 1) {
    throw "Debe existir exactamente un archivo .vbox en la carpeta de origen. Encontrados: $($VboxFiles.Count)"
}
$VboxFile = $VboxFiles[0]

[xml]$Config = Get-Content -LiteralPath $VboxFile.FullName -Raw -Encoding UTF8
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

$SafeName = $VMName -replace '[\\/:*?"<>|\[\]]', '_'
$SafeName = $SafeName.TrimEnd([char[]]' .')
if ([string]::IsNullOrWhiteSpace($SafeName)) {
    $SafeName = "VM"
}
if ($SafeName -match '^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(\..*)?$') {
    $SafeName = "_$SafeName"
}

$FinalFolder = Join-Path $Destino $SafeName
if (Test-Path -LiteralPath $FinalFolder) {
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
    if ($AllowUnsafeDeviceRemoval) {
        Write-Log "AVISO: -AllowUnsafeDeviceRemoval activo; se pueden eliminar controladores o dispositivos esenciales."
    }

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

    # El UUID puede estar registrado apuntando a otro .vbox distinto del de Origen.
    $CfgLine = $Info | Where-Object { $_ -match '^CfgFile\s*=' } | Select-Object -First 1
    if ($CfgLine -and $CfgLine -match '^CfgFile\s*=\s*"([^"]+)"\s*$') {
        $CfgPath = $Matches[1]
        if ([System.IO.Path]::GetFullPath($CfgPath) -ne [System.IO.Path]::GetFullPath($VboxFile.FullName)) {
            throw "La VM registrada con UUID $UUID usa otro archivo de configuracion: $CfgPath. El .vbox de Origen es: $($VboxFile.FullName). Registra la carpeta correcta o usa el .vbox registrado."
        }
    }

    # VBoxManage export solo exporta el estado actual; las snapshots no se conservan.
    $SnapshotLines = @($Info | Where-Object { $_ -match '^Snapshot(Name|UUID|Description)' })
    if ($SnapshotLines.Count -gt 0) {
        Write-Log "AVISO: la VM tiene snapshots ($($SnapshotLines.Count) entradas). Solo se exporta el estado actual; las snapshots no se conservan."
    }

    # Dispositivos que VMware no soporta bien. Se avisa antes de exportar para poder corregirlos.
    $VirtioLines = @($Info | Where-Object { $_ -match '^(nic\d+|storagecontrollertype\d+)="[^"]*virtio[^"]*"' })
    if ($VirtioLines.Count -gt 0) {
        Write-Log "AVISO: la VM usa dispositivos virtio: $($VirtioLines -join ', '). VMware no los soporta; cambia el adaptador a Intel PRO/1000 y el controlador a SATA/LSI Logic en VirtualBox y vuelve a exportar."
    }
    $NvmeLines = @($Info | Where-Object { $_ -match '^storagecontrollertype\d+="[^"]*NVMe[^"]*"' })
    if ($NvmeLines.Count -gt 0) {
        Write-Log "AVISO: la VM usa controlador(es) NVMe: $($NvmeLines -join ', '). Puede fallar o requerir ajuste manual; considera cambiarlo a SATA/LSI Logic en VirtualBox."
    }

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
    if ($IsEFI) {
        Write-Log "AVISO: la VM usa EFI. La NVRAM y las entradas de arranque no se exportan; si Windows no arranca, puede haber que reparar el arranque EFI (bcdboot). Windows 11 puede requerir vTPM/Secure Boot; BitLocker puede pedir la clave de recuperacion."
    }

    $Info | Where-Object { $_ -match '^(nic\d+|storagecontrollername\d+|storagecontrollertype\d+|ostype)=' -and $_ -notmatch '="none"' } |
        ForEach-Object { Write-Log "  VBox: $_" }

    # --- 1) Exportar a OVA ---------------------------------
    $OVA = Join-Path $WorkFolder "$SafeName.ova"
    Write-Log "Exportando VirtualBox a OVA..."
    Invoke-External $VBoxManage @("export", $UUID, "--output=$OVA") | Out-Null

    if (!(Test-Path -LiteralPath $OVA) -or (Get-Item -LiteralPath $OVA).Length -eq 0) {
        throw "El archivo OVA no se ha generado correctamente."
    }
    Write-Log "Exportacion OVA completada."

    # --- 2) Extraer OVA y adaptar el hardware en el OVF ----
    # Causa habitual del fallo: VirtualBox escribe <VirtualSystemType>virtualbox-2.2</...>
    # y ovftool no conoce esa "familia de hardware".
    $ExtractFolder = Join-Path $WorkFolder "ovf"
    New-Item -ItemType Directory -Path $ExtractFolder | Out-Null

    Invoke-External "tar.exe" @("-xf", $OVA, "-C", $ExtractFolder) | Out-Null

    $OVFFile = @(Get-ChildItem -LiteralPath $ExtractFolder -Filter "*.ovf" -File -Recurse) | Select-Object -First 1
    if ($null -eq $OVFFile) { throw "El OVA no contiene ningun archivo .ovf." }

    $Utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    $OvfText   = [System.IO.File]::ReadAllText($OVFFile.FullName)

    # Quitar del OVF los dispositivos que ovftool/VMware no aceptan.
    # 35 = tarjeta de sonido (VirtualBox la exporta como ResourceType 35 y ovftool la rechaza).
    # Solo se eliminan automaticamente tipos de esta lista segura; los controladores no se tocan.
    $UnsupportedTypes = @("35")
    $RemovedTypes     = @()
    foreach ($t in $UnsupportedTypes) {
        $R = Remove-OvfItemType $OvfText $t
        if ($R.Count -gt 0) {
            $OvfText = $R.Text
            $RemovedTypes += $t
            Write-Log "AVISO: eliminados $($R.Count) dispositivo(s) del OVF con ResourceType $t (no soportados por VMware, p. ej. sonido)."
        }
    }

    $Original = [regex]::Match($OvfText, '(?<=VirtualSystemType>)[^<]+').Value
    Write-Log "VirtualSystemType original: $Original"

    $OvfText = [regex]::Replace($OvfText, '(?<=VirtualSystemType>)[^<]+', $HardwareVersion)
    [System.IO.File]::WriteAllText($OVFFile.FullName, $OvfText, $Utf8NoBom)

    # El manifiesto ya no coincide con el OVF modificado
    Get-ChildItem -LiteralPath $ExtractFolder -Filter "*.mf" -File -Recurse | ForEach-Object {
        Remove-Item -LiteralPath $_.FullName -Force
    }
    Write-Log "OVF adaptado a $HardwareVersion (manifiesto eliminado)."

    # --- 3) Convertir con ovftool --------------------------
    $VMXTarget = Join-Path $OutFolder "$SafeName.vmx"
    $Common    = @("--acceptAllEulas", "--overwrite")

    Write-Log "Convirtiendo OVF a formato VMware..."

    # Bucle de conversion: si ovftool dice "No support for the virtual hardware device type 'N'",
    # se elimina ese tipo del OVF solo si esta en la lista de tipos seguros; con
    # -AllowUnsafeDeviceRemoval se permite eliminar cualquier tipo reportado por ovftool.
    $Converted          = $false
    $UsedLax            = $false
    $UsedUnsafeRemoval  = $false
    $SafeRemoveTypes    = @($UnsupportedTypes)
    $MaxAttempts        = 8

    for ($Attempt = 1; $Attempt -le $MaxAttempts -and -not $Converted; $Attempt++) {
        try {
            Invoke-External $OVFTool ($Common + @($OVFFile.FullName, $VMXTarget)) | Out-Null
            $Converted = $true
        }
        catch {
            $Msg = $_.Exception.Message
            Write-Log "Intento $Attempt de conversion fallido. Motivo:"
            ($Msg -split "`r?`n") | Where-Object { $_.Trim() } | ForEach-Object { Write-Log "    $_" }

            # Tipos de dispositivo rechazados (el numero puede salir como 32,768 o 32.768)
            $ReportedTypes = @(
                [regex]::Matches($Msg, "(?i)device type '([\d,\.]+)'") |
                    ForEach-Object { $_.Groups[1].Value -replace '[,\.]', '' } |
                    Select-Object -Unique
            )

            $AllowedToRemove = if ($AllowUnsafeDeviceRemoval) {
                @($ReportedTypes)
            }
            else {
                @($SafeRemoveTypes)
            }

            $BlockedTypes = @($ReportedTypes | Where-Object { $AllowedToRemove -notcontains $_ })
            if ($BlockedTypes.Count -gt 0) {
                Write-Log "AVISO: OVF Tool rechaza ResourceType $($BlockedTypes -join ', '). No se eliminan automaticamente porque pueden ser controladores o dispositivos esenciales. Usa -AllowUnsafeDeviceRemoval si aceptas eliminarlos."
            }

            $NewTypes = @(
                $ReportedTypes |
                    Where-Object { $AllowedToRemove -contains $_ -and $RemovedTypes -notcontains $_ }
            )
            if ($NewTypes.Count -eq 0) { break }

            $UnsafeTypes = @($NewTypes | Where-Object { $SafeRemoveTypes -notcontains $_ })
            if ($UnsafeTypes.Count -gt 0) {
                $UsedUnsafeRemoval = $true
                Write-Log "AVISO: se eliminaran automaticamente ResourceType $($UnsafeTypes -join ', ') por -AllowUnsafeDeviceRemoval."
            }

            $OvfText = [System.IO.File]::ReadAllText($OVFFile.FullName)
            foreach ($t in $NewTypes) {
                $R = Remove-OvfItemType $OvfText $t
                if ($R.Count -eq 0) {
                    throw "OVF Tool requiere eliminar el ResourceType $t, pero no se encontro ningun <Item> con ese tipo en el OVF."
                }
                $OvfText = $R.Text
                $RemovedTypes += $t
                Write-Log "AVISO: eliminados $($R.Count) dispositivo(s) del OVF con ResourceType $t (rechazado por ovftool). Reintentando."
            }
            [System.IO.File]::WriteAllText($OVFFile.FullName, $OvfText, $Utf8NoBom)

            Clear-OutputFolder $OutFolder
        }
    }

    if (-not $Converted) {
        Write-Log "Reintentando con la opcion --lax."
        $UsedLax = $true
        Clear-OutputFolder $OutFolder
        Invoke-External $OVFTool ($Common + @("--lax", $OVFFile.FullName, $VMXTarget)) | Out-Null
    }

    # ovftool puede crear una subcarpeta con el nombre de la VM: buscar el VMX recursivamente
    $VMXFile = Get-ChildItem -LiteralPath $OutFolder -Filter "*.vmx" -File -Recurse | Select-Object -First 1
    if ($null -eq $VMXFile) { throw "OVF Tool no ha generado el archivo VMX." }

    $VMDKFiles = @(Get-ChildItem -LiteralPath $VMXFile.DirectoryName -Filter "*.vmdk" -File -Recurse)
    if ($VMDKFiles.Count -eq 0) { throw "No se han encontrado discos VMDK." }

    Write-Log "VMX encontrado: $($VMXFile.Name)"
    Write-Log "Discos VMDK encontrados: $($VMDKFiles.Count)"

    # --- 4) Ajustes finales del VMX ------------------------
    $VmxLines = [System.IO.File]::ReadAllLines($VMXFile.FullName)

    # Validar que el VMX referencia discos que realmente existen.
    $DiskRefs = @(
        $VmxLines |
            Where-Object { $_ -notmatch '^\s*#' } |
            ForEach-Object {
                $DiskMatch = [regex]::Match($_, '(?i)\.fileName\s*=\s*"([^"]+\.vmdk)"')
                if ($DiskMatch.Success) { $DiskMatch.Groups[1].Value }
            }
    )
    if ($DiskRefs.Count -eq 0) {
        throw "El VMX no referencia ningun disco VMDK."
    }
    $VmxDir = [System.IO.Path]::GetFullPath($VMXFile.DirectoryName).TrimEnd([char[]]'\')
    foreach ($DiskRef in $DiskRefs) {
        $DiskPath = if ([System.IO.Path]::IsPathRooted($DiskRef)) { $DiskRef } else { Join-Path $VMXFile.DirectoryName $DiskRef }
        $DiskPath = [System.IO.Path]::GetFullPath($DiskPath)
        if (!(Test-Path -LiteralPath $DiskPath)) {
            throw "El VMX referencia un disco que no existe: $DiskRef"
        }
        if (!$DiskPath.StartsWith($VmxDir + '\', [System.StringComparison]::OrdinalIgnoreCase)) {
            throw "El VMX referencia un disco fuera de la carpeta de la VM; no se puede mover la carpeta de forma segura: $DiskRef"
        }
    }

    Copy-Item -LiteralPath $VMXFile.FullName -Destination "$($VMXFile.FullName).orig"

    # a) Tipo de SO (evita que VMware trate la VM como "other")
    if ([string]::IsNullOrWhiteSpace($GuestOS)) {
        $GuestOS = Get-VmwareGuestOS $VBoxOSType
    }
    $VmxLines = Set-VmxValue $VmxLines "guestOS" $GuestOS
    Write-Log "guestOS fijado a '$GuestOS' (VirtualBox: '$VBoxOSType')."

    # a2) Version de hardware coherente con -HardwareVersion (la opcion --lax puede dejar un valor invalido, p. ej. 99)
    $HwNumber = $HardwareVersion -replace '^vmx-', ''
    $VmxLines = Set-VmxValue $VmxLines "virtualhw.version" $HwNumber
    Write-Log "virtualhw.version fijado a '$HwNumber'."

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
        Copy-Item -LiteralPath $OVA -Destination $VMXFile.DirectoryName
        Write-Log "OVA conservado por solicitud del usuario."
    }

    Write-Log "VALIDACION COMPLETADA."
    Write-Log "CONVERSION CORRECTA."

    # Mover la carpeta final de la VM y el log; limpiar temporales
    Move-Item -LiteralPath $VMXFile.DirectoryName -Destination $FinalFolder

    $LogCopied = $false
    try {
        Copy-Item -LiteralPath $script:LogFile -Destination $FinalFolder -ErrorAction Stop
        $LogCopied = $true
    }
    catch {
        Write-Warning "No se pudo copiar el log de conversion: $($_.Exception.Message)"
    }

    if ($LogCopied) {
        try {
            Remove-Item -LiteralPath $StageFolder -Recurse -Force -ErrorAction Stop
        }
        catch {
            Write-Warning "No se pudieron eliminar los temporales: $($_.Exception.Message)"
        }
    }
    else {
        Write-Warning "Se conservan los temporales para no perder el log: $StageFolder"
    }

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

    if ($UsedLax) {
        Write-Host ""
        Write-Host " AVISO: se uso --lax. Revisa el hardware y el arranque; puede haber dispositivos no soportados o ajustes pendientes." -ForegroundColor Yellow
    }
    if ($UsedUnsafeRemoval) {
        Write-Host ""
        Write-Host " AVISO: se eliminaron dispositivos no soportados automaticamente (-AllowUnsafeDeviceRemoval); revisa el hardware y el arranque." -ForegroundColor Yellow
    }
    if ($IsEFI) {
        Write-Host ""
        Write-Host " AVISO: VM EFI. La NVRAM/entrada de arranque no se migra; si no arranca, repara el arranque EFI (bcdboot). Windows 11 puede requerir vTPM/Secure Boot; BitLocker podria pedir la clave." -ForegroundColor Yellow
    }
    if ($VirtioLines.Count -gt 0) {
        Write-Host " AVISO: se detectaron adaptadores virtio; si no hay red, cambia a Intel PRO/1000 y reinstala VMware Tools." -ForegroundColor Yellow
    }
    if ($NvmeLines.Count -gt 0) {
        Write-Host " AVISO: se detecto controlador NVMe; revisa el arranque y el controlador de disco." -ForegroundColor Yellow
    }
}
catch {

    $ErrorMessage = $_.Exception.Message

    Write-Host ""
    Write-Host "ERROR EN LA CONVERSION" -ForegroundColor Red
    Write-Host $ErrorMessage

    if (Test-Path -LiteralPath $StageFolder) {
        if ($script:LogFile -and (Test-Path -LiteralPath $script:LogFile)) {
            Add-Content -LiteralPath $script:LogFile -Value "ERROR: $ErrorMessage" -Encoding UTF8
        }
        Write-Host "Archivos temporales conservados en: $StageFolder"
    }

    throw
}
