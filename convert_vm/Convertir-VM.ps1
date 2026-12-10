<#
.SYNOPSIS
    Convierte una maquina virtual de VirtualBox (carpeta con .vbox) o un archivo OVA
    a formato VMware (VMX).

.DESCRIPTION
    Tipos de origen:
      - Carpeta que contiene exactamente un archivo .vbox de una VM registrada en
        VirtualBox. La VM se exporta a OVA con VBoxManage y se convierte a VMware.
      - Archivo .ova de VirtualBox o de VMware. Se convierte con OVF Tool.

    Flujo de conversion:
      1. Origen -> metadatos (nombre, SO, red, MAC, firmware, almacenamiento).
      2. Si es carpeta .vbox, se exporta a OVA con VBoxManage.
      3. ovftool normal -> si falla, --lax -> si falla, se corrige el OVF y se
         reintenta. La VM no se arranca durante la conversion.
      4. Ajustes del VMX: guestOS, version de hardware, firmware, CD/DVD, NIC y red.
      5. Se mueve la VM a Destino y se copia conversion.log.

    Red de origen:
      - NAT -> nat; Bridged -> bridged; HostOnly -> hostonly.
      - InternalNetwork -> hostonly (aproximado); NATNetwork -> nat (aproximado).
      - Portgroup de VMware o red desconocida -> se conserva lo que puso ovftool.
      - startConnected se toma del origen.
      - MAC: se conserva si existe en la OVA; si no, se genera una nueva.
      - Los reenvios de puertos NAT se registran, pero no se migran.
      - Una IP fija en el NAT de VirtualBox (10.0.2.x) puede no valer en VMware NAT.

    No se anaden argumentos nuevos. Los parametros son los mismos que en la
    version anterior.

.PARAMETER Origen
    Carpeta con un unico archivo .vbox o archivo .ova.

.PARAMETER Destino
    Carpeta donde se creara la VM convertida.

.PARAMETER HardwareVersion
    Version de hardware VMware (vmx-19 por defecto).
    vmx-19 = Workstation 16.2+/ESXi 7.0 U2+ ; vmx-17 = Workstation 16.0+/ESXi 7.0 ; vmx-14 = Workstation 14/ESXi 6.7

.PARAMETER GuestOS
    Tipo de SO de VMware (guestos). Si se omite, se deduce del origen.
    En OVAs de VMware se conserva el guestOS que genera ovftool.

.PARAMETER NicModel
    Adaptador de red de la VM resultante.
    Valores admitidos: auto, e1000, e1000e, vmxnet3, vlance.
    auto (predeterminado) elige segun el SO invitado:
      DOS/95/98/ME/NT -> vlance
      XP/2000/2003/2008 -> e1000
      Vista/7/8/10/11 y Server 2012/2016/2019/2022 -> e1000e
      Linux -> vmxnet3
      FreeBSD/Solaris -> e1000
      otros o no detectado -> e1000
    -NicModel tiene prioridad sobre la tabla automatica.

.PARAMETER KeepOVA
    Conserva el OVA (generado o de origen) en la carpeta final.

.PARAMETER AllowUnsafeDeviceRemoval
    Permite eliminar automaticamente cualquier dispositivo rechazado por ovftool,
    incluidos posibles controladores. Sin este switch solo se elimina el tipo 35 (sonido).

.PARAMETER Help
    Muestra esta ayuda.

.EXAMPLE
    .\Convertir-VM.ps1 -Origen "E:\vbox\WindowsXPSP332bit(ForusCoslada).ova" -Destino "E:\MVvm\"

.EXAMPLE
    .\Convertir-VM.ps1 -Origen "C:\Users\Cristian\VirtualBox VMs\MiVM" -Destino "E:\MVvm\"

.EXAMPLE
    .\Convertir-VM.ps1 -Origen "E:\vbox\MiVM.ova" -Destino "E:\MVvm\" -NicModel e1000 -HardwareVersion vmx-17

.EXAMPLE
    .\Convertir-VM.ps1 -Origen "E:\vbox\OVAdeVMware.ova" -Destino "E:\MVvm\" -GuestOS windows10-64

.EXAMPLE
    .\Convertir-VM.ps1 -Origen "E:\vbox\MiVM.ova" -Destino "E:\MVvm\" -KeepOVA

.NOTES
    Version: 2.0
    Fecha: 2026-12-10

    Requisitos:
      - OVF Tool (obligatorio).
      - VirtualBox con la VM registrada si el origen es una carpeta .vbox.
      - tar.exe es opcional: se usa para metadatos del OVA y para el fallback
        del OVF; la conversion directa con ovftool no lo necesita.
      - Windows PowerShell 5.1 o superior.

    Log y temporales:
      - Log final: <Destino>\<VM>\conversion.log
      - Carpeta temporal: <Destino>\.migration_<guid>
      - Si la conversion falla, la carpeta temporal se conserva para diagnostico.
      - Si la conversion termina bien, la carpeta temporal se elimina.

    Codigos de salida:
      0 = conversion correcta o ayuda mostrada.
      1 = error de validacion o de conversion.

    Limitaciones:
      - No se verifica el arranque real de la VM.
      - Los reenvios de puertos NAT y la IP fija del NAT de VirtualBox pueden
        requerir ajuste manual.
      - El portgroup de una OVA de VMware no tiene equivalencia exacta en
        Workstation; se conserva lo que decide ovftool.
      - SATA/AHCI en XP/2000/2003 solo se avisa; no se cambia el controlador.
      - Linux antiguo puede no tener driver vmxnet3; usar -NicModel e1000.
      - Las OVAs deben ser de confianza: se extraen y se ejecutan herramientas
        externas sobre su contenido.
#>
[CmdletBinding()]
param(
    [Parameter(Position=0)]
    [string]$Origen,

    [Parameter(Position=1)]
    [string]$Destino,

    # Version de hardware VMware a la que se convierte la VM.
    # vmx-19 = Workstation 16.2+/ESXi 7.0 U2+ ; vmx-17 = Workstation 16.0+/ESXi 7.0 ; vmx-14 = Workstation 14/ESXi 6.7
    [ValidatePattern('^vmx-\d+$')]
    [string]$HardwareVersion = "vmx-19",

    # Tipo de SO de VMware (guestos). Si se omite, se deduce del origen.
    [string]$GuestOS,

    # Adaptador de red: auto, e1000, e1000e, vmxnet3 o vlance.
    [ValidateSet('auto', 'e1000', 'e1000e', 'vmxnet3', 'vlance')]
    [string]$NicModel = 'auto',

    [switch]$KeepOVA,

    # Permite eliminar automaticamente cualquier ResourceType rechazado por ovftool,
    # incluidos posibles controladores. Sin este switch solo se elimina el tipo 35 (sonido).
    [switch]$AllowUnsafeDeviceRemoval,

    [Alias('h')]
    [switch]$Help
)

$ErrorActionPreference = "Stop"

$ScriptVersion = "2.0"

# ==========================================================
# ESTADO GLOBAL
# ==========================================================

$script:LogFile          = $null
$script:StageFolder      = $null
$script:LogWarningShown  = $false
$script:TarExe           = $null

$VBoxManage = $null
$OVFTool    = $null

# ==========================================================
# FUNCIONES
# ==========================================================

# Limpia caracteres de control/ANSI para consola y log.
function Get-SafeText {
    param([string]$Text)

    if ($null -eq $Text) { return "" }
    $Result = $Text -replace [regex]::Escape([string][char]27), ''
    $Result = [regex]::Replace($Result, '[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]', '?')
    return $Result
}

# Escribe en consola y en conversion.log. Un fallo de log no aborta la conversion.
function Write-Log {
    param(
        [string]$Message,
        [switch]$NoConsole
    )

    $SafeMessage = Get-SafeText $Message
    $Line = "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') - $SafeMessage"
    if (!$NoConsole) { Write-Host $Line }

    if ([string]::IsNullOrWhiteSpace($script:LogFile)) { return }
    try {
        Add-Content -LiteralPath $script:LogFile -Value $Line -Encoding UTF8 -ErrorAction Stop
    }
    catch {
        if (!$script:LogWarningShown) {
            $script:LogWarningShown = $true
            Write-Warning "No se puede escribir el log de conversion: $($_.Exception.Message)"
        }
    }
}

# Muestra un error limpio, conserva temporales y sale con codigo 1.
function Stop-WithError {
    param([string]$Message)

    $SafeMessage = Get-SafeText $Message
    Write-Host ""
    Write-Host "ERROR EN LA CONVERSION" -ForegroundColor Red
    Write-Host $SafeMessage

    if (![string]::IsNullOrWhiteSpace($script:LogFile) -and (Test-Path -LiteralPath $script:LogFile)) {
        try {
            Add-Content -LiteralPath $script:LogFile -Value "ERROR: $SafeMessage" -Encoding UTF8 -ErrorAction Stop
        }
        catch { }
    }

    if (![string]::IsNullOrWhiteSpace($script:StageFolder) -and (Test-Path -LiteralPath $script:StageFolder)) {
        Write-Host "Archivos temporales conservados en: $($script:StageFolder)"
    }

    exit 1
}

# Ejecuta una herramienta externa, opcionalmente en vivo, y valida el codigo de salida.
function Invoke-External {
    param(
        [string]$Executable,
        [string[]]$Arguments,
        [switch]$StreamOutput
    )

    $PreviousPreference = $ErrorActionPreference
    $Lines = New-Object System.Collections.Generic.List[string]
    $ExitCode = 0
    try {
        $ErrorActionPreference = "Continue"
        & $Executable @Arguments 2>&1 | ForEach-Object {
            $Line = "$_"
            $Lines.Add($Line)
            if ($StreamOutput) { Write-Host (Get-SafeText $Line) }
        }
        $ExitCode = $LASTEXITCODE
    }
    finally {
        $ErrorActionPreference = $PreviousPreference
    }

    if ($ExitCode -ne 0) {
        $Details = ($Lines -join [Environment]::NewLine)
        throw "Error ejecutando $Executable (codigo $ExitCode): $Details"
    }

    return $Lines
}

# Lee un valor del registro sin lanzar error si la clave o el valor no existen.
function Get-RegistryValue {
    param(
        [string]$Path,
        [string]$Name
    )

    try {
        $Item = Get-ItemProperty -Path $Path -ErrorAction Stop
        if ($null -ne $Item) {
            $Property = $Item.PSObject.Properties[$Name]
            if ($null -ne $Property) {
                return [string]$Property.Value
            }
        }
    }
    catch { }

    return $null
}

# Busca VBoxManage.exe en registro, PATH y rutas conocidas.
function Resolve-VBoxManagePath {
    $Candidates = New-Object System.Collections.Generic.List[string]

    foreach ($Key in @('HKLM:\SOFTWARE\Oracle\VirtualBox', 'HKLM:\SOFTWARE\WOW6432Node\Oracle\VirtualBox')) {
        $InstallDir = Get-RegistryValue -Path $Key -Name 'InstallDir'
        if (![string]::IsNullOrWhiteSpace($InstallDir)) {
            $Candidates.Add((Join-Path $InstallDir 'VBoxManage.exe'))
        }
    }

    $Command = Get-Command 'VBoxManage.exe' -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($null -ne $Command -and ![string]::IsNullOrWhiteSpace($Command.Source)) {
        $Candidates.Add($Command.Source)
    }

    if (![string]::IsNullOrWhiteSpace($env:ProgramFiles)) {
        $Candidates.Add((Join-Path $env:ProgramFiles 'Oracle\VirtualBox\VBoxManage.exe'))
    }
    $ProgramFilesX86 = [Environment]::GetEnvironmentVariable('ProgramFiles(x86)')
    if (![string]::IsNullOrWhiteSpace($ProgramFilesX86)) {
        $Candidates.Add((Join-Path $ProgramFilesX86 'Oracle\VirtualBox\VBoxManage.exe'))
    }

    foreach ($Candidate in $Candidates) {
        if (![string]::IsNullOrWhiteSpace($Candidate) -and (Test-Path -LiteralPath $Candidate)) {
            return (Resolve-Path -LiteralPath $Candidate).Path
        }
    }

    return $null
}

# Busca ovftool.exe (instalacion independiente o incluida en Workstation).
function Resolve-OvfToolPath {
    $Candidates = New-Object System.Collections.Generic.List[string]

    foreach ($Key in @('HKLM:\SOFTWARE\VMware, Inc.\VMware OVF Tool', 'HKLM:\SOFTWARE\WOW6432Node\VMware, Inc.\VMware OVF Tool')) {
        $InstallPath = Get-RegistryValue -Path $Key -Name 'InstallPath'
        if (![string]::IsNullOrWhiteSpace($InstallPath)) {
            $Candidates.Add((Join-Path $InstallPath 'ovftool.exe'))
        }
    }

    foreach ($Key in @('HKLM:\SOFTWARE\VMware, Inc.\VMware Workstation', 'HKLM:\SOFTWARE\WOW6432Node\VMware, Inc.\VMware Workstation')) {
        $InstallPath = Get-RegistryValue -Path $Key -Name 'InstallPath'
        if (![string]::IsNullOrWhiteSpace($InstallPath)) {
            $Candidates.Add((Join-Path $InstallPath 'OVFTool\ovftool.exe'))
        }
    }

    $Command = Get-Command 'ovftool.exe' -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($null -ne $Command -and ![string]::IsNullOrWhiteSpace($Command.Source)) {
        $Candidates.Add($Command.Source)
    }

    $Candidates.Add('C:\Program Files\VMware\VMware OVF Tool\ovftool.exe')
    $Candidates.Add('C:\Program Files (x86)\VMware\VMware Workstation\OVFTool\ovftool.exe')

    foreach ($Candidate in $Candidates) {
        if (![string]::IsNullOrWhiteSpace($Candidate) -and (Test-Path -LiteralPath $Candidate)) {
            return (Resolve-Path -LiteralPath $Candidate).Path
        }
    }

    return $null
}

# Localiza tar.exe de Windows (System32) o en PATH. Es opcional.
function Resolve-TarPath {
    $SystemTar = Join-Path $env:SystemRoot 'System32\tar.exe'
    if (Test-Path -LiteralPath $SystemTar) {
        return (Resolve-Path -LiteralPath $SystemTar).Path
    }

    $Command = Get-Command 'tar.exe' -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($null -ne $Command -and ![string]::IsNullOrWhiteSpace($Command.Source) -and (Test-Path -LiteralPath $Command.Source)) {
        return (Resolve-Path -LiteralPath $Command.Source).Path
    }

    return $null
}

# Carga XML con DTD y entidades externas prohibidas.
function Read-SafeXmlFile {
    param([string]$Path)

    $Settings = New-Object System.Xml.XmlReaderSettings
    $Settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
    $Settings.XmlResolver = $null
    $Settings.MaxCharactersFromEntities = 0

    $Reader = $null
    try {
        $Reader = [System.Xml.XmlReader]::Create($Path, $Settings)
        $Document = New-Object System.Xml.XmlDocument
        $Document.XmlResolver = $null
        $Document.Load($Reader)
        return $Document
    }
    finally {
        if ($null -ne $Reader) { $Reader.Dispose() }
    }
}

# Normaliza una MAC a AA:BB:CC:DD:EE:FF o devuelve $null si no es valida.
function Format-MacAddress {
    param([string]$Mac)

    if ([string]::IsNullOrWhiteSpace($Mac)) { return $null }
    $Hex = ($Mac -replace '[^0-9A-Fa-f]', '').ToUpperInvariant()
    if ($Hex.Length -ne 12) { return $null }
    if ($Hex -eq '000000000000') { return $null }

    $Parts = @()
    for ($i = 0; $i -lt 12; $i += 2) {
        $Parts += $Hex.Substring($i, 2)
    }
    return ($Parts -join ':')
}

# Lee los adaptadores de red actuales de un nodo Machine de VirtualBox.
# Usa solo Hardware/Network para no recoger adaptadores de snapshots.
function Get-VBoxNetworkAdapters {
    param([System.Xml.XmlNode]$MachineNode)

    $Result = @()
    if ($null -eq $MachineNode) { return $Result }

    # Solo la red actual de Hardware; excluye adaptadores de snapshots.
    $NetworkNode = $MachineNode.SelectSingleNode("*[local-name()='Hardware']/*[local-name()='Network']")
    if ($null -eq $NetworkNode) {
        $NetworkNode = $MachineNode.SelectSingleNode("*[local-name()='Network']")
    }
    if ($null -ne $NetworkNode) {
        $Nodes = $NetworkNode.SelectNodes("*[local-name()='Adapter']")
    }
    else {
        $Nodes = @()
    }
    $FallbackIndex = 0

    foreach ($Node in $Nodes) {
        $Slot = 0
        if (![int]::TryParse($Node.GetAttribute("slot"), [ref]$Slot)) {
            $Slot = $FallbackIndex
        }
        $FallbackIndex++

        $Enabled = $true
        $EnabledAttr = $Node.GetAttribute("enabled")
        if (![string]::IsNullOrWhiteSpace($EnabledAttr)) {
            $Enabled = ($EnabledAttr -match '^(?i:true|1|yes)$')
        }

        $StartConnected = $Enabled
        $CableAttr = $Node.GetAttribute("cable")
        if (![string]::IsNullOrWhiteSpace($CableAttr)) {
            $StartConnected = ($CableAttr -match '^(?i:true|1|yes)$')
        }

        $Mode        = $null
        $ModeDetail  = $null
        $PortForward = @()

        foreach ($Child in $Node.ChildNodes) {
            if ($Child.NodeType -ne [System.Xml.XmlNodeType]::Element) { continue }
            switch ($Child.LocalName) {
                'NAT' {
                    $Mode = 'NAT'
                    foreach ($Forward in $Child.SelectNodes("*[local-name()='Forwarding']")) {
                        $Proto = $Forward.GetAttribute("proto")
                        if ([string]::IsNullOrWhiteSpace($Proto)) { $Proto = $Forward.GetAttribute("protocol") }
                        if ($Proto -eq '0') { $Proto = 'udp' }
                        elseif ($Proto -eq '1') { $Proto = 'tcp' }

                        $HostIp = $Forward.GetAttribute("hostip")
                        if ([string]::IsNullOrWhiteSpace($HostIp)) { $HostIp = '*' }
                        $GuestIp = $Forward.GetAttribute("guestip")
                        if ([string]::IsNullOrWhiteSpace($GuestIp)) { $GuestIp = '*' }

                        $PortForward += "name='$($Forward.GetAttribute('name'))' proto='$Proto' host='${HostIp}:$($Forward.GetAttribute('hostport'))' guest='${GuestIp}:$($Forward.GetAttribute('guestport'))'"
                    }
                }
                'Bridged' {
                    $Mode = 'Bridged'
                    $ModeDetail = $Child.GetAttribute("name")
                }
                'HostOnly' {
                    $Mode = 'HostOnly'
                    $ModeDetail = $Child.GetAttribute("name")
                }
                'InternalNetwork' {
                    $Mode = 'InternalNetwork'
                    $ModeDetail = $Child.GetAttribute("name")
                }
                'NATNetwork' {
                    $Mode = 'NATNetwork'
                    $ModeDetail = $Child.GetAttribute("name")
                }
                'Generic' {
                    $Mode = 'Generic'
                    $ModeDetail = $Child.GetAttribute("driver")
                }
            }
        }

        $ConnectionName = $Mode
        if (![string]::IsNullOrWhiteSpace($ModeDetail)) {
            $ConnectionName = "$Mode ($ModeDetail)"
        }

        $Result += [pscustomobject]@{
            Index           = $Slot
            Enabled         = [bool]$Enabled
            StartConnected  = [bool]$StartConnected
            Mac             = $Node.GetAttribute("MACAddress")
            Model           = $Node.GetAttribute("type")
            VBoxType        = $Node.GetAttribute("type")
            Mode            = $Mode
            ModeDetail      = $ModeDetail
            ConnectionName  = $ConnectionName
            PortForwards    = @($PortForward)
            Source          = 'VBox'
        }
    }

    return $Result
}

# Lee los adaptadores Ethernet estandar (ResourceType 10) de un OVF/OVA.
function Get-OvfNetworkAdapters {
    param([System.Xml.XmlDocument]$Ovf)

    $Result = @()
    $Index = 0

    foreach ($Item in $Ovf.SelectNodes("//*[local-name()='VirtualHardwareSection']/*[local-name()='Item']")) {
        $ResourceTypeNode = $Item.SelectSingleNode("*[local-name()='ResourceType']")
        if ($null -eq $ResourceTypeNode) { continue }
        # ResourceType 10 = adaptador Ethernet.
        if ($ResourceTypeNode.InnerText.Trim() -ne '10') { continue }

        $ConnectionNode = $Item.SelectSingleNode("*[local-name()='Connection']")
        $SubTypeNode    = $Item.SelectSingleNode("*[local-name()='ResourceSubType']")
        $AddressNode    = $Item.SelectSingleNode("*[local-name()='Address']")
        $AutoNode       = $Item.SelectSingleNode("*[local-name()='AutomaticAllocation']")

        $Connection = $null
        if ($null -ne $ConnectionNode) { $Connection = $ConnectionNode.InnerText.Trim() }
        $Model = $null
        if ($null -ne $SubTypeNode) { $Model = $SubTypeNode.InnerText.Trim() }
        $Mac = $null
        if ($null -ne $AddressNode) { $Mac = $AddressNode.InnerText.Trim() }
        $StartConnected = $null
        if ($null -ne $AutoNode) {
            $StartConnected = ($AutoNode.InnerText.Trim() -match '^(?i:true|1|yes)$')
        }

        $Mode = $null
        if (![string]::IsNullOrWhiteSpace($Connection)) {
            $ConnectionKey = ($Connection -replace '\s', '').ToLowerInvariant()
            switch ($ConnectionKey) {
                'nat'             { $Mode = 'NAT' }
                'bridged'         { $Mode = 'Bridged' }
                'hostonly'        { $Mode = 'HostOnly' }
                'host-only'       { $Mode = 'HostOnly' }
                'internal'        { $Mode = 'InternalNetwork' }
                'internalnetwork' { $Mode = 'InternalNetwork' }
                'natnetwork'      { $Mode = 'NATNetwork' }
            }
        }

        $Result += [pscustomobject]@{
            Index           = $Index
            Enabled         = $true
            StartConnected  = $StartConnected
            Mac             = $Mac
            Model           = $Model
            VBoxType        = $null
            Mode            = $Mode
            ModeDetail      = $Connection
            ConnectionName  = $Connection
            PortForwards    = @()
            Source          = 'OVF'
        }
        $Index++
    }

    return $Result
}

# Lee los controladores de almacenamiento estandar (SCSI/SATA) de un OVF.
function Get-OvfStorageTypes {
    param([System.Xml.XmlDocument]$Ovf)

    $Result = @()
    foreach ($Item in $Ovf.SelectNodes("//*[local-name()='VirtualHardwareSection']/*[local-name()='Item']")) {
        $ResourceTypeNode = $Item.SelectSingleNode("*[local-name()='ResourceType']")
        if ($null -eq $ResourceTypeNode) { continue }
        $ResourceType = $ResourceTypeNode.InnerText.Trim()
        # 6 = SCSI, 20 = SATA.
        if ($ResourceType -notin @('6', '20')) { continue }

        $SubTypeNode = $Item.SelectSingleNode("*[local-name()='ResourceSubType']")
        if ($null -ne $SubTypeNode -and ![string]::IsNullOrWhiteSpace($SubTypeNode.InnerText)) {
            $Result += $SubTypeNode.InnerText.Trim()
        }
        elseif ($ResourceType -eq '6') {
            $Result += 'SCSI'
        }
        elseif ($ResourceType -eq '20') {
            $Result += 'SATA'
        }
    }

    return $Result
}

# Traduce VirtualBox OSType a guestOS de VMX.
# IMPORTANTE: el orden importa; los patrones mas especificos van primero.
# Valores canonicos de VMX; anadir aqui nuevos OSType.
function Get-VmwareGuestOS {
    param([string]$VBoxOSType)

    switch -Regex ($VBoxOSType) {
        '^Windows11'          { return "windows11-64" }
        '^Windows10_64'       { return "windows9-64" }
        '^Windows10'          { return "windows9" }
        '^Windows81_64|^Windows8_64' { return "windows8-64" }
        '^Windows81|^Windows8' { return "windows8" }
        '^Windows7_64'        { return "windows7-64" }
        '^Windows7'           { return "windows7" }
        '^Windows2008R2_64|^Windows2008R2' { return "windows7srv-64" }
        '^Windows2008_64'     { return "longhorn-64" }
        '^Windows2008'        { return "longhorn" }
        '^Windows2012R2_64|^Windows2012_64' { return "windows8srv-64" }
        '^Windows2012'        { return "windows8srv-64" }
        '^Windows2016_64|^Windows2016' { return "windows9srv-64" }
        '^Windows2019_64|^Windows2019' { return "windows2019srv-64" }
        '^Windows2022_64|^Windows2022' { return "windows2019srvNext-64" }
        '^Windows2025_64|^Windows2025' { return "windows2022srvNext-64" }
        '^WindowsVista_64'    { return "winVista-64" }
        '^WindowsVista'       { return "winVista" }
        '^WindowsXP_64'       { return "winXPPro-64" }
        '^WindowsXP'          { return "winXPPro" }
        '^Windows2003_64'     { return "winNetStandard-64" }
        '^Windows2003'        { return "winNetStandard" }
        '^Windows2000'        { return "win2000Pro" }
        '^WindowsNT4|^WindowsNT3x|^WindowsNT_64|^WindowsNT' { return "winNT" }
        '^Windows31'          { return "win31" }
        '^Windows95'          { return "win95" }
        '^Windows98'          { return "win98" }
        '^WindowsMe'          { return "winMe" }
        '^DOS'                { return "dos" }
        '^MacOS.*_64$'        { return "darwin-64" }
        '^MacOS'              { return "darwin" }
        '^FreeBSD_64'         { return "freebsd-64" }
        '^FreeBSD'            { return "freebsd" }
        '^Solaris11_64'       { return "solaris11-64" }
        '^Solaris10.*_64|^Solaris_64|^OpenSolaris_64' { return "solaris10-64" }
        '^Solaris10|^Solaris|^OpenSolaris' { return "solaris10" }
        '^Ubuntu.*_64$'       { return "ubuntu-64" }
        '^Ubuntu'             { return "ubuntu" }
        '^Debian.*_64$'       { return "debian10-64" }
        '^Debian'             { return "debian10" }
        '^Fedora.*_64$'       { return "fedora-64" }
        '^Fedora'             { return "fedora" }
        '^RedHat.*_64$|^Oracle.*_64$' { return "rhel7-64" }
        '^RedHat|^Oracle'     { return "rhel7" }
        '^(Linux|ArchLinux|OpenSUSE|Gentoo).*_64$' { return "otherlinux-64" }
        '^Linux'              { return "other26xlinux" }
        '_64$'                { return "other-64" }
        default               { return "other" }
    }
}

# Elige el modelo de NIC segun el guestOS. -NicModel tiene prioridad.
# Tabla de compatibilidad; anadir aqui nuevas familias de SO.
function Get-DefaultNicModel {
    param([string]$GuestOS)

    if ([string]::IsNullOrWhiteSpace($GuestOS)) { return "e1000" }

    switch -Regex ($GuestOS) {
        '^(win31|win95|win98|winme|winnt|dos)' { return "vlance" }
        '^win(xppro|xp)' { return "e1000" }
        '^win2000|^windows2000' { return "e1000" }
        '^winnet|^windows2003' { return "e1000" }
        '^longhorn|^windows2008' { return "e1000" }
        '^winvista|^windowsvista' { return "e1000e" }
        '^windows7' { return "e1000e" }
        '^windows8' { return "e1000e" }
        '^windows9|^windows10' { return "e1000e" }
        '^windows11' { return "e1000e" }
        '^windows2012|^windows2016|^windows2019|^windows2022' { return "e1000e" }
        '(linux|ubuntu|debian|rhel|centos|rocky|alma|fedora|suse|oracle|photon|archlinux)' { return "vmxnet3" }
        '(freebsd|solaris)' { return "e1000" }
        '^darwin' { return "vmxnet3" }
        default { return "e1000" }
    }
}

# Reemplaza o anade una clave del VMX. Rechaza comillas y saltos de linea.
function Set-VmxValue {
    param(
        [string[]]$Lines,
        [string]$Key,
        [string]$Value
    )

    if ($Value -match '[\r\n"]') {
        throw "Valor no valido para $Key."
    }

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

# Devuelve el valor de una clave del VMX o $null si no existe.
function Get-VmxValue {
    param(
        [string[]]$Lines,
        [string]$Key
    )

    $Pattern = '^\s*' + [regex]::Escape($Key) + '\s*=\s*"([^"]*)"'
    $Line = $Lines | Where-Object { $_ -match $Pattern } | Select-Object -First 1
    if ($null -ne $Line -and $Line -match $Pattern) {
        return $Matches[1]
    }
    return $null
}

# Elimina una clave del VMX (por ejemplo address/checkMACAddress).
function Remove-VmxKey {
    param(
        [string[]]$Lines,
        [string]$Key
    )

    $Pattern = '^\s*' + [regex]::Escape($Key) + '\s*='
    $Out = foreach ($Line in $Lines) {
        if ($Line -notmatch $Pattern) { $Line }
    }
    return ,@($Out)
}

# Quita del OVF los <Item> con un ResourceType concreto (sonido, etc.).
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

# Vacia una carpeta de salida antes de reintentar una conversion.
function Clear-OutputFolder {
    param([string]$Path)

    if (!(Test-Path -LiteralPath $Path)) { return }
    Get-ChildItem -LiteralPath $Path -Force | ForEach-Object {
        Remove-Item -LiteralPath $_.FullName -Recurse -Force
    }
}

# Valida el contenido de un OVA antes de extraerlo:
# - sin rutas absolutas, con unidad, '..' ni nombres que empiecen por '-';
# - sin enlaces simbolicos ni duros.
function Test-TarEntriesSafe {
    param(
        [string]$TarPath,
        [string]$Archive
    )

    # 1) Nombres: rechazar rutas que puedan salir del directorio de extraccion.
    $Names = @(& $TarPath -tf $Archive 2>$null)
    if ($LASTEXITCODE -ne 0) {
        throw "No se pudo leer el contenido del OVA con tar.exe."
    }

    foreach ($Name in $Names) {
        if ([string]::IsNullOrWhiteSpace($Name)) { continue }
        if ([System.IO.Path]::IsPathRooted($Name)) {
            throw "El OVA contiene una ruta absoluta no permitida: $Name"
        }
        if ($Name -match '^[A-Za-z]:') {
            throw "El OVA contiene una ruta con unidad no permitida: $Name"
        }
        if ($Name -match '(^|[\\/])\.\.([\\/]|$)') {
            throw "El OVA contiene una ruta con '..' no permitida: $Name"
        }
        if ($Name -match '^-') {
            throw "El OVA contiene un nombre que empieza por '-': $Name"
        }
    }

    # 2) Tipos: rechazar enlaces simbolicos/duros; solo se extraen archivos y carpetas.
    $VerboseLines = @(& $TarPath -tvf $Archive 2>$null)
    if ($LASTEXITCODE -ne 0) {
        throw "No se pudo verificar el tipo de las entradas del OVA."
    }
    foreach ($Line in $VerboseLines) {
        if ($Line -match '^[lh]') {
            throw "El OVA contiene enlaces simbolicos o duros no permitidos."
        }
    }

    return $Names
}

# Lee nombre, SO, red, MAC, firmware y almacenamiento del OVF dentro del OVA.
# tar es opcional: si no esta, devuelve datos vacios y la conversion directa sigue.
function Read-OvaMetadata {
    param([string]$OvaPath)

    $Result = [pscustomobject]@{
        Name            = [System.IO.Path]::GetFileNameWithoutExtension($OvaPath)
        OSType          = $null
        GuestOSHint     = $null
        Firmware        = $null
        NicTypes        = @()
        StorageTypes    = @()
        NetworkAdapters = @()
        UUID            = $null
        Warning         = $null
    }

    if ([string]::IsNullOrWhiteSpace($script:TarExe)) {
        return $Result
    }

    $TempFolder = Join-Path ([System.IO.Path]::GetTempPath()) ("vmconvert_meta_" + [guid]::NewGuid().ToString("N"))
    try {
        New-Item -ItemType Directory -Path $TempFolder -Force | Out-Null

        $Entries = @(Test-TarEntriesSafe -TarPath $script:TarExe -Archive $OvaPath)
        $OvfEntry = $Entries | Where-Object { $_ -match '\.ovf$' -and $_ -notmatch '/$' } | Select-Object -First 1
        if (!$OvfEntry) { throw "El OVA no contiene ningun archivo .ovf." }

        Invoke-External $script:TarExe @("-xf", $OvaPath, "-C", $TempFolder, $OvfEntry) | Out-Null

        # Se extrae solo el OVF a un directorio temporal; los discos no se tocan.
        $OvfFile = Get-ChildItem -LiteralPath $TempFolder -Filter "*.ovf" -File -Recurse | Select-Object -First 1
        if ($null -eq $OvfFile) { throw "No se pudo extraer el OVF del OVA." }

        $Ovf = Read-SafeXmlFile -Path $OvfFile.FullName
        $OvfAdapters = @(Get-OvfNetworkAdapters -Ovf $Ovf)

        # vbox:Machine es la extension propia de las OVAs de VirtualBox.
        $MachineNode = $null
        foreach ($Node in $Ovf.SelectNodes("//*[local-name()='Machine']")) {
            if ($Node.NamespaceURI -eq 'http://www.virtualbox.org/ovf/machine') {
                $MachineNode = $Node
                break
            }
        }
        if ($null -eq $MachineNode) {
            foreach ($Node in $Ovf.SelectNodes("//*[local-name()='Machine']")) {
                if (![string]::IsNullOrWhiteSpace($Node.GetAttribute("OSType")) -and ![string]::IsNullOrWhiteSpace($Node.GetAttribute("uuid"))) {
                    $MachineNode = $Node
                    break
                }
            }
        }

        $NameFromMachine = $false
        if ($null -ne $MachineNode) {
            $MachineName = $MachineNode.GetAttribute("name")
            if (![string]::IsNullOrWhiteSpace($MachineName)) {
                $Result.Name = $MachineName
                $NameFromMachine = $true
            }

            $Result.OSType = $MachineNode.GetAttribute("OSType")
            $Result.UUID   = $MachineNode.GetAttribute("uuid").Trim("{}")

            $FirmwareNode = $MachineNode.SelectSingleNode("*[local-name()='Hardware']/*[local-name()='Firmware']")
            if ($null -ne $FirmwareNode) {
                $FirmwareType = $FirmwareNode.GetAttribute("type")
                if ([string]::IsNullOrWhiteSpace($FirmwareType)) { $FirmwareType = "BIOS" }
                $Result.Firmware = $FirmwareType
            }

            # Fusionar con el OVF estandar para completar modelo/MAC/conexion.
            $VBoxAdapters = @(Get-VBoxNetworkAdapters -MachineNode $MachineNode)
            if ($VBoxAdapters.Count -gt 0) {
                foreach ($Adapter in $VBoxAdapters) {
                    $Match = $OvfAdapters | Where-Object { $_.Index -eq $Adapter.Index } | Select-Object -First 1
                    if ($null -ne $Match) {
                        if ([string]::IsNullOrWhiteSpace($Adapter.Mac) -and ![string]::IsNullOrWhiteSpace($Match.Mac)) { $Adapter.Mac = $Match.Mac }
                        if ([string]::IsNullOrWhiteSpace($Adapter.Model) -and ![string]::IsNullOrWhiteSpace($Match.Model)) { $Adapter.Model = $Match.Model }
                        if ([string]::IsNullOrWhiteSpace($Adapter.ConnectionName) -and ![string]::IsNullOrWhiteSpace($Match.ConnectionName)) { $Adapter.ConnectionName = $Match.ConnectionName }
                    }
                }
                $Result.NetworkAdapters = $VBoxAdapters
            }
            else {
                $Result.NetworkAdapters = $OvfAdapters
            }

            $Result.NicTypes = @(
                $Result.NetworkAdapters |
                    ForEach-Object {
                        if (![string]::IsNullOrWhiteSpace($_.Model)) { $_.Model }
                        elseif (![string]::IsNullOrWhiteSpace($_.VBoxType)) { $_.VBoxType }
                    } |
                    Where-Object { $_ }
            )
            # Controladores actuales; se excluyen los de snapshots.
            $StorageNodes = $MachineNode.SelectNodes("*[local-name()='Hardware']/*[local-name()='StorageControllers']/*[local-name()='StorageController']")
            if ($StorageNodes.Count -eq 0) {
                $StorageNodes = $MachineNode.SelectNodes("*[local-name()='StorageControllers']/*[local-name()='StorageController']")
            }
            $Result.StorageTypes = @(
                $StorageNodes |
                    ForEach-Object { $_.GetAttribute("type") } |
                    Where-Object { $_ }
            )
        }
        else {
            $Result.NetworkAdapters = $OvfAdapters
            $Result.NicTypes = @($OvfAdapters | ForEach-Object { $_.Model } | Where-Object { $_ })
            $Result.StorageTypes = @(Get-OvfStorageTypes -Ovf $Ovf)
        }

        if (!$NameFromMachine) {
            $NameNode = $Ovf.SelectSingleNode("//*[local-name()='VirtualSystem']/*[local-name()='Name']")
            if ($null -ne $NameNode -and ![string]::IsNullOrWhiteSpace($NameNode.InnerText)) {
                $Result.Name = $NameNode.InnerText.Trim()
            }
            else {
                $VirtualSystemNode = $Ovf.SelectSingleNode("//*[local-name()='VirtualSystem']")
                if ($null -ne $VirtualSystemNode) {
                    $IdAttr = $VirtualSystemNode.Attributes | Where-Object { $_.LocalName -eq 'id' } | Select-Object -First 1
                    if ($null -ne $IdAttr -and ![string]::IsNullOrWhiteSpace($IdAttr.Value)) {
                        $Result.Name = $IdAttr.Value
                    }
                }
            }
        }

        if ([string]::IsNullOrWhiteSpace($Result.OSType)) {
            $VboxOsNode = $Ovf.SelectSingleNode("//*[local-name()='OperatingSystemSection']/*[local-name()='OSType']")
            if ($null -ne $VboxOsNode -and ![string]::IsNullOrWhiteSpace($VboxOsNode.InnerText)) {
                $Result.OSType = $VboxOsNode.InnerText.Trim()
            }
        }

        # vmw:osType es un identificador de vSphere. Solo se registra para
        # diagnostico; el guestOS efectivo es el que genera ovftool.
        $OsNode = $Ovf.SelectSingleNode("//*[local-name()='OperatingSystemSection']")
        if ($null -ne $OsNode) {
            $OsTypeAttr = $OsNode.Attributes | Where-Object { $_.LocalName -eq 'osType' } | Select-Object -First 1
            if ($null -ne $OsTypeAttr -and ![string]::IsNullOrWhiteSpace($OsTypeAttr.Value)) {
                $Result.GuestOSHint = $OsTypeAttr.Value
            }
        }

        # El firmware puede venir como <Firmware> o como vmw:Config key="firmware".
        if ([string]::IsNullOrWhiteSpace($Result.Firmware)) {
            $FirmwareNode = $Ovf.SelectSingleNode("//*[local-name()='Firmware']")
            if ($null -ne $FirmwareNode) {
                $FirmwareType = $FirmwareNode.GetAttribute("type")
                if ([string]::IsNullOrWhiteSpace($FirmwareType)) { $FirmwareType = "BIOS" }
                $Result.Firmware = $FirmwareType
            }
        }

        if ([string]::IsNullOrWhiteSpace($Result.Firmware)) {
            foreach ($ConfigNode in $Ovf.SelectNodes("//*[local-name()='Config']")) {
                $KeyAttr = $ConfigNode.Attributes | Where-Object { $_.LocalName -eq 'key' } | Select-Object -First 1
                $ValueAttr = $ConfigNode.Attributes | Where-Object { $_.LocalName -eq 'value' } | Select-Object -First 1
                if ($null -ne $KeyAttr -and $KeyAttr.Value -eq 'firmware' -and $null -ne $ValueAttr) {
                    $Result.Firmware = $ValueAttr.Value
                    break
                }
            }
        }
    }
    catch {
        $Result.Warning = $_.Exception.Message
    }
    finally {
        if (Test-Path -LiteralPath $TempFolder) {
            Remove-Item -LiteralPath $TempFolder -Recurse -Force -ErrorAction SilentlyContinue
        }
    }

    return $Result
}

# Copia al log los warnings de ovftool aunque la conversion sea correcta.
function Write-OvfToolWarnings {
    param([object[]]$Output)

    foreach ($Item in @($Output)) {
        $Text = "$Item"
        if ([string]::IsNullOrWhiteSpace($Text)) { continue }
        if ($Text -match '(?i)warning|error|no support|unsupported|mapped|manifest') {
            Write-Log -NoConsole "OVF Tool: $Text"
        }
    }
}

# Convierte OVA -> VMX en tres fases:
#   1) ovftool normal; 2) --lax; 3) fallback con correccion del OVF.
function Convert-OvaToVmx {
    param(
        [string]$OvaPath,
        [string]$WorkFolder,
        [string]$OutFolder,
        [string]$VmxTarget,
        [string]$HardwareVersion,
        [bool]$AllowUnsafeDeviceRemoval
    )

    $Common  = @("--acceptAllEulas", "--overwrite")
    $Converted         = $false
    $UsedLax           = $false
    $UsedUnsafeRemoval = $false

    # --- 1) Conversion directa -----------------------------
    Write-Log "Probando conversion directa del OVA..."
    try {
        $Output = @(Invoke-External $OVFTool ($Common + @($OvaPath, $VmxTarget)) -StreamOutput)
        Write-OvfToolWarnings $Output
        $Converted = $true
        Write-Log "Conversion directa completada."
    }
    catch {
        Write-Log "La conversion directa ha fallado."
        ($_.Exception.Message -split "`r?`n") | Where-Object { $_.Trim() } | ForEach-Object { Write-Log -NoConsole "    $_" }
    }

    # --- 2) Reintento con --lax ----------------------------
    if (!$Converted) {
        Clear-OutputFolder $OutFolder
        Write-Log "Reintentando con --lax..."
        try {
            $Output = @(Invoke-External $OVFTool ($Common + @("--lax", $OvaPath, $VmxTarget)) -StreamOutput)
            Write-OvfToolWarnings $Output
            $Converted = $true
            $UsedLax   = $true
            Write-Log "Conversion con --lax completada."
        }
        catch {
            Write-Log "El reintento con --lax tambien ha fallado."
            ($_.Exception.Message -split "`r?`n") | Where-Object { $_.Trim() } | ForEach-Object { Write-Log -NoConsole "    $_" }
        }
    }

    # --- 3) Ultimo recurso: corregir el OVF ----------------
    if (!$Converted) {
        if ([string]::IsNullOrWhiteSpace($script:TarExe)) {
            throw "No se puede aplicar el fallback del OVF: tar.exe no esta disponible."
        }

        Write-Log "Fallback: desempaquetando el OVA y corrigiendo el OVF..."

        $ExtractFolder = Join-Path $WorkFolder "ovf"
        if (Test-Path -LiteralPath $ExtractFolder) {
            Remove-Item -LiteralPath $ExtractFolder -Recurse -Force
        }
        New-Item -ItemType Directory -Path $ExtractFolder -Force | Out-Null

        Test-TarEntriesSafe -TarPath $script:TarExe -Archive $OvaPath | Out-Null
        Invoke-External $script:TarExe @("-xf", $OvaPath, "-C", $ExtractFolder) | Out-Null

        $OVFFile = @(Get-ChildItem -LiteralPath $ExtractFolder -Filter "*.ovf" -File -Recurse) | Select-Object -First 1
        if ($null -eq $OVFFile) { throw "El OVA no contiene ningun archivo .ovf." }

        $Utf8NoBom = New-Object System.Text.UTF8Encoding($false)
        $OvfText   = [System.IO.File]::ReadAllText($OVFFile.FullName)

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

        Get-ChildItem -LiteralPath $ExtractFolder -Filter "*.mf" -File -Recurse | ForEach-Object {
            Remove-Item -LiteralPath $_.FullName -Force
        }
        Write-Log "OVF adaptado a $HardwareVersion (manifiesto eliminado si existia)."

        $SafeRemoveTypes = @($UnsupportedTypes)
        $MaxAttempts     = 8

        for ($Attempt = 1; $Attempt -le $MaxAttempts -and -not $Converted; $Attempt++) {
            try {
                $Output = @(Invoke-External $OVFTool ($Common + @($OVFFile.FullName, $VmxTarget)) -StreamOutput)
                Write-OvfToolWarnings $Output
                $Converted = $true
            }
            catch {
                $Msg = $_.Exception.Message
                Write-Log "Intento $Attempt de conversion fallido. Motivo:"
                ($Msg -split "`r?`n") | Where-Object { $_.Trim() } | ForEach-Object { Write-Log -NoConsole "    $_" }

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
            $Output = @(Invoke-External $OVFTool ($Common + @("--lax", $OVFFile.FullName, $VmxTarget)) -StreamOutput)
            Write-OvfToolWarnings $Output
            $Converted = $true
        }
    }

    $VMXFile = Get-ChildItem -LiteralPath $OutFolder -Filter "*.vmx" -File -Recurse | Select-Object -First 1
    if ($null -eq $VMXFile) { throw "OVF Tool no ha generado el archivo VMX." }

    return [pscustomobject]@{
        VMXFile           = $VMXFile
        UsedLax           = $UsedLax
        UsedUnsafeRemoval = $UsedUnsafeRemoval
    }
}

# Aplica al VMX el modo de red, la MAC y startConnected del origen.
# Se mapean solo adaptadores habilitados, en orden, a los ethernetN del VMX.
function Set-SourceNetworkToVmx {
    param(
        [string[]]$Lines,
        [object[]]$SourceAdapters
    )

    $Warnings    = @()
    $PortForwards = @()
    $NatNoticeShown = $false

    if ($null -eq $SourceAdapters -or $SourceAdapters.Count -eq 0) {
        return [pscustomobject]@{
            Lines        = $Lines
            Warnings     = $Warnings
            PortForwards = $PortForwards
        }
    }

    $VmxPrefixes = @(
        $Lines |
            ForEach-Object { if ($_ -match '^\s*(ethernet\d+)\.') { $Matches[1] } } |
            Select-Object -Unique |
            Sort-Object { [int]($_ -replace '^ethernet', '') }
    )

    $Adapters = @($SourceAdapters | Sort-Object Index)
    # Solo los adaptadores habilitados se mapean a ethernetN; ovftool suele omitir los deshabilitados.
    $EnabledAdapters = @($Adapters | Where-Object { $_.Enabled })
    $DisabledAdapters = @($Adapters | Where-Object { !$_.Enabled })

    foreach ($Adapter in $DisabledAdapters) {
        Write-Log "Red origen $($Adapter.Index): deshabilitado en el origen; no se modifica el VMX."
    }

    for ($Position = 0; $Position -lt $EnabledAdapters.Count; $Position++) {
        $Adapter = $EnabledAdapters[$Position]
        if ($Position -ge $VmxPrefixes.Count) {
            $Warnings += "La red de origen tiene mas adaptadores habilitados que el VMX; se omite el adaptador $($Adapter.Index)."
            continue
        }

        $Prefix = $VmxPrefixes[$Position]
        if ($Prefix -ne "ethernet$($Adapter.Index)") {
            Write-Log "Red: adaptador de origen $($Adapter.Index) mapeado a '$Prefix'."
        }

        $OldConnection = Get-VmxValue $Lines "$Prefix.connectionType"
        $OldStart      = Get-VmxValue $Lines "$Prefix.startConnected"
        $OldMac        = Get-VmxValue $Lines "$Prefix.address"
        $OldPresent    = Get-VmxValue $Lines "$Prefix.present"

        if ($OldPresent -eq 'FALSE') {
            $Lines = Set-VmxValue $Lines "$Prefix.present" "TRUE"
            Write-Log "Red ${Prefix}: present FALSE -> TRUE (adaptador habilitado en el origen)."
        }

        # Mapeo de modos VirtualBox/OVF -> connectionType de VMware.
        $AppliedMode = $null
        $ModeWarning = $null
        switch ($Adapter.Mode) {
            'NAT' {
                $AppliedMode = 'nat'
            }
            'Bridged' {
                $AppliedMode = 'bridged'
            }
            'HostOnly' {
                $AppliedMode = 'hostonly'
            }
            'InternalNetwork' {
                $AppliedMode = 'hostonly'
                $ModeWarning = "El origen usa InternalNetwork '$($Adapter.ModeDetail)'; no hay equivalente exacto en VMware. Se aplica host-only."
            }
            'NATNetwork' {
                $AppliedMode = 'nat'
                $ModeWarning = "El origen usa NATNetwork '$($Adapter.ModeDetail)'; no hay equivalente exacto en VMware. Se aplica NAT."
            }
            'Generic' {
                $ModeWarning = "El origen usa una red generica '$($Adapter.ModeDetail)'; no hay equivalente. Se conserva '$OldConnection'."
            }
        }

        if (![string]::IsNullOrWhiteSpace($AppliedMode)) {
            $Lines = Set-VmxValue $Lines "$Prefix.connectionType" $AppliedMode
            Write-Log "Red ${Prefix}: connectionType '$OldConnection' -> '$AppliedMode' (origen: $($Adapter.Mode))."
            if ($Adapter.Source -eq 'VBox' -and $Adapter.Mode -eq 'NAT' -and !$NatNoticeShown) {
                Write-Log "AVISO: la VM usaba NAT de VirtualBox. Si el invitado tenia IP fija en 10.0.2.x, revisa la subred de VMware NAT."
                $NatNoticeShown = $true
            }
        }
        elseif (![string]::IsNullOrWhiteSpace($Adapter.ConnectionName)) {
            Write-Log "Red ${Prefix}: red de origen '$($Adapter.ConnectionName)' sin equivalencia directa; se conserva connectionType '$OldConnection'."
        }

        if ($null -ne $ModeWarning) {
            $Warnings += $ModeWarning
            Write-Log "AVISO: $ModeWarning"
        }

        if ($null -ne $Adapter.StartConnected) {
            $NewStart = if ([bool]$Adapter.StartConnected) { "TRUE" } else { "FALSE" }
            $Lines = Set-VmxValue $Lines "$Prefix.startConnected" $NewStart
            if ($OldStart -ne $NewStart) {
                Write-Log "Red ${Prefix}: startConnected '$OldStart' -> '$NewStart' (origen)."
            }
        }

        # MAC: conservar si existe; si no, dejar que VMware genere una nueva.
        $FormattedMac = Format-MacAddress $Adapter.Mac
        if (![string]::IsNullOrWhiteSpace($FormattedMac)) {
            $Lines = Set-VmxValue $Lines "$Prefix.addressType" "static"
            $Lines = Set-VmxValue $Lines "$Prefix.address" $FormattedMac
            $Lines = Set-VmxValue $Lines "$Prefix.checkMACAddress" "FALSE"
            if ([string]::IsNullOrWhiteSpace($OldMac)) {
                Write-Log "Red ${Prefix}: MAC del origen aplicada '$FormattedMac' (el VMX no tenia MAC previa)."
            }
            else {
                Write-Log "Red ${Prefix}: MAC conservada '$OldMac' -> '$FormattedMac'."
            }
        }
        else {
            $Lines = Remove-VmxKey $Lines "$Prefix.address"
            $Lines = Remove-VmxKey $Lines "$Prefix.checkMACAddress"
            $Lines = Set-VmxValue $Lines "$Prefix.addressType" "generated"
            Write-Log "Red ${Prefix}: la OVA no trae MAC valida; VMware generara una nueva (addressType=generated)."
        }

        $ForwardCount = @($Adapter.PortForwards).Count
        if ($ForwardCount -gt 0) {
            # No se migran al VMX; VMware usa configuracion NAT global del host.
            $PortForwards += @($Adapter.PortForwards | ForEach-Object { "${Prefix}: $_" })
        }
    }

    if ($EnabledAdapters.Count -lt $VmxPrefixes.Count) {
        $ExtraPrefixes = @($VmxPrefixes | Select-Object -Skip $EnabledAdapters.Count)
        Write-Log "Red: el VMX tiene adaptadores sin equivalente en el origen ($($ExtraPrefixes -join ', ')); se conservan."
    }

    return [pscustomobject]@{
        Lines        = $Lines
        Warnings     = $Warnings
        PortForwards = $PortForwards
    }
}

# Detecta XP/2000/2003 con disco SATA y devuelve un aviso; no modifica el VMX.
function Get-LegacySataWarning {
    param(
        [string[]]$Lines,
        [string]$GuestOS
    )

    if ([string]::IsNullOrWhiteSpace($GuestOS)) { return $null }
    if ($GuestOS -notmatch '^(winxppro|winxp|win2000|winnet)') { return $null }

    $SataDisks = @(
        foreach ($Line in $Lines) {
            if ($Line -match '^\s*(sata\d+:\d+)\.deviceType\s*=\s*"disk"') {
                $Matches[1]
            }
        }
    )

    if ($SataDisks.Count -eq 0) { return $null }

    return "Disco(s) SATA en un invitado ${GuestOS}: $($SataDisks -join ', '). Si no arranca con 0x7B, cambia el disco a IDE."
}

# ==========================================================
# AYUDA Y PARAMETROS
# ==========================================================

$ScriptName = Split-Path -Leaf $PSCommandPath
if ([string]::IsNullOrWhiteSpace($ScriptName)) { $ScriptName = 'Convertir-VM.ps1' }

if ($Help) {
    Get-Help $PSCommandPath -Full | Out-Host
    exit 0
}

if ([string]::IsNullOrWhiteSpace($Origen) -or [string]::IsNullOrWhiteSpace($Destino)) {
    Write-Host "Uso: .\$ScriptName -Origen <carpeta .vbox | archivo .ova> -Destino <carpeta> [opciones]"
    Write-Host ""
    Write-Host "Ejemplos:"
    Write-Host "  .\$ScriptName -Origen `"E:\vbox\MiVM.ova`" -Destino `"E:\MVvm\`""
    Write-Host "  .\$ScriptName -Origen `"C:\Users\<usuario>\VirtualBox VMs\MiVM`" -Destino `"E:\MVvm\`""
    Write-Host ""
    Write-Host "Ayuda completa: .\$ScriptName -h   (o -?)"
    exit 1
}

if (![string]::IsNullOrWhiteSpace($NicModel)) {
    $NicModel = $NicModel.ToLowerInvariant()
}

# ==========================================================
# PROCESO
# ==========================================================

try {

    # --- Origen --------------------------------------------
    if (!(Test-Path -LiteralPath $Origen)) {
        throw "El origen no existe: $Origen"
    }

    $OrigenItem = Get-Item -LiteralPath $Origen -Force
    $SourceType = $null
    $VBoxOSType  = $null
    $UUID        = $null
    $VboxFile    = $null
    $MachineNode = $null
    $SourceNetwork = @()
    $OvaMeta = $null

    if ($OrigenItem.PSIsContainer) {
        $SourceType = "VBox"

        $VboxFiles = @(Get-ChildItem -LiteralPath $OrigenItem.FullName -Filter "*.vbox" -File)
        if ($VboxFiles.Count -ne 1) {
            throw "Debe existir exactamente un archivo .vbox en la carpeta de origen. Encontrados: $($VboxFiles.Count)"
        }
        $VboxFile = $VboxFiles[0]

        $Config = Read-SafeXmlFile -Path $VboxFile.FullName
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

        $SourceNetwork = @(Get-VBoxNetworkAdapters -MachineNode $MachineNode)
    }
    elseif ($OrigenItem.Extension -ieq ".ova") {
        $SourceType = "OVA"
    }
    else {
        throw "Tipo de origen no soportado: $Origen. Usa una carpeta con un unico .vbox o un archivo .ova."
    }

    $Origen = $OrigenItem.FullName

    # --- Herramientas --------------------------------------
    $OVFTool = Resolve-OvfToolPath
    if ([string]::IsNullOrWhiteSpace($OVFTool)) {
        throw "No se encuentra ovftool.exe. Se busco en el registro, en PATH y en las rutas conocidas."
    }

    $script:TarExe = Resolve-TarPath

    if ($SourceType -eq "VBox") {
        $VBoxManage = Resolve-VBoxManagePath
        if ([string]::IsNullOrWhiteSpace($VBoxManage)) {
            throw "No se encuentra VBoxManage.exe. Se busco en el registro, en PATH y en las rutas conocidas."
        }
    }

    # --- Destino -------------------------------------------
    New-Item -ItemType Directory -Force -Path $Destino | Out-Null
    $Destino = (Resolve-Path -LiteralPath $Destino).Path

    # --- Metadatos del OVA --------------------------------
    if ($SourceType -eq "OVA") {
        Write-Host "Leyendo metadatos del OVA..."
        $OvaMeta = Read-OvaMetadata -OvaPath $Origen
        $VMName = $OvaMeta.Name
        $VBoxOSType = $OvaMeta.OSType
        $SourceNetwork = @($OvaMeta.NetworkAdapters)

        if ([string]::IsNullOrWhiteSpace($VMName)) {
            $VMName = [System.IO.Path]::GetFileNameWithoutExtension($Origen)
        }
    }

    # --- Nombre seguro y carpeta final ----------------------
    $SafeName = $VMName -replace '[\\/:*?"<>|\[\]]', '_'
    $SafeName = [regex]::Replace($SafeName, '[\x00-\x1F\x7F]', '')
    $SafeName = $SafeName.TrimEnd([char[]]' .')
    if ([string]::IsNullOrWhiteSpace($SafeName)) {
        $SafeName = "VM"
    }

    $MaxNameLength = 80
    if ($SafeName.Length -gt $MaxNameLength) {
        $HashBytes = [System.Security.Cryptography.SHA1]::Create().ComputeHash([System.Text.Encoding]::UTF8.GetBytes($VMName))
        $HashText = ([System.BitConverter]::ToString($HashBytes) -replace '-', '').Substring(0, 8).ToLowerInvariant()
        $Suffix = "_$HashText"
        $SafeName = $SafeName.Substring(0, $MaxNameLength - $Suffix.Length) + $Suffix
    }

    if ($SafeName -match '^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(\..*)?$') {
        $SafeName = "_$SafeName"
    }

    $FinalFolder = Join-Path $Destino $SafeName
    if (Test-Path -LiteralPath $FinalFolder) {
        throw "La carpeta destino ya existe. No se sobrescribira: $FinalFolder"
    }

    # Estructura temporal: Stage\work (OVA + OVF extraido)   Stage\out (salida de ovftool)
    $StageFolder = Join-Path $Destino (".migration_" + [guid]::NewGuid().ToString("N"))
    $WorkFolder  = Join-Path $StageFolder "work"
    $OutFolder   = Join-Path $StageFolder "out"
    New-Item -ItemType Directory -Path $WorkFolder, $OutFolder -Force | Out-Null

    $script:StageFolder = $StageFolder
    $script:LogFile = Join-Path $StageFolder "conversion.log"

    # --- Cabecera del log ----------------------------------
    Write-Log "INICIO DE CONVERSION"
    Write-Log "Script version: $ScriptVersion"
    Write-Log "Tipo de origen: $SourceType"
    Write-Log "Maquina: $VMName"
    Write-Log "Origen: $Origen"
    Write-Log "Destino: $FinalFolder"
    if ($SourceType -eq "VBox") {
        Write-Log "UUID: $UUID"
    }
    Write-Log "OVF Tool: $OVFTool"
    if (![string]::IsNullOrWhiteSpace($VBoxManage)) { Write-Log "VirtualBox: $VBoxManage" }
    if (![string]::IsNullOrWhiteSpace($script:TarExe)) {
        Write-Log "tar: $($script:TarExe)"
    }
    else {
        Write-Log "AVISO: tar.exe no encontrado. No se leeran metadatos del OVA ni se podra aplicar el fallback del OVF; la conversion directa con ovftool seguira funcionando."
    }
    Write-Log "Hardware VMware objetivo: $HardwareVersion"
    Write-Log "Adaptador de red solicitado: $NicModel"
    if ($AllowUnsafeDeviceRemoval) {
        Write-Log "AVISO: -AllowUnsafeDeviceRemoval activo; se pueden eliminar controladores o dispositivos esenciales."
    }
    if ($OvaMeta -and $OvaMeta.Warning) {
        Write-Log "AVISO: no se pudieron leer todos los metadatos del OVA: $($OvaMeta.Warning)"
    }

    if ($SourceNetwork.Count -gt 0) {
        foreach ($Adapter in @($SourceNetwork | Sort-Object Index)) {
            $SourceMac = Format-MacAddress $Adapter.Mac
            if ([string]::IsNullOrWhiteSpace($SourceMac)) { $SourceMac = '(sin MAC)' }
            Write-Log "Red origen $($Adapter.Index): modo='$($Adapter.Mode)' detalle='$($Adapter.ModeDetail)' MAC='$SourceMac' modelo='$($Adapter.Model)' enabled=$($Adapter.Enabled) start=$($Adapter.StartConnected) forwards=$(@($Adapter.PortForwards).Count)"
            foreach ($Forward in @($Adapter.PortForwards)) {
                Write-Log "  Reenvio NAT origen: $Forward"
            }
        }
    }

    $IsEFI = $false
    $VirtioNicLines = @()
    $VirtioStorageLines = @()
    $NvmeLines = @()

    if ($SourceType -eq "VBox") {
        # --- Registro y estado -----------------------------
        $RegisteredVMs = @(Invoke-External $VBoxManage @("list", "vms"))

        $Registered = $false
        foreach ($Entry in $RegisteredVMs) {
            if ($Entry -match '\{(?<id>[0-9a-fA-F-]{36})\}' -and $Matches.id -eq $UUID) {
                $Registered = $true
                break
            }
        }
        if (!$Registered) {
            throw "La maquina no esta registrada en VirtualBox. Registrala antes de continuar."
        }

        $Info = @(Invoke-External $VBoxManage @("showvminfo", $UUID, "--machinereadable"))

        $CfgLine = $Info | Where-Object { $_ -match '^CfgFile\s*=' } | Select-Object -First 1
        if ($CfgLine -and $CfgLine -match '^CfgFile\s*=\s*"([^"]+)"\s*$') {
            $CfgPath = $Matches[1]
            if ([System.IO.Path]::GetFullPath($CfgPath) -ne [System.IO.Path]::GetFullPath($VboxFile.FullName)) {
                throw "La VM registrada con UUID $UUID usa otro archivo de configuracion: $CfgPath. El .vbox de Origen es: $($VboxFile.FullName). Registra la carpeta correcta o usa el .vbox registrado."
            }
        }

        $SnapshotLines = @($Info | Where-Object { $_ -match '^SnapshotName' })
        if ($SnapshotLines.Count -gt 0) {
            Write-Log "AVISO: la VM tiene snapshots ($($SnapshotLines.Count)). Solo se exporta el estado actual; las snapshots no se conservan."
        }

        $VirtioNicLines = @($Info | Where-Object { $_ -match '^nictype\d+="[^"]*virtio[^"]*"' })
        if ($VirtioNicLines.Count -gt 0) {
            Write-Log "AVISO: la VM usa adaptador(es) de red virtio: $($VirtioNicLines -join ', '). VMware no los soporta; se sustituira el adaptador de red."
        }

        $VirtioStorageLines = @($Info | Where-Object { $_ -match '^storagecontrollertype\d+="[^"]*virtio[^"]*"' })
        if ($VirtioStorageLines.Count -gt 0) {
            Write-Log "AVISO: la VM usa controlador(es) de disco virtio: $($VirtioStorageLines -join ', '). VMware no los soporta; conviene cambiarlos a SATA/LSI Logic en VirtualBox."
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

        $Firmware = ($Info | Where-Object { $_ -match '^firmware=' } | Select-Object -First 1)
        $IsEFI = ($Firmware -match 'EFI')
        Write-Log "Firmware: $(if ($IsEFI) { 'EFI' } else { 'BIOS' })"

        $Info | Where-Object { $_ -match '^(nic\d+|nictype\d+|storagecontrollername\d+|storagecontrollertype\d+|ostype)=' -and $_ -notmatch '="none"' } |
            ForEach-Object { Write-Log "  VBox: $_" }

        # --- 1) Exportar a OVA -----------------------------
        $OVA = Join-Path $WorkFolder "$SafeName.ova"
        Write-Log "Exportando VirtualBox a OVA..."
        Invoke-External $VBoxManage @("export", $UUID, "--output=$OVA") -StreamOutput | Out-Null

        if (!(Test-Path -LiteralPath $OVA) -or (Get-Item -LiteralPath $OVA).Length -eq 0) {
            throw "El archivo OVA no se ha generado correctamente."
        }
        Write-Log "Exportacion OVA completada."
    }
    else {
        # --- Origen OVA directo ----------------------------
        $OVA = $Origen
        Write-Log "Origen OVA: no se necesita VirtualBox."

        if (![string]::IsNullOrWhiteSpace($VBoxOSType)) {
            Write-Log "VirtualBox OSType: $VBoxOSType"
        }
        if ($OvaMeta -and ![string]::IsNullOrWhiteSpace($OvaMeta.GuestOSHint)) {
            Write-Log "OVF vmw:osType: $($OvaMeta.GuestOSHint) (solo informativo; se conserva el guestOS de ovftool)."
        }
        if ($OvaMeta -and ![string]::IsNullOrWhiteSpace($OvaMeta.Firmware)) {
            Write-Log "Firmware: $($OvaMeta.Firmware)"
        }
        if ($OvaMeta -and $OvaMeta.NicTypes.Count -gt 0) {
            Write-Log "Adaptadores de red origen: $($OvaMeta.NicTypes -join ', ')"
        }
        if ($OvaMeta -and $OvaMeta.StorageTypes.Count -gt 0) {
            Write-Log "Controladores de almacenamiento: $($OvaMeta.StorageTypes -join ', ')"
        }

        $VirtioNicLines = @($OvaMeta.NicTypes | Where-Object { $_ -match '(?i)virtio' } | ForEach-Object { "nic: $_" })
        if ($VirtioNicLines.Count -gt 0) {
            Write-Log "AVISO: la VM usa adaptador(es) de red virtio: $($VirtioNicLines -join ', '). VMware no los soporta; se sustituira el adaptador de red."
        }

        $VirtioStorageLines = @($OvaMeta.StorageTypes | Where-Object { $_ -match '(?i)virtio' } | ForEach-Object { "storage: $_" })
        if ($VirtioStorageLines.Count -gt 0) {
            Write-Log "AVISO: la VM usa controlador(es) de disco virtio: $($VirtioStorageLines -join ', '). VMware no los soporta; conviene cambiarlos a SATA/LSI Logic en VirtualBox."
        }

        $NvmeLines = @($OvaMeta.StorageTypes | Where-Object { $_ -match '(?i)nvme' } | ForEach-Object { "storage: $_" })
        if ($NvmeLines.Count -gt 0) {
            Write-Log "AVISO: la VM usa controlador(es) NVMe: $($NvmeLines -join ', '). Puede fallar o requerir ajuste manual."
        }

        if ($OvaMeta.Firmware -match '(?i)efi') {
            $IsEFI = $true
        }
    }

    # --- guestOS -------------------------------------------
    if (![string]::IsNullOrWhiteSpace($GuestOS)) {
        if ($GuestOS -notmatch '^[A-Za-z0-9._-]+$') {
            throw "Valor -GuestOS no valido: $GuestOS"
        }
    }
    elseif (![string]::IsNullOrWhiteSpace($VBoxOSType)) {
        $MappedGuestOS = Get-VmwareGuestOS $VBoxOSType
        if (![string]::IsNullOrWhiteSpace($MappedGuestOS) -and $MappedGuestOS -notmatch '^other') {
            $GuestOS = $MappedGuestOS
            Write-Log "guestOS deducido de VirtualBox OSType '$VBoxOSType': '$GuestOS'."
        }
        else {
            Write-Log "AVISO: VirtualBox OSType '$VBoxOSType' no tiene un mapeo especifico; se conserva el guestOS de ovftool."
        }
    }

    # --- 2) Convertir el OVA a VMX -------------------------
    $VMXTarget = Join-Path $OutFolder "$SafeName.vmx"
    Write-Log "Convirtiendo OVA a formato VMware..."
    $Conversion = Convert-OvaToVmx -OvaPath $OVA -WorkFolder $WorkFolder -OutFolder $OutFolder `
        -VmxTarget $VMXTarget -HardwareVersion $HardwareVersion -AllowUnsafeDeviceRemoval ([bool]$AllowUnsafeDeviceRemoval)
    $VMXFile = $Conversion.VMXFile
    $UsedLax = $Conversion.UsedLax
    $UsedUnsafeRemoval = $Conversion.UsedUnsafeRemoval

    $VMDKFiles = @(Get-ChildItem -LiteralPath $VMXFile.DirectoryName -Filter "*.vmdk" -File -Recurse)
    if ($VMDKFiles.Count -eq 0) { throw "No se han encontrado discos VMDK." }

    Write-Log "VMX encontrado: $($VMXFile.Name)"
    Write-Log "Discos VMDK encontrados: $($VMDKFiles.Count)"

    # --- 3) Ajustes finales del VMX ------------------------
    $VmxLines = [System.IO.File]::ReadAllLines($VMXFile.FullName)
    $Utf8NoBom = New-Object System.Text.UTF8Encoding($false)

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

    $CurrentGuestOS = Get-VmxValue $VmxLines "guestOS"
    if ((Get-VmxValue $VmxLines "firmware") -match '(?i)efi') {
        $IsEFI = $true
    }

    if (![string]::IsNullOrWhiteSpace($GuestOS)) {
        $VmxLines = Set-VmxValue $VmxLines "guestOS" $GuestOS
        Write-Log "guestOS fijado a '$GuestOS' (ovftool habia puesto '$CurrentGuestOS')."
    }
    else {
        Write-Log "guestOS no modificado; se conserva el de ovftool: '$CurrentGuestOS'."
    }

    $EffectiveGuestOS = if (![string]::IsNullOrWhiteSpace($GuestOS)) { $GuestOS } else { $CurrentGuestOS }

    $HwNumber = $HardwareVersion -replace '^vmx-', ''
    $OldHw = Get-VmxValue $VmxLines "virtualhw.version"
    $VmxLines = Set-VmxValue $VmxLines "virtualhw.version" $HwNumber
    Write-Log "virtualhw.version: '$OldHw' -> '$HwNumber'."

    if ($IsEFI) {
        $VmxLines = Set-VmxValue $VmxLines "firmware" "efi"
        Write-Log "firmware = efi (la VM original usaba EFI)."
    }

    $CdPrefixes = @(
        $VmxLines |
            Where-Object { $_ -match '^\s*((?:sata|ide|scsi|nvme)\d+:\d+)\.deviceType\s*=\s*"(?:atapi-cdrom|cdrom-raw|cdrom-image)"' } |
            ForEach-Object { $Matches[1] }
    )
    foreach ($p in $CdPrefixes) {
        $VmxLines = Set-VmxValue $VmxLines "$p.startConnected" "FALSE"
        Write-Log "Unidad CD/DVD $p configurada para no conectarse al arrancar."
    }

    # --- NIC model -----------------------------------------
    $NicPrefixes = @(
        $VmxLines |
            ForEach-Object {
                if ($_ -match '^\s*(ethernet\d+)\.') { $Matches[1] }
            } |
            Select-Object -Unique
    )

    if ($NicPrefixes.Count -eq 0) {
        Write-Log "AVISO: el VMX no contiene adaptadores ethernet."
    }
    else {
        if ($NicModel -ne 'auto') {
            $AppliedNic = $NicModel
            $NicReason  = "forzado por -NicModel"
        }
        else {
            $GuestForNic = if (![string]::IsNullOrWhiteSpace($EffectiveGuestOS)) { $EffectiveGuestOS } else { $null }
            $AppliedNic  = Get-DefaultNicModel $GuestForNic
            if ([string]::IsNullOrWhiteSpace($GuestForNic)) {
                $NicReason = "auto, SO no detectado (predeterminado)"
            }
            else {
                $NicReason = "auto, guestOS '$GuestForNic'"
            }
        }

        foreach ($p in $NicPrefixes) {
            $OldNic = Get-VmxValue $VmxLines "$p.virtualDev"
            $VmxLines = Set-VmxValue $VmxLines "$p.virtualDev" $AppliedNic
            $ConnType = Get-VmxValue $VmxLines "$p.connectionType"
            $StartConnected = Get-VmxValue $VmxLines "$p.startConnected"
            Write-Log "Red ${p}: virtualDev '$OldNic' -> '$AppliedNic' ($NicReason); connectionType='$ConnType', startConnected='$StartConnected'."
        }
    }

    # --- Red de origen (modo, MAC, conexion) ---------------
    $NetworkResult = Set-SourceNetworkToVmx -Lines $VmxLines -SourceAdapters $SourceNetwork
    $VmxLines = $NetworkResult.Lines
    $NetworkWarnings = @($NetworkResult.Warnings)
    $NetworkPortForwards = @($NetworkResult.PortForwards)

    if ($SourceNetwork.Count -eq 0) {
        Write-Log "AVISO: no hay datos de red del origen; se conserva la configuracion de red de ovftool."
    }

    # --- SATA/AHCI en invitados antiguos --------------------
    $LegacySataWarning = Get-LegacySataWarning -Lines $VmxLines -GuestOS $EffectiveGuestOS
    if (![string]::IsNullOrWhiteSpace($LegacySataWarning)) {
        Write-Log "AVISO: $LegacySataWarning"
    }

    [System.IO.File]::WriteAllLines($VMXFile.FullName, $VmxLines, $Utf8NoBom)
    Write-Log "VMX actualizado (copia del original: $($VMXFile.Name).orig)."

    # --- 4) Finalizar --------------------------------------
    if ($KeepOVA) {
        Copy-Item -LiteralPath $OVA -Destination $VMXFile.DirectoryName
        Write-Log "OVA conservado por solicitud del usuario."
    }

    Write-Log "VALIDACION COMPLETADA."

    Move-Item -LiteralPath $VMXFile.DirectoryName -Destination $FinalFolder

    Write-Log "CONVERSION CORRECTA."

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

    $SafeVmName = Get-SafeText $VMName
    Write-Host ""
    Write-Host "CONVERSION FINALIZADA CORRECTAMENTE" -ForegroundColor Green
    Write-Host "Version: $ScriptVersion"
    Write-Host "Maquina: $SafeVmName"
    Write-Host "VMX: $(Join-Path $FinalFolder $VMXFile.Name)"
    Write-Host "Destino: $FinalFolder"
    if ($LogCopied) {
        Write-Host "Log: $(Join-Path $FinalFolder 'conversion.log')"
    }
    else {
        Write-Host "Log temporal: $script:LogFile"
    }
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
    if ($VirtioNicLines.Count -gt 0) {
        Write-Host " AVISO: se detectaron adaptadores de red virtio; si no hay red, revisa el adaptador y reinstala VMware Tools." -ForegroundColor Yellow
    }
    if ($VirtioStorageLines.Count -gt 0) {
        Write-Host " AVISO: se detectaron controladores de disco virtio; VMware no los soporta. Revisa el arranque y el controlador de disco." -ForegroundColor Yellow
    }
    if ($NvmeLines.Count -gt 0) {
        Write-Host " AVISO: se detecto controlador NVMe; revisa el arranque y el controlador de disco." -ForegroundColor Yellow
    }
    if (![string]::IsNullOrWhiteSpace($LegacySataWarning)) {
        Write-Host ""
        Write-Host " AVISO: $(Get-SafeText $LegacySataWarning)" -ForegroundColor Yellow
    }
    foreach ($Warning in $NetworkWarnings) {
        Write-Host " AVISO: $(Get-SafeText $Warning)" -ForegroundColor Yellow
    }
    if ($NetworkPortForwards.Count -gt 0) {
        Write-Host ""
        Write-Host " AVISO: la VM usaba NAT con reenvio de puertos. VMware no migra esas reglas; hay que recrearlas en la configuracion NAT de Workstation." -ForegroundColor Yellow
        foreach ($Forward in $NetworkPortForwards) {
            Write-Host "   $(Get-SafeText $Forward)" -ForegroundColor Yellow
        }
    }
}
catch {
    Stop-WithError $_.Exception.Message
}
