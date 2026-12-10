# Convertir-VM.ps1

Script de PowerShell para convertir una máquina virtual de VirtualBox o un archivo OVA a formato VMware (VMX), pensado para VMware Workstation.

- Acepta una carpeta de VirtualBox con un `.vbox` registrado o un archivo `.ova` de VirtualBox/VMware.
- Conserva los datos de red que existan en el origen: modo, MAC y `startConnected`.
- Ajusta el VMX resultante: `guestOS`, versión de hardware, firmware, CD/DVD y adaptador de red.
- No añade argumentos nuevos respecto a la versión acordada.

---

## Requisitos

| Componente | Obligatorio | Notas |
|---|---|---|
| Windows PowerShell | Sí | 5.1 o superior. |
| VMware OVF Tool (`ovftool.exe`) | Sí | Se busca en el registro, en `PATH` y en rutas conocidas. |
| VirtualBox (`VBoxManage.exe`) | Solo si el origen es una carpeta `.vbox` | La VM debe estar registrada y apagada. |
| `tar.exe` | No | Se usa para leer metadatos del OVA y para el fallback del OVF. La conversión directa con `ovftool` no lo necesita. |
| VMware Workstation | Para abrir la VM | El VMX se genera para Workstation/ESXi con la versión de hardware indicada. |

La ruta de las herramientas se obtiene, por orden, de:

1. Registro de Windows.
2. `PATH`.
3. Rutas de instalación conocidas.

---

## Uso

```powershell
.\Convertir-VM.ps1 -Origen "E:\vbox\WindowsXPSP332bit(ForusCoslada).ova" -Destino "E:\MVvm\"
```

Origen de VirtualBox en carpeta:

```powershell
.\Convertir-VM.ps1 -Origen "C:\Users\<usuario>\VirtualBox VMs\MiVM" -Destino "E:\MVvm\"
```

Forzar un adaptador de red concreto:

```powershell
.\Convertir-VM.ps1 -Origen "E:\vbox\MiVM.ova" -Destino "E:\MVvm\" -NicModel e1000
```

Forzar el `guestOS`:

```powershell
.\Convertir-VM.ps1 -Origen "E:\vbox\OVAdeVMware.ova" -Destino "E:\MVvm\" -GuestOS windows10-64
```

Conservar el OVA en la carpeta final:

```powershell
.\Convertir-VM.ps1 -Origen "E:\vbox\MiVM.ova" -Destino "E:\MVvm\" -KeepOVA
```

Ayuda:

```powershell
.\Convertir-VM.ps1 -h
.\Convertir-VM.ps1 -?
Get-Help .\Convertir-VM.ps1 -Full
```

> `--help` no es un parámetro de PowerShell; usa `-h`, `-Help` o `-?`.

> Si renombras el script, ajusta el nombre en los ejemplos; la cabecera de `Get-Help` y el mensaje de uso usan el nombre real del archivo.

---

## Parámetros

| Parámetro | Descripción |
|---|---|
| `-Origen` | Carpeta con un único `.vbox` o archivo `.ova`. |
| `-Destino` | Carpeta donde se creará la VM convertida. |
| `-HardwareVersion` | Versión de hardware VMware. Por defecto `vmx-19`. |
| `-GuestOS` | `guestOS` de VMware. Si se omite, se deduce del origen. |
| `-NicModel` | `auto`, `e1000`, `e1000e`, `vmxnet3` o `vlance`. Por defecto `auto`. |
| `-KeepOVA` | Copia el OVA (generado o de origen) a la carpeta final. |
| `-AllowUnsafeDeviceRemoval` | Permite eliminar dispositivos rechazados por `ovftool`, incluidos posibles controladores. |
| `-Help` | Muestra la ayuda. |

### `-NicModel auto`

| Invitado | Adaptador |
|---|---|
| DOS / 95 / 98 / ME / NT | `vlance` |
| XP / 2000 / 2003 / 2008 | `e1000` |
| Vista / 7 / 8 / 10 / 11 | `e1000e` |
| Server 2012 / 2016 / 2019 / 2022 | `e1000e` |
| Linux | `vmxnet3` |
| FreeBSD / Solaris | `e1000` |
| Otros o no detectado | `e1000` |

`-NicModel` siempre tiene prioridad sobre la tabla.

---

## Flujo de conversión

1. Se leen los metadatos del origen: nombre, SO, red, MAC, firmware y almacenamiento.
2. Si el origen es una carpeta `.vbox`, se exporta a OVA con `VBoxManage`.
3. Se intenta `ovftool` normal.
4. Si falla, se reintenta con `--lax`.
5. Si también falla, se desempaqueta el OVA, se corrige el OVF y se reintenta.
6. Se ajusta el VMX final.
7. Se mueve la VM a `Destino` y se copia el log.

La VM **no se arranca** durante la conversión.

---

## Red

### Modo de conexión

| Origen | VMware |
|---|---|
| NAT de VirtualBox | `nat` |
| Bridged de VirtualBox | `bridged` |
| HostOnly de VirtualBox | `hostonly` |
| InternalNetwork de VirtualBox | `hostonly` (aproximado; se avisa) |
| NATNetwork de VirtualBox | `nat` (aproximado; se avisa) |
| Portgroup de una OVA de VMware | Se conserva lo que decide `ovftool` (normalmente `bridged`) |
| Red desconocida | Se conserva lo de `ovftool` y se registra |

`startConnected` se toma del origen.

### MAC

- Si la OVA contiene una MAC (`vbox:Machine` o `rasd:Address`), se conserva como MAC estática.
- Se añade `checkMACAddress = "FALSE"` para que Workstation no la rechace.
- Si no hay MAC válida, se deja `addressType = "generated"` y VMware genera una nueva.

### Limitaciones de red

- Los **reenvíos de puertos NAT de VirtualBox no se migran**. Se registran en el log y se avisa; hay que recrearlos en la configuración NAT de Workstation.
- Una **IP fija en la red NAT de VirtualBox** (`10.0.2.x`) puede no ser válida en la subred NAT de VMware. Usa DHCP o ajusta la IP del invitado.
- Un **portgroup de vSphere** de una OVA de VMware no tiene equivalencia exacta en Workstation.
- Si el invitado tenía reservas DHCP o reglas basadas en la MAC, revisa que la MAC conservada sea la esperada.

---

## Ajustes del VMX

- `guestOS`:
  - OVAs de VirtualBox: se traduce el `OSType` de VirtualBox a `guestOS` de VMX.
  - OVAs de VMware: se conserva el `guestOS` que genera `ovftool`; no se escribe el `vmw:osType` de vSphere directamente.
  - Si el `OSType` no tiene un mapeo específico, no se sobrescribe con `other`.
- `virtualhw.version` se ajusta a `-HardwareVersion`.
- `firmware = "efi"` si el origen era EFI.
- Las unidades CD/DVD se dejan desconectadas al arrancar.
- La NIC se ajusta según `-NicModel` o la tabla automática.
- Se aplican modo de red, MAC y `startConnected` del origen.
- Se valida que los discos VMDK existan y estén dentro de la carpeta de la VM.

---

## Log, temporales y códigos de salida

- Log final: `<Destino>\<VM>\conversion.log`
- Temporales: `<Destino>\.migration_<guid>`
  - Si la conversión falla, se conservan para diagnóstico.
  - Si termina bien, se eliminan.
- Copia del VMX original: `<VM>.vmx.orig`
- Códigos de salida:
  - `0`: conversión correcta o ayuda mostrada.
  - `1`: error de validación o de conversión.

---

## Problemas frecuentes

### “La máquina arranca pero no tiene red”

1. Revisa en `conversion.log`:
   ```text
   Red ethernet0: virtualDev '...' -> '...'; connectionType='...'
   ```
2. Comprueba que el modo de red sea el esperado (`nat`, `bridged`, `hostonly`).
3. Si el invitado usaba NAT con IP fija en `10.0.2.x`, cámbiala a DHCP o a la subred de VMware NAT.
4. Si el invitado es antiguo, prueba `-NicModel e1000` o `-NicModel vlance`.
5. Si el invitado es moderno y usabas `vmxnet3`, instala VMware Tools.
6. Revisa la MAC y las reservas DHCP.

### Windows XP no arranca y muestra `0x7B`

El script solo avisa si detecta un disco SATA en XP/2000/2003. Si aparece `0x7B`:

1. Abre el `.vmx`.
2. Cambia el disco de SATA a IDE, o
3. Cambia el controlador a IDE en la configuración de la VM antes de arrancar.

### EFI no arranca

- La NVRAM y las entradas de arranque EFI no se migran.
- Si no arranca, repara el arranque EFI con `bcdboot`.
- Windows 11 puede requerir vTPM/Secure Boot.
- BitLocker puede pedir la clave de recuperación.

### Aviso de virtio o NVMe

- VMware no soporta dispositivos virtio de VirtualBox.
- NVMe puede requerir ajustes.
- Cambia el controlador a SATA/LSI Logic en VirtualBox, vuelve a exportar y repite la conversión.

### `ovftool` falla con “Unsupported hardware family”

El script reintenta automáticamente con `--lax` y, si es necesario, corrige el OVF. No suele requerir acción manual.

### No se encuentra `ovftool.exe` o `VBoxManage.exe`

- Revisa el log: muestra la ruta encontrada.
- Comprueba que las herramientas están instaladas.
- Si están en una ruta no estándar, añade su carpeta al `PATH` o revisa el registro.

### Error de execution policy al ejecutar el script

```powershell
powershell -ExecutionPolicy Bypass -File .\Convertir-VM.ps1 -Origen "..." -Destino "..."
```

O para la sesión actual:

```powershell
Set-ExecutionPolicy -Scope Process Bypass
```

---

## Seguridad

- El script extrae el OVA y ejecuta herramientas externas (`ovftool`, `VBoxManage`, `tar`).
- Usa OVAs de confianza.
- La lectura XML prohíbe DTD y entidades externas.
- La extracción de `tar` rechaza rutas absolutas, `..`, nombres que empiezan por `-` y enlaces simbólicos/duros.
- El `guestOS` se valida antes de escribirlo en el VMX.

---

## Versión

- Versión del script: `2.0`
- Fecha: `2026-12-10`
- Probado con VirtualBox 7.2.8 y OVF Tool 9.1.2.
- La ayuda integrada se actualiza con el propio script:
  ```powershell
  Get-Help .\Convertir-VM.ps1 -Full
  ```
