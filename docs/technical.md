# Technical Deep-Dive: System Inventory Collector

This document provides a detailed explanation of the technical implementations, data collection methodologies, and architectural decisions within the System Inventory Collector application.

## Data Collection Mechanisms

The `SystemInfo` class is the core component for gathering system data. It leverages several Windows-specific APIs and Python libraries.

### Windows Management Instrumentation (WMI)

WMI is extensively used to query hardware and system configuration details. The `wmi` Python library acts as a wrapper around the COM API for WMI. Different WMI namespaces are accessed for specific types of information.

**General WMI Queries (`root\\CIMV2`):**
Most hardware details like CPU, RAM, BIOS, Motherboard, GPU, Printers, and Input Devices are retrieved from the default `root\\CIMV2` namespace.

```python
import wmi

class SystemInfo:
    def __init__(self):
        self.wmi = wmi.WMI()
        self.data = {}

    def collect_cpu(self):
        try:
            cpu = self.wmi.Win32_Processor()[0]
            self.data["مدل CPU"] = cpu.Name.strip()
            self.data["تعداد هسته فیزیکی"] = cpu.NumberOfCores
            # ...
        except:
            pass
```
The `get_value` helper method provides safe access to WMI object attributes:
```python
class SystemInfo:
    # ...
    def get_value(self, items, attr):
        return getattr(items[0], attr, "نامشخص") if items else "نامشخص"
```

**Security Center WMI (`root\\SecurityCenter2`):**
Antivirus information, particularly for detailed status and Kaspersky detection, requires querying the `root\\SecurityCenter2` namespace. This namespace provides information about security products installed on the system.

```python
import wmi

class SystemInfo:
    # ...
    def collect_antivirus(self):
        try:
            security = wmi.WMI(namespace="root\\SecurityCenter2")
            avs = security.AntiVirusProduct()
            if avs:
                av = avs[0]
                self.data["آنتی ویروس"] = av.displayName
                # ...
                kaspersky = [a for a in avs if "kaspersky" in a.displayName.lower()]
                self.data["کسپرسکی نصب است؟"] = "بله" if kaspersky else "خیر"
                if kaspersky:
                    self.data["کسپرسکی آپدیت است؟"] = "بله" if kaspersky[0].productState & 0x10 else "خیر"
            # ...
        except:
            self.data["آنتی ویروس"] = "نامشخص"
```
The `productState & 0x10` check is a specific WMI flag for Kaspersky's update status.

**Storage Management WMI (`root\\Microsoft\\Windows\\Storage`):**
To differentiate between HDD and SSD drives, the `MSFT_PhysicalDisk` class within the `root\\Microsoft\\Windows\\Storage` namespace is used, as `Win32_DiskDrive` does not reliably provide this information.

```python
import wmi

class SystemInfo:
    # ...
    def collect_disks(self):
        try:
            storage = wmi.WMI(namespace='root\\Microsoft\\Windows\\Storage')
            types = []
            for disk in storage.MSFT_PhysicalDisk():
                media = disk.MediaType
                if media == 3: # 3 for HDD
                    types.append(f"{disk.FriendlyName}: HDD")
                elif media == 4: # 4 for SSD
                    types.append(f"{disk.FriendlyName}: SSD")
                # ...
            self.data["نوع دیسک"] = ', '.join(types) if types else "نامشخص"
        except:
            self.data["نوع دیسک"] = "نامشخص"
        # ... further psutil disk usage collection
```

### Windows Registry Access (`winreg`)

Proxy settings are retrieved directly from the Windows Registry, specifically from the `HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Internet Settings` path.

```python
import winreg

class SystemInfo:
    # ...
    def collect_proxy(self):
        try:
            reg_path = r"Software\Microsoft\Windows\CurrentVersion\Internet Settings"
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, reg_path) as key:
                proxy_enabled = winreg.QueryValueEx(key, "ProxyEnable")[0]
                proxy_server = winreg.QueryValueEx(key, "ProxyServer")[0] if proxy_enabled else ""
                self.data["پراکسی فعال است؟"] = "بله" if proxy_enabled else "خیر"
                self.data["تنظیم پراکسی"] = proxy_server if proxy_server else "نامشخص"
        except:
            self.data["پراکسی فعال است؟"] = "نامشخص"
```

### PowerShell Integration (`subprocess`)

Listing installed programs is reliably achieved by invoking a PowerShell command using Python's `subprocess` module. This queries the `HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall` registry hive, which is where most MSI and other installers register their programs.

```python
import subprocess

class SystemInfo:
    # ...
    def collect_programs(self):
        try:
            output = subprocess.check_output(
                'powershell "Get-ItemProperty HKLM:\\Software\\Microsoft\\Windows\\CurrentVersion\\Uninstall\\* | Select-Object DisplayName"',
                shell=True, text=True, encoding='utf-8'
            )
            programs = [line.strip() for line in output.splitlines() if line.strip() and "DisplayName" not in line]
            self.data["برنامه‌های نصب‌شده"] = ', '.join(programs) if programs else "یافت نشد"
        except:
            self.data["برنامه‌های نصب‌شده"] = "نامشخص"
```

### Other Libraries

-   **`psutil`**: Used for basic system information like current user, total RAM, and detailed disk usage (partitions).
-   **`getmac`**: Provides a cross-platform way to get the MAC address, though its reliability on certain systems might vary.
-   **`platform` / `socket`**: Standard libraries for basic OS and network information (hostname, IP).

## Excel Data Persistence (`ExcelWriter`)

The `ExcelWriter` class is responsible for managing the collected data in a shared Excel file (`Hard.xlsx`). It uses the `openpyxl` library.

**Update-or-Insert Logic:**
The primary function of `ExcelWriter.write()` is to either update an existing row if a matching MAC address is found or append a new row if the MAC address is new.

```python
from openpyxl import Workbook, load_workbook
import os

class ExcelWriter:
    def __init__(self, path):
        self.path = path

    def write(self, data: dict):
        if os.path.exists(self.path):
            wb = load_workbook(self.path)
            ws = wb.active
            headers = [cell.value for cell in ws[1]] # Read existing headers
            mac_index = headers.index("MAC Address") if "MAC Address" in headers else None
            updated = False
            if mac_index is not None:
                for row in ws.iter_rows(min_row=2): # Iterate through data rows
                    if row[mac_index].value == data["MAC Address"]: # Check for matching MAC
                        for i, key in enumerate(headers):
                            row[i].value = data.get(key, "") # Update row
                        updated = True
                        break
            if not updated:
                new_row = [data.get(key, "") for key in headers]
                ws.append(new_row) # Append new row
        else:
            wb = Workbook()
            ws = wb.active
            ws.title = "اطلاعات سیستم"
            headers = list(data.keys()) # Create headers from data keys
            ws.append(headers)
            ws.append([data.get(key, "") for key in headers])

        try:
            wb.save(self.path)
            print("✅ Data successfully saved to the Excel file.")
        except PermissionError:
            print("❌ Error: Access to the Excel file is denied.")
        except Exception as e:
            print(f"❌ Error while saving the file: {e}")
```
This logic ensures data integrity by preventing duplicate entries for the same system (identified by MAC address) and maintaining a consistent header structure. Error handling for `PermissionError` is crucial for network file operations.

## Localized Data (`"نامشخص"`, Persian Strings)

A notable aspect of the code is the use of Persian strings for output values (e.g., `"نامشخص"` for "unknown", `"بله"` for "yes", `"خیر"` for "no"). This indicates the application is tailored for a specific internal audience within IKS. When integrating this code or interpreting its output, this localization should be taken into account.
