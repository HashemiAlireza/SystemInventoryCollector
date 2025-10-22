"""
System Inventory Collector
Version: 1.0.0
Author: Seyed Alireza Ghazneini Hashemi
Company: Imen Khodro Shargh (IKS)
Purpose: Internal IT asset management and system diagnostics for IKS infrastructure.
Description: This Python application collects detailed hardware, software, and security information from Windows-based systems.
It includes CPU, RAM, disk, monitor, BIOS, motherboard, GPU, installed software, antivirus status (especially Kaspersky), proxy settings, and more.
All collected data is saved or updated in a shared Excel file on the network, identified by MAC address.
"""

import platform
import socket
import psutil
import wmi
import getmac
import subprocess
import os
import winreg
from openpyxl import Workbook, load_workbook


class SystemInfo:
    def __init__(self):
        self.wmi = wmi.WMI()
        self.data = {}

    def get_value(self, items, attr):
        return getattr(items[0], attr, "نامشخص") if items else "نامشخص"

    def collect_basic(self):
        self.data["MAC Address"] = getmac.get_mac_address() or "نامشخص"
        self.data["نام کاربر"] = psutil.users()[0].name if psutil.users() else "نامشخص"
        self.data["نام سیستم"] = platform.node()
        self.data["IP"] = socket.gethostbyname(socket.gethostname())
        self.data["سیستم عامل"] = platform.system()
        self.data["نسخه ویندوز"] = platform.version()
        self.data["بیلد ویندوز"] = platform.release()
        self.data["رم کل"] = f"{round(psutil.virtual_memory().total / (1024 ** 3), 2)} GB"

    def collect_cpu(self):
        try:
            cpu = self.wmi.Win32_Processor()[0]
            self.data["مدل CPU"] = cpu.Name.strip()
            self.data["تعداد هسته فیزیکی"] = cpu.NumberOfCores
            self.data["تعداد هسته منطقی"] = cpu.NumberOfLogicalProcessors
            self.data["فرکانس پایه"] = f"{cpu.CurrentClockSpeed} MHz"
            self.data["فرکانس حداکثر"] = f"{cpu.MaxClockSpeed} MHz"
        except:
            pass

    def collect_ram(self):
        try:
            modules = self.wmi.Win32_PhysicalMemory()
            self.data["تعداد اسلات رم"] = len(modules)
            self.data["برند رم"] = ', '.join(set([m.Manufacturer for m in modules if m.Manufacturer])) or "نامشخص"
            self.data["سرعت رم"] = ', '.join([str(m.Speed) + " MHz" for m in modules if m.Speed]) or "نامشخص"
            self.data["نوع رم"] = ', '.join(set([str(m.MemoryType) for m in modules if m.MemoryType])) or "نامشخص"
            self.data["ظرفیت هر اسلات"] = ', '.join([f"{round(int(m.Capacity)/(1024**3),2)} GB" for m in modules]) or "نامشخص"
        except:
            pass

    def collect_monitors(self):
        try:
            monitors = self.wmi.Win32_DesktopMonitor()
            self.data["تعداد مانیتور"] = len(monitors)
            for i, m in enumerate(monitors, start=1):
                inches = round((m.ScreenHeight**2 + m.ScreenWidth**2)**0.5 / 96, 1) if m.ScreenHeight and m.ScreenWidth else "نامشخص"
                self.data[f"مانیتور {i}"] = f"{inches} اینچ"
        except:
            pass

    def collect_antivirus(self):
        try:
            security = wmi.WMI(namespace="root\\SecurityCenter2")
            avs = security.AntiVirusProduct()
            if avs:
                av = avs[0]
                self.data["آنتی ویروس"] = av.displayName
                self.data["نسخه آنتی ویروس"] = getattr(av, 'productState', "نامشخص")
                self.data["تاریخ آپدیت"] = getattr(av, 'timestamp', "نامشخص")
                kaspersky = [a for a in avs if "kaspersky" in a.displayName.lower()]
                self.data["کسپرسکی نصب است؟"] = "بله" if kaspersky else "خیر"
                if kaspersky:
                    self.data["کسپرسکی آپدیت است؟"] = "بله" if kaspersky[0].productState & 0x10 else "خیر"
            else:
                self.data["آنتی ویروس"] = "یافت نشد"
        except:
            self.data["آنتی ویروس"] = "نامشخص"

    def collect_hardware(self):
        self.data["مادربرد"] = self.get_value(self.wmi.Win32_BaseBoard(), "Product")
        self.data["کارت گرافیک"] = ', '.join([gpu.Name for gpu in self.wmi.Win32_VideoController() if gpu.Name]) or "نامشخص"
        self.data["پرینتر"] = ', '.join([p.Name for p in self.wmi.Win32_Printer() if p.Name]) or "نامشخص"
        self.data["ماوس و کیبورد"] = ', '.join([d.Name for d in (self.wmi.Win32_PointingDevice() + self.wmi.Win32_Keyboard()) if d.Name]) or "نامشخص"
        self.data["BIOS"] = self.get_value(self.wmi.Win32_BIOS(), "Name")
        self.data["سازنده BIOS"] = self.get_value(self.wmi.Win32_BIOS(), "Manufacturer")

    def collect_disks(self):
        try:
            storage = wmi.WMI(namespace='root\\Microsoft\\Windows\\Storage')
            types = []
            for disk in storage.MSFT_PhysicalDisk():
                media = disk.MediaType
                if media == 3:
                    types.append(f"{disk.FriendlyName}: HDD")
                elif media == 4:
                    types.append(f"{disk.FriendlyName}: SSD")
                else:
                    types.append(f"{disk.FriendlyName}: نامشخص")
            self.data["نوع دیسک"] = ', '.join(types) if types else "نامشخص"
        except:
            self.data["نوع دیسک"] = "نامشخص"

        drives = []
        for part in psutil.disk_partitions(all=False):
            if 'cdrom' in part.opts or part.fstype == '':
                continue
            try:
                usage = psutil.disk_usage(part.mountpoint)
                drives.append(
                    f"{part.device}: کل={round(usage.total / (1024**3), 2)}GB، "
                    f"استفاده‌شده={round(usage.used / (1024**3), 2)}GB، "
                    f"خالی={round(usage.free / (1024**3), 2)}GB"
                )
            except:
                drives.append(f"{part.device}: خطا در خواندن")
        self.data["درایوها"] = '\n'.join(drives) if drives else "نامشخص"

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

    def collect_all(self):
        self.collect_basic()
        self.collect_cpu()
        self.collect_ram()
        self.collect_monitors()
        self.collect_antivirus()
        self.collect_hardware()
        self.collect_disks()
        self.collect_proxy()
        self.collect_programs()


class ExcelWriter:
    def __init__(self, path):
        self.path = path

    def write(self, data: dict):
        if os.path.exists(self.path):
            wb = load_workbook(self.path)
            ws = wb.active
            headers = [cell.value for cell in ws[1]]
            mac_index = headers.index("MAC Address") if "MAC Address" in headers else None
            updated = False
            if mac_index is not None:
                for row in ws.iter_rows(min_row=2):
                    if row[mac_index].value == data["MAC Address"]:
                        for i, key in enumerate(headers):
                            row[i].value = data.get(key, "")
                        updated = True
                        break
            if not updated:
                new_row = [data.get(key, "") for key in headers]
                ws.append(new_row)
        else:
            wb = Workbook()
            ws = wb.active
            ws.title = "اطلاعات سیستم"
            headers = list(data.keys())
            ws.append(headers)
            ws.append([data.get(key, "") for key in headers])

        try:
            wb.save(self.path)
            print("✅ Data successfully saved to the Excel file.")
        except PermissionError:
            print("❌ Error: Access to the Excel file is denied.")
        except Exception as e:
            print(f"❌ Error while saving the file: {e}")



def main():
    excel_path = r"\\192.168.1.24\Software\Hash\Hard.xlsx"
    collector = SystemInfo()
    collector.collect_all()

    writer = ExcelWriter(excel_path)
    writer.write(collector.data)


if __name__ == "__main__":
    main()
