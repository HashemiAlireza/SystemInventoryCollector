# System Inventory Collector

Internal IT asset management and system diagnostics for IKS infrastructure. This Python application collects detailed hardware, software, and security information from Windows-based systems. It includes CPU, RAM, disk, monitor, BIOS, motherboard, GPU, installed software, antivirus status (especially Kaspersky), proxy settings, and more. All collected data is saved or updated in a shared Excel file on the network, identified by MAC address.

## Features

-   **System Basics**: Collects MAC address, current user, system hostname, IP address, OS version, and total RAM.
-   **CPU Information**: Gathers CPU model, number of physical and logical cores, base and max clock speeds.
-   **RAM Details**: Identifies RAM slot count, manufacturer, speed, type, and capacity per slot.
-   **Monitor Configuration**: Detects connected monitors and estimates their sizes.
-   **Antivirus Status**: Checks for installed antivirus software (with special handling for Kaspersky) and its update status.
-   **Hardware Inventory**: Collects details about motherboard, graphics cards, printers, mouse, keyboard, and BIOS.
-   **Disk Information**: Determines disk types (HDD/SSD) and detailed usage per drive.
-   **Proxy Settings**: Retrieves current Windows proxy configuration.
-   **Installed Programs**: Lists all installed applications on the system.
-   **Network Storage**: Saves or updates all collected data in a designated shared Excel file, using the system's MAC address as a unique identifier.

## Installation

This project is designed for Windows-based systems.

### Prerequisites

-   Windows Operating System
-   Python 3.x

### Steps

1.  **Clone the repository (or download the source code):**
    ```bash
    git clone https://github.com/HashemiAlireza/SystemInventoryCollector.git
    cd SystemInventoryCollector
    ```

2.  **Create a virtual environment (recommended):**
    ```bash
    python -m venv venv
    .\venv\Scripts\activate # On Windows
    ```

3.  **Install dependencies:**
    The required Python packages are listed in `requirements.txt`.
    ```bash
    pip install -r requirements.txt
    ```
    The `requirements.txt` content should be:
    ```
    psutil
    wmi
    getmac
    openpyxl
    ```

## Usage

To run the System Inventory Collector, execute the `main.py` script. The script will automatically collect system information and update the designated Excel file on your network share.

Before running, ensure the network path to your Excel file is correctly configured within `main.py`.

```python
# main.py snippet
# ...
def main():
    # Configure your network path to the Excel file here
    excel_path = r"\\192.168.1.24\Software\Hash\Hard.xlsx" # [REDACTED]
    
    collector = SystemInfo()
    collector.collect_all()

    writer = ExcelWriter(excel_path)
    writer.write(collector.data)

if __name__ == "__main__":
    main()
```

Simply run the script from your terminal:

```bash
python main.py
```

Upon successful execution, you will see a confirmation message, or an error if there were issues saving to the Excel file.

```
✅ Data successfully saved to the Excel file.
```
or
```
❌ Error: Access to the Excel file is denied.
```

## API Reference (Key Classes)

While this project is primarily a standalone script, it's structured with reusable classes:

### `SystemInfo`

This class is responsible for gathering all system-related data.

```python
import platform
import socket
import psutil
import wmi
import getmac
import subprocess
import os
import winreg

class SystemInfo:
    def __init__(self):
        self.wmi = wmi.WMI()
        self.data = {}

    def collect_all(self):
        # Calls all individual collection methods
        self.collect_basic()
        self.collect_cpu()
        # ... and so on
```
You can instantiate `SystemInfo` and call `collect_all()` to populate its `data` attribute with the collected system information.

### `ExcelWriter`

This class handles the persistence of the collected data to an Excel file, including creating the file, adding headers, and updating existing records based on MAC address.

```python
from openpyxl import Workbook, load_workbook
import os

class ExcelWriter:
    def __init__(self, path):
        self.path = path

    def write(self, data: dict):
        # Logic to save/update data in Excel
        # ...
```
To use it, provide the Excel file path during instantiation, then call `write()` with the collected data dictionary.

## Contributing

We welcome contributions to the System Inventory Collector! If you have suggestions for improvements, new features, or bug fixes, please visit our GitHub repository:

[https://github.com/HashemiAlireza/SystemInventoryCollector](https://github.com/HashemiAlireza/SystemInventoryCollector)

Please follow the standard GitHub workflow: fork the repository, create a new branch, make your changes, and submit a pull request.
