# Usage Guide: System Inventory Collector

This guide provides detailed instructions on how to use the System Inventory Collector, including setup, execution, and potential customizations for advanced scenarios.

## 1. Initial Setup

Before running the collector, ensure you have followed the [Installation Guide](README.md#installation) in the `README.md` to set up Python and install all necessary dependencies.

### Configuring the Excel Network Path

The collector is designed to save data to a shared Excel file on your network. You **must** configure the `excel_path` variable in the `main.py` script to point to your desired network location.

Open `main.py` and modify the following line:

```python
# main.py
# ...
def main():
    # Replace this with your actual network path to the Excel file
    excel_path = r"\\192.168.1.24\Software\Hash\Hard.xlsx" # [REDACTED]
    
    collector = SystemInfo()
    collector.collect_all()

    writer = ExcelWriter(excel_path)
    writer.write(collector.data)
# ...
```
Ensure the user account running the script has **write permissions** to this network share. Without appropriate permissions, the script will fail to save the data.

## 2. Running the Collector

Once the `excel_path` is configured, you can run the script from your terminal:

```bash
python main.py
```

The script will execute silently for a few moments as it collects data. Upon completion, it will print a status message:

-   **Success**:
    ```
    ✅ Data successfully saved to the Excel file.
    ```
-   **Permission Error**:
    ```
    ❌ Error: Access to the Excel file is denied.
    ```
    This typically means the user running the script does not have write access to the specified `excel_path` or the network share is inaccessible.
-   **Other Errors**:
    ```
    ❌ Error while saving the file: [Detailed Error Message]
    ```
    This indicates a general issue during the Excel saving process.

## 3. Verifying Collected Data

After a successful run, navigate to the `excel_path` you configured.
Open `Hard.xlsx` (or whatever you named your file).

-   **First Run**: The Excel file will be created if it didn't exist, with the first row containing headers (e.g., "MAC Address", "نام کاربر", "مدل CPU", etc.) and the second row containing the collected data for the system that just ran the script.
-   **Subsequent Runs**:
    -   If the system's MAC address already exists in the Excel file, its corresponding row will be updated with the latest collected information.
    -   If it's a new system (new MAC address), a new row will be appended to the Excel file.

This mechanism ensures a centralized, up-to-date inventory of all systems that run the collector.

## 4. Advanced Usage & Customization

### Adding New Data Points

The `SystemInfo` class is modular. You can extend it to collect additional information.

1.  **Add a new collection method** to the `SystemInfo` class. For example, to collect network adapter details:

    ```python
    # system_info.py (or main.py if classes are in one file)
    # ...
    class SystemInfo:
        # ... existing methods ...

        def collect_network_adapters(self):
            try:
                adapters = self.wmi.Win32_NetworkAdapterConfiguration(IPEnabled=True)
                adapter_details = []
                for adapter in adapters:
                    adapter_details.append(f"{adapter.Description} | IP: {', '.join(adapter.IPAddress)}")
                self.data["آداپتورهای شبکه"] = '\n'.join(adapter_details) if adapter_details else "نامشخص"
            except Exception as e:
                self.data["آداپتورهای شبکه"] = f"خطا: {e}"
    ```

2.  **Call your new method** from `collect_all()`:

    ```python
    # system_info.py (or main.py)
    # ...
    class SystemInfo:
        # ... existing methods ...
        def collect_all(self):
            self.collect_basic()
            self.collect_cpu()
            # ... existing calls ...
            self.collect_programs()
            self.collect_network_adapters() # <--- Add your new method call here
    ```

Now, when you run `main.py`, the Excel file will include a new column for "آداپتورهای شبکه" (Network Adapters) with the collected information.

### Changing the Update Key

By default, the `ExcelWriter` uses "MAC Address" to uniquely identify and update rows. If you need a different unique identifier (e.g., "نام سیستم" - System Name, or "IP"), you would need to modify the `ExcelWriter.write` method:

```python
# excel_writer.py (or main.py)
# ...
class ExcelWriter:
    # ...
    def write(self, data: dict):
        if os.path.exists(self.path):
            wb = load_workbook(self.path)
            ws = wb.active
            headers = [cell.value for cell in ws[1]]
            
            # --- CHANGE THIS PART ---
            # Current: mac_index = headers.index("MAC Address") if "MAC Address" in headers else None
            # New (e.g., using System Name):
            unique_key_name = "نام سیستم" # Or "IP", etc.
            unique_key_index = headers.index(unique_key_name) if unique_key_name in headers else None
            
            updated = False
            if unique_key_index is not None:
                for row in ws.iter_rows(min_row=2):
                    # Current: if row[mac_index].value == data["MAC Address"]:
                    # New:
                    if row[unique_key_index].value == data.get(unique_key_name):
                        for i, key in enumerate(headers):
                            row[i].value = data.get(key, "")
                        updated = True
                        break
            # ... rest of the method
```
**Caution**: Changing the unique key requires careful consideration. MAC addresses are generally more stable identifiers for physical machines than IP addresses or system names, which can change.

### Running as a Scheduled Task

For continuous IT asset management, you can configure `main.py` to run as a scheduled task on Windows systems.

1.  **Create a `.bat` file** (e.g., `run_collector.bat`) in the same directory as `main.py`:
    ```batch
    @echo off
    cd /D "C:\Path\To\Your\SystemInventoryCollector"
    .\venv\Scripts\python.exe main.py
    pause
    ```
    (Adjust `C:\Path\To\Your\SystemInventoryCollector` and `.\venv\Scripts\python.exe` to your actual installation path and virtual environment Python executable.)

2.  **Use Windows Task Scheduler**:
    -   Open Task Scheduler (`taskschd.msc`).
    -   Create a Basic Task or a new Task.
    -   Set a trigger (e.g., daily, weekly, at startup).
    -   For the Action, select "Start a program".
    -   **Program/script**: `C:\Windows\System32\cmd.exe`
    -   **Add arguments (optional)**: `/c "C:\Path\To\Your\SystemInventoryCollector\run_collector.bat"`
    -   Ensure the task is configured to run with the necessary permissions (e.g., a service account or an administrative user).

This will allow the System Inventory Collector to automatically update your shared Excel file on a regular basis, providing up-to-date asset information.
