# Architecture Overview: System Inventory Collector

The System Inventory Collector is designed as a standalone Python application, primarily structured into two main components: a **Data Collector** and a **Data Persister**. These components interact through a simple, direct mechanism, orchestrated by a top-level `main` function.

```mermaid
graph TD
    A[main.py Script] --> B(SystemInfo Class)
    B --> C{Data Collection Methods}
    C --> D(Collected Data Dictionary)
    A --> E(ExcelWriter Class)
    D --> E
    E --> F[Shared Excel File (Hard.xlsx)]

    subgraph SystemInfo Class
        C -- psutil --> G[Basic Info]
        C -- wmi --> H[CPU, RAM, Hardware, Monitors]
        C -- wmi:root\\SecurityCenter2 --> I[Antivirus]
        C -- wmi:root\\Microsoft\\Windows\\Storage --> J[Disk Types]
        C -- winreg --> K[Proxy Settings]
        C -- subprocess:PowerShell --> L[Installed Programs]
    end
    
    subgraph ExcelWriter Class
        E -- openpyxl --> M[Load/Create Workbook]
        E -- openpyxl --> N[Read Headers]
        E -- openpyxl --> O[Find/Update Row by MAC]
        E -- openpyxl --> P[Append New Row]
        E -- openpyxl --> Q[Save Workbook]
    end
```

## Core Components

### 1. `SystemInfo` (Data Collector)

The `SystemInfo` class is responsible for abstracting the complexities of interacting with various system APIs and gathering a wide array of information.

-   **Purpose**: To collect detailed hardware, software, and security-related data from the local Windows system.
-   **Internal State**: It maintains a `self.data` dictionary that stores all collected information, using descriptive keys (in Persian, e.g., "MAC Address", "مدل CPU").
-   **Methods**: It encapsulates numerous methods (e.g., `collect_basic`, `collect_cpu`, `collect_antivirus`, `collect_programs`) that each focus on a specific category of information. The `collect_all` method orchestrates the execution of all these individual collection routines.
-   **Dependencies**: Relies heavily on external libraries and Windows-specific modules:
    -   `wmi`: For interfacing with Windows Management Instrumentation (WMI) across multiple namespaces (`root\\CIMV2`, `root\\SecurityCenter2`, `root\\Microsoft\\Windows\\Storage`).
    -   `psutil`: For high-level system metrics like RAM, users, and disk usage.
    -   `getmac`: For retrieving the MAC address.
    -   `winreg`: For direct access to the Windows Registry (e.g., proxy settings).
    -   `subprocess`: For executing PowerShell commands (e.g., listing installed programs).
    -   `platform`, `socket`, `os`: Standard Python libraries for basic system and network information.

### 2. `ExcelWriter` (Data Persister)

The `ExcelWriter` class handles the storage of the collected system data into a designated Excel spreadsheet, typically located on a network share.

-   **Purpose**: To save new system inventories or update existing ones in a structured Excel file.
-   **Constructor**: Takes the full path to the Excel file as an argument.
-   **Method**: The `write` method is the primary interface. It intelligently determines whether to create a new Excel file, append a new row, or update an existing row based on the "MAC Address" field as a unique identifier.
-   **Dependencies**: `openpyxl` library for reading and writing `.xlsx` files.
-   **Error Handling**: Includes robust error handling for `PermissionError` during file save operations, which is crucial for network shares.

## `main` Function (Orchestrator)

The `main` function acts as the entry point and orchestrator of the application.

-   It defines the static network path for the Excel file.
-   It instantiates `SystemInfo` to gather all system data.
-   It instantiates `ExcelWriter` with the specified file path.
-   It then passes the collected data from `SystemInfo` to `ExcelWriter` for persistence.

```python
def main():
    excel_path = r"\\192.168.1.24\Software\Hash\Hard.xlsx" # [REDACTED]
    collector = SystemInfo()
    collector.collect_all() # Data collected into collector.data

    writer = ExcelWriter(excel_path)
    writer.write(collector.data) # Data written to Excel
```

## Design Decisions

1.  **Modularity**: The separation of data collection (`SystemInfo`) from data persistence (`ExcelWriter`) promotes a clean architecture. This allows for easier modification or replacement of either component independently (e.g., saving to a different database instead of Excel).
2.  **Windows-Centric Design**: The extensive use of WMI, `winreg`, and PowerShell `subprocess` calls clearly indicates a design optimized specifically for Windows environments. This decision prioritizes deep integration and accurate data collection on Windows systems.
3.  **Excel for Shared Storage**: Using a shared Excel file on a network path simplifies data access and management for internal IT asset tracking, avoiding the need for a dedicated database server for this specific use case.
4.  **MAC Address as Identifier**: The MAC address is chosen as the primary unique identifier for systems, which is a common practice in asset management. The `ExcelWriter` logic relies on this for updating existing records.
5.  **Robustness**: Incorporating `try-except` blocks around WMI calls, registry access, and `subprocess` executions, along with specific error handling for `PermissionError` in `ExcelWriter`, enhances the application's stability against environmental variations or access issues.
6.  **Localization**: The use of Persian strings for data keys and placeholder values (like "نامشخص") reflects a design choice to cater directly to an internal Persian-speaking user base, ensuring clarity in their native language within the generated Excel reports.
