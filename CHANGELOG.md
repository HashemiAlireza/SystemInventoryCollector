# Changelog
All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [1.0.0] - 2024-01-01
### Added
- Initial release of the System Inventory Collector.
- Implemented comprehensive system information collection:
    - Basic system details (MAC, IP, OS, RAM).
    - Detailed CPU information.
    - Detailed RAM module information.
    - Connected monitor detection.
    - Antivirus status (including Kaspersky specifics).
    - Core hardware components (motherboard, GPU, BIOS).
    - Disk type and usage details.
    - Windows proxy settings.
    - List of installed software.
- Implemented `ExcelWriter` for persistent storage to a network Excel file.
    - Supports creating new files and updating existing records based on MAC address.
- Configured error handling for file operations.
