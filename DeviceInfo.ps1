# Ensure Import-Excel module is installed
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Write-Host "Import-Excel module not found. Installing..."
    Install-Module -Name ImportExcel -Scope CurrentUser -Force
}


# Ask user for USB drive letter
$USBDrive = Read-Host "Enter the USB drive letter (e.g., E: or F:)"

# Check if the entered drive is valid
if (-not (Test-Path "$USBDrive\")) {
    Write-Host "Invalid drive letter or USB not found. Exiting..."
    exit
}

# Define Excel file path
$ExcelPath = "$USBDrive\DeviceInfoScript\DeviceInfo.xlsx"

# Get System Information
$Manufacturer = (Get-CimInstance Win32_ComputerSystem).Manufacturer
$Model = (Get-CimInstance Win32_ComputerSystem).Model
$SerialNumber = (Get-CimInstance Win32_BIOS).SerialNumber
$DeviceName = $env:COMPUTERNAME
$CPU = (Get-CimInstance Win32_Processor).Name
$RAM = "{0} GB" -f [math]::Round((Get-CimInstance Win32_ComputerSystem).TotalPhysicalMemory / 1GB, 2)
$GPU = (Get-CimInstance Win32_VideoController).Name -join ", "
$CurrentTime = Get-Date -Format "yyyy-MM-dd HH:mm:ss"



# Get Detailed Storage Info
$StorageInfo = (Get-CimInstance Win32_DiskDrive | ForEach-Object { "$($_.Model) - $($_.InterfaceType) - $([math]::Round($_.Size / 1GB)) GB" }) -join "; "
$capacity = [math]::Round((Get-CimInstance Win32_DiskDrive | Measure-Object -Property Size -Sum).Sum / 1GB, 2) 
$netAdapters = Get-NetAdapter -Physical | Where-Object { $_.Status -ne "Unknown" }




# Get Detailed RAM Info
$RAMModules = Get-CimInstance Win32_PhysicalMemory

if ($RAMModules.Count -eq 0) {
    $RAMDetails = "No RAM modules detected"
} else {
    $RAMDetails = $RAMModules | ForEach-Object {
        "Slot: $($_.DeviceLocator), Capacity: {0} GB, Speed: $($_.Speed) MHz, Manufacturer: $($_.Manufacturer), Part Number: $($_.PartNumber)" -f ([math]::round($_.Capacity / 1GB, 2))
    } | Out-String
    $RAMDetails = $RAMDetails.Trim()
}


#  Get Only the Physical Bluetooth Chip
$BluetoothChip = Get-PnpDevice | Where-Object { 
    $_.Class -eq "Bluetooth" -and $_.Status -eq "OK" -and $_.InstanceId -match "PCI|USB"
} | Select-Object FriendlyName, Manufacturer, DeviceID

$BluetoothChipFormatted = if ($BluetoothChip) {
    ($BluetoothChip | ForEach-Object { "$($_.FriendlyName) ($($_.Manufacturer)), DeviceID: $($_.DeviceID)" }) -join "; "
} else {
    "No physical Bluetooth chip found"
}

# Get Monitor Information
$MonitorInfo = Get-CimInstance Win32_DesktopMonitor | Select-Object Name, MonitorManufacturer, ScreenHeight, ScreenWidth
$MonitorFormatted = if ($MonitorInfo) {
    "$($MonitorInfo.Name) ($($MonitorInfo.MonitorManufacturer)), Resolution: $($MonitorInfo.ScreenWidth)x$($MonitorInfo.ScreenHeight)"
} else {
    "No Monitor Detected"
}

# Get Wireless Network Adapter Information
$WiFiAdapter = Get-NetAdapter -Physical | Where-Object { $_.Name -match "Wi-Fi|Wireless" }
if ($WiFiAdapter) {
    $WiFiAdapterModel = $WiFiAdapter.InterfaceDescription
    $WiFiStatus = $WiFiAdapter.Status
    $WiFiMACAddress = $WiFiAdapter.MacAddress
} else {
    $WiFiAdapterModel = "No Wi-Fi Adapter Found"
    $WiFiStatus = "N/A"
    $WiFiMACAddress = "N/A"
}

# Prepare the data for Excel
$SystemInfo = [PSCustomObject]@{
    "Employee Name"      =  "enter employee name"
    "Department Name"    =  "enter department name"
    "Device Name"        = $DeviceName
    "Serial Number"      = $SerialNumber
    "Manufacturer"       = $Manufacturer
    "Model"              = $Model
    "RAM"                = $RAMDetails
    "Total RAM"          = $RAM
    "CPU"                = $CPU
    "GPU"                = $GPU
    "Storage"            = $StorageInfo
	"Capacity"           = $capacity
    "Monitor"            = $MonitorFormatted
    "Bluetooth Chip"     = $BluetoothChipFormatted
   "WiFi Adapter"      = $WiFiAdapterModel
    "WiFi Status"       = $WiFiStatus
    "WiFi MAC Address"  = $WiFiMACAddress
    "Current Time"       = $CurrentTime


}

# Export data to Excel, appending new rows
$SystemInfo | Export-Excel -Path $ExcelPath -WorksheetName "DeviceInfo" -AutoSize -Append

Write-Host "Device information saved to $ExcelPath"
