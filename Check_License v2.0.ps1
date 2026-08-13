<#
    .SYNOPSIS
        Tool kiem tra ban quyen Windows & Microsoft Office chuyen sau
    .DESCRIPTION
        Tương thích Windows 7 / 8 / 10 / 11 & Windows Server.
        Hỗ trợ nhận diện chính xác các phiên bản Office (2010, 2013, 2016, 2019, 2021, M365)
        và phân biệt KMS Doanh nghiệp với KMS Crack (Giả lập Localhost).
#>

# Tối ưu giao diện hiển thị
$Host.UI.RawUI.WindowTitle = "CheckWinOfficeCombo v2.0 - Audit License Tool"
Clear-Host

Write-Host "==========================================================================" -ForegroundColor Cyan
Write-Host "    TOOL KIEM TRA CHUYEN SAU BAN QUYEN WINDOWS VA MICROSOFT OFFICE        " -ForegroundColor Yellow
Write-Host "==========================================================================" -ForegroundColor Cyan
Write-Host ""

$winIsCrack = $false
$offIsCrack = $false

# -------------------------------------------------------------------------
# HELPER FUNCTIONS (Hỗ trợ tương thích ngược cho Win 7 / PS v2.0)
# -------------------------------------------------------------------------
function Get-LicensingData {
    param([string]$ClassName)
    if (Get-Command Get-CimInstance -ErrorAction SilentlyContinue) {
        return Get-CimInstance -ClassName $ClassName -ErrorAction SilentlyContinue
    } else {
        return Get-WmiObject -Class $ClassName -ErrorAction SilentlyContinue
    }
}

function Test-KMSPortOpen {
    if (Get-Command Get-NetTCPConnection -ErrorAction SilentlyContinue) {
        $conn = Get-NetTCPConnection -LocalPort 1688 -State Listen -ErrorAction SilentlyContinue
        return [bool]$conn
    } else {
        $netstat = netstat -ano | Select-String ":1688\s+.*LISTENING"
        return [bool]$netstat
    }
}

# =========================================================================
# 1. KIEM TRA CHUYEN SAU WINDOWS
# =========================================================================
Write-Host "[1] KIEM TRA GIAY PHEP WINDOWS..." -ForegroundColor Green
Write-Host "--------------------------------------------------------------------------"

$winLics = Get-LicensingData -ClassName "SoftwareLicensingProduct" | Where-Object { $_.PartialProductKey -and $_.Name -like "*Windows*" }
# Ưu tiên bản ghi đang kích hoạt (LicenseStatus = 1)
$activeWin = $winLics | Where-Object { $_.LicenseStatus -eq 1 }
if (-not $activeWin) { $activeWin = $winLics | Select-Object -First 1 }

if ($activeWin) {
    $channel = if ($activeWin.ProductKeyChannel) { $activeWin.ProductKeyChannel } else { "N/A" }
    Write-Host "Ten phan mem        : " -NoNewline; Write-Host "$($activeWin.Name)" -ForegroundColor White
    Write-Host "Kenh Ban Quyen      : " -NoNewline; Write-Host "$channel" -ForegroundColor Yellow
    Write-Host "Mo ta chi tiet      : " -NoNewline; Write-Host "$($activeWin.Description)" -ForegroundColor White
    
    $winStatusText = switch ($activeWin.LicenseStatus) {
        1 { "Licensed (Da kich hoat hop le)" }
        2 { "OOB Grace Period" }
        3 { "OOT Grace Period" }
        4 { "Non-Genuine Grace Period" }
        5 { "Notification" }
        6 { "Extended Grace" }
        default { "Unlicensed (Chua kich hoat)" }
    }
    
    $statusColor = if ($activeWin.LicenseStatus -eq 1) { "Green" } else { "Red" }
    Write-Host "Trang thai Kich hoat : " -NoNewline; Write-Host "$winStatusText" -ForegroundColor $statusColor

    # Kiểm tra KMS Host trong WMI
    if (-not [string]::IsNullOrWhitespace($activeWin.KMSMachineInfo)) {
        Write-Host "KMS Host (WMI)      : " -NoNewline; Write-Host "$($activeWin.KMSMachineInfo)" -ForegroundColor Red
        if ($activeWin.KMSMachineInfo -like "*127.0.0.1*" -or $activeWin.KMSMachineInfo -like "*localhost*") {
            $winIsCrack = $true
        }
    }

    if ($activeWin.ProductKeyChannel -like "*GVLK*" -or $activeWin.Description -like "*KMS*") {
        # Nếu là KMS nhưng không rõ nguồn gốc hoặc trỏ về localhost
        $winIsCrack = $true
    }
} else {
    Write-Host "[!] Khong tim thay thong tin ban quyen Windows trong WMI!" -ForegroundColor Red
}

# Kiểm tra Registry KMS của Windows
$regWinKms = (Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\SoftwareProtectionPlatform" -ErrorAction SilentlyContinue).KeyManagementServiceName
if ($regWinKms) {
    Write-Host "Registry KMS Host   : " -NoNewline; Write-Host "$regWinKms" -ForegroundColor Red
    if ($regWinKms -like "*127.0.0.1*" -or $regWinKms -like "*localhost*" -or $regWinKms -like "*0.0.0.0*") {
        $winIsCrack = $true
    }
}

# =========================================================================
# 2. KIEM TRA CHUYEN SAU MICROSOFT OFFICE
# =========================================================================
Write-Host ""
Write-Host "[2] KIEM TRA GIAY PHEP MICROSOFT OFFICE..." -ForegroundColor Green
Write-Host "--------------------------------------------------------------------------"

# Quét WMI chuẩn (Office 2013 - Office 2021 / M365)
$offLics = Get-LicensingData -ClassName "SoftwareLicensingProduct" | Where-Object { $_.PartialProductKey -and $_.Name -like "*Office*" }

# Quét WMI cũ (Office 2010) nếu không tìm thấy ở class trên
if (-not $offLics) {
    $offLics = Get-LicensingData -ClassName "OfficeSoftwareProtectionProduct" | Where-Object { $_.PartialProductKey -and $_.Name -like "*Office*" }
}

if ($offLics) {
    foreach ($offLic in $offLics) {
        $offChannel = if ($offLic.ProductKeyChannel) { $offLic.ProductKeyChannel } else { "N/A" }
        Write-Host "Ten phan mem        : " -NoNewline; Write-Host "$($offLic.Name)" -ForegroundColor White
        Write-Host "Kenh Ban Quyen      : " -NoNewline; Write-Host "$offChannel" -ForegroundColor Yellow
        Write-Host "Mo ta chi tiet      : " -NoNewline; Write-Host "$($offLic.Description)" -ForegroundColor White
        
        if (-not [string]::IsNullOrWhitespace($offLic.KMSMachineInfo)) {
            Write-Host "KMS Host (WMI)      : " -NoNewline; Write-Host "$($offLic.KMSMachineInfo)" -ForegroundColor Red
            if ($offLic.KMSMachineInfo -like "*127.0.0.1*" -or $offLic.KMSMachineInfo -like "*localhost*") {
                $offIsCrack = $true
            }
        }

        if ($offLic.ProductKeyChannel -like "*GVLK*" -or $offLic.Description -like "*KMS*") {
            $offIsCrack = $true
        }
        Write-Host "--------------------------------------------------------------------------"
    }
} else {
    # Kiểm tra vết kích hoạt Click-to-Run (Microsoft 365 / Retail)
    $m365Reg = Test-Path "HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration"
    if ($m365Reg) {
        Write-Host "[+] Phat hien Microsoft 365 / Office Click-to-Run (Kich hoat theo Tai khoan/Retail)." -ForegroundColor Green
    } else {
        Write-Host "[!] Khong tim thay thong tin Office (Chua cai dat hoac dung ban Portable)." -ForegroundColor Yellow
    }
}

# Kiểm tra Registry KMS của Office (Cả 64-bit và WOW6432Node cho bản 32-bit)
$regPaths = @(
    "HKLM:\SOFTWARE\Microsoft\OfficeSoftwareProtectionPlatform",
    "HKLM:\SOFTWARE\WOW6432Node\Microsoft\OfficeSoftwareProtectionPlatform"
)

foreach ($path in $regPaths) {
    $regOffKms = (Get-ItemProperty -Path $path -ErrorAction SilentlyContinue).KeyManagementServiceName
    if ($regOffKms) {
        Write-Host "Registry Office KMS : " -NoNewline; Write-Host "$regOffKms ($path)" -ForegroundColor Red
        if ($regOffKms -like "*127.0.0.1*" -or $regOffKms -like "*localhost*") {
            $offIsCrack = $true
        }
    }
}

# =========================================================================
# 3. KIEM TRA DICH VU CRACK NGAM & CONG MANG (GLOBAL)
# =========================================================================
Write-Host ""
Write-Host "[3] KIEM TRA HE THONG & CONG MANG CHAY NGAM (GLOBAL)..." -ForegroundColor Green
Write-Host "--------------------------------------------------------------------------"

# Kiểm tra cổng 1688 (KMS Port)
if (Test-KMSPortOpen) {
    Write-Host "[!] PHAT HIEN CONG 1688 DANG MO: Tool Crack dang gia lap KMS Server ngam!" -ForegroundColor Red
    # Cổng 1688 mở thường do phần mềm giả lập KMS tại máy local
    $winIsCrack = $true
    $offIsCrack = $true
} else {
    Write-Host "[+] Cong 1688 (KMS Port): Khong mo (He thong sach)" -ForegroundColor Green
}

# Kiểm tra Services nghi vấn (Loại trừ SppExtComService chuẩn của Windows)
$kmsServices = Get-Service | Where-Object { 
    ($_.Name -like "*KMS*" -or $_.DisplayName -like "*KMS*") -and 
    ($_.Name -notlike "*SppExtComService*")
}

if ($kmsServices) {
    Write-Host "[!] PHAT HIEN DICH VU (SERVICE) CRACK DANG CHAY NGAM:" -ForegroundColor Red
    foreach ($s in $kmsServices) {
        Write-Host "    - $($s.Name) ($($s.DisplayName)) [$($s.Status)]" -ForegroundColor Yellow
    }
    $winIsCrack = $true
    $offIsCrack = $true
} else {
    Write-Host "[+] Dich vu ngam KMS: Khong phat hien Service nghi van." -ForegroundColor Green
}

# =========================================================================
# 4. TONG KET KET LUAN
# =========================================================================
Write-Host ""
Write-Host "==========================================================================" -ForegroundColor Cyan
Write-Host "                           KET LUAN TONG HOP                              " -ForegroundColor Yellow
Write-Host "==========================================================================" -ForegroundColor Cyan

# Kết luận Windows
if ($winIsCrack) {
    Write-Host "WINDOWS : [!] CRACK / ACTIVE LAU" -ForegroundColor Red -NoNewline
    Write-Host " (Phat hien KMS gia lap Localhost / Service Crack / GVLK)" -ForegroundColor White
} else {
    Write-Host "WINDOWS : [+] CHINH HANG / HOP LE" -ForegroundColor Green -NoNewline
    Write-Host " (Kenh Retail / OEM / HWID / MAK hoac KMS Doanh nghiep)" -ForegroundColor White
}

# Kết luận Office
if ($offLics -or $m365Reg) {
    if ($offIsCrack) {
        Write-Host "OFFICE  : [!] CRACK / ACTIVE LAU" -ForegroundColor Red -NoNewline
        Write-Host " (Phat hien KMS gia lap Localhost / Service Crack)" -ForegroundColor White
    } else {
        Write-Host "OFFICE  : [+] CHINH HANG / HOP LE" -ForegroundColor Green -NoNewline
        Write-Host " (Kenh Retail / Subscription / Microsoft 365)" -ForegroundColor White
    }
} else {
    Write-Host "OFFICE  : [?] KHONG XAC DINH" -ForegroundColor Yellow -NoNewline
    Write-Host " (Khong tim thay thong tin giay phep Office)" -ForegroundColor White
}

Write-Host ""
# =========================================================================
# =========================================================================
Write-Host "Nhan Enter de thoát..." -ForegroundColor Cyan
$null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")