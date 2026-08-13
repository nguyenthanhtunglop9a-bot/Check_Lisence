Write-Host "==========================================================================" -ForegroundColor Cyan
Write-Host "    TOOL KIEM TRA CHUYEN SAU BAN QUYEN WINDOWS VA MICROSOFT OFFICE        " -ForegroundColor Yellow
Write-Host "==========================================================================" -ForegroundColor Cyan
Write-Host ""

$winIsCrack = $false
$offIsCrack = $false

# 1. KIEM TRA WINDOWS
Write-Host "[1] KIEM TRA GIAY PHEP WINDOWS..." -ForegroundColor Green
Write-Host "--------------------------------------------------------------------------"
$winLic = Get-WmiObject -Class SoftwareLicensingProduct -ErrorAction SilentlyContinue | Where-Object { $_.PartialProductKey -and $_.Name -like "*Windows*" } | Select-Object -First 1

if ($winLic) {
    Write-Host "Ten phan mem          : " -NoNewline; Write-Host "$($winLic.Name)" -ForegroundColor White
    Write-Host "Kenh Ban Quyen        : " -NoNewline; Write-Host "$($winLic.ProductKeyChannel)" -ForegroundColor Yellow
    Write-Host "Mo ta chi tiet        : " -NoNewline; Write-Host "$($winLic.Description)" -ForegroundColor White
    
    $winStatusText = switch ($winLic.LicenseStatus) {
        1 { "Licensed (Da kich hoat hop le)" }
        default { "Unlicensed / Expiration Grace Period" }
    }
    Write-Host "Trang thai Kich hoat   : " -NoNewline; Write-Host "$winStatusText" -ForegroundColor Green

    # Sua loi IsNullOrWhitespace thanh IsNullOrEmpty + Trim
    if (-not [string]::IsNullOrEmpty($winLic.KMSMachineInfo) -and $winLic.KMSMachineInfo.Trim() -ne "") {
        Write-Host "KMS Host (WMI)         : " -NoNewline; Write-Host "$($winLic.KMSMachineInfo)" -ForegroundColor Red
        $winIsCrack = $true
    }

    if ($winLic.ProductKeyChannel -like "*GVLK*" -or $winLic.Description -like "*KMS*") {
        $winIsCrack = $true
    }
} else {
    Write-Host "[!] Khong tim thay thong tin ban quyen Windows trong WMI!" -ForegroundColor Red
}

$regWinKms = (Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\SoftwareProtectionPlatform" -ErrorAction SilentlyContinue).KeyManagementServiceName
if ($regWinKms) {
    Write-Host "Registry KMS Host     : " -NoNewline; Write-Host "$regWinKms" -ForegroundColor Red
    $winIsCrack = $true
}

# 2. KIEM TRA MICROSOFT OFFICE
Write-Host ""
Write-Host "[2] KIEM TRA GIAY PHEP MICROSOFT OFFICE..." -ForegroundColor Green
Write-Host "--------------------------------------------------------------------------"
$offLics = Get-WmiObject -Class SoftwareLicensingProduct -ErrorAction SilentlyContinue | Where-Object { $_.PartialProductKey -and $_.Name -like "*Office*" }

if (-not $offLics) {
    $offLics = Get-WmiObject -Class OfficeSoftwareProtectionProduct -ErrorAction SilentlyContinue | Where-Object { $_.PartialProductKey }
}

if ($offLics) {
    foreach ($offLic in $offLics) {
        Write-Host "Ten phan mem          : " -NoNewline; Write-Host "$($offLic.Name)" -ForegroundColor White
        Write-Host "Kenh Ban Quyen        : " -NoNewline; Write-Host "$($offLic.ProductKeyChannel)" -ForegroundColor Yellow
        Write-Host "Mo ta chi tiet        : " -NoNewline; Write-Host "$($offLic.Description)" -ForegroundColor White
        
        # Sua loi IsNullOrWhitespace thanh IsNullOrEmpty + Trim
        if (-not [string]::IsNullOrEmpty($offLic.KMSMachineInfo) -and $offLic.KMSMachineInfo.Trim() -ne "") {
            Write-Host "KMS Host (WMI)         : " -NoNewline; Write-Host "$($offLic.KMSMachineInfo)" -ForegroundColor Red
            $offIsCrack = $true
        }

        if ($offLic.ProductKeyChannel -like "*GVLK*" -or $offLic.Description -like "*KMS*") {
            $offIsCrack = $true
        }
        Write-Host "--------------------------------------------------------------------------"
    }
} else {
    Write-Host "[!] Khong tim thay thong tin Office (Chua cai dat hoac dung ban Portable)." -ForegroundColor Yellow
}

$regOffKms = (Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\OfficeSoftwareProtectionPlatform" -ErrorAction SilentlyContinue).KeyManagementServiceName
if ($regOffKms) {
    Write-Host "Registry Office KMS   : " -NoNewline; Write-Host "$regOffKms" -ForegroundColor Red
    $offIsCrack = $true
}

# 3. KIEM TRA PORT & SERVICES
Write-Host ""
Write-Host "[3] KIEM TRA HE THONG & CONG MANG CHAY NGAM (GLOBAL)..." -ForegroundColor Green
Write-Host "--------------------------------------------------------------------------"

$kmsServices = Get-Service | Where-Object { $_.Name -like "*KMS*" -or $_.DisplayName -like "*KMS*" -or $_.Name -like "*SppExtCom*" }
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

# 4. KET LUAN
Write-Host ""
Write-Host "==========================================================================" -ForegroundColor Cyan
Write-Host "                             KET LUAN TONG HOP                             " -ForegroundColor Yellow
Write-Host "==========================================================================" -ForegroundColor Cyan

if ($winIsCrack) {
    Write-Host "WINDOWS : [!] CRACK / ACTIVE LAU" -ForegroundColor Red -NoNewline
    Write-Host " (Co dau hieu KMS gia lap / Kenh GVLK / Service ngam)" -ForegroundColor White
} else {
    Write-Host "WINDOWS : [+] CHINH HANG 100%" -ForegroundColor Green -NoNewline
    Write-Host " (Kenh Retail / OEM / HWID / MAK hople)" -ForegroundColor White
}

if ($offLics) {
    if ($offIsCrack) {
        Write-Host "OFFICE  : [!] CRACK / ACTIVE LAU" -ForegroundColor Red -NoNewline
        Write-Host " (Co dau hieu KMS gia lap / Kenh GVLK)" -ForegroundColor White
    } else {
        Write-Host "OFFICE  : [+] CHINH HANG 100%" -ForegroundColor Green -NoNewline
        Write-Host " (Kenh Retail / Subscription / Microsoft 365)" -ForegroundColor White
    }
} else {
    Write-Host "OFFICE  : [?] KHONG XAC DINH" -ForegroundColor Yellow -NoNewline
    Write-Host " (Khong tim thay thong tin giay phep Office)" -ForegroundColor White
}

Write-Host ""
Write-Host "==========================================================================" -ForegroundColor Gray
Write-Host "Nhan phim ENTER de thoat..." -ForegroundColor Yellow
$null = Read-Host