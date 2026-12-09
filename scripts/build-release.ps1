# Build bản phát hành một file: dist\OffTab-Setup.exe (đã nhúng host + add-in x64/x86).
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
Set-Location $root

function Invoke-Cargo {
    & cargo @args
    if ($LASTEXITCODE -ne 0) { throw "cargo $($args -join ' ') thất bại (exit $LASTEXITCODE)" }
}

Invoke-Cargo build --release -p offtab-host
Invoke-Cargo build --release -p offtab-addin --target x86_64-pc-windows-msvc
Invoke-Cargo build --release -p offtab-addin --target i686-pc-windows-msvc

$payload = Join-Path $root 'target\payload'
New-Item -ItemType Directory -Force $payload | Out-Null
Copy-Item -Force 'target\release\offtab.exe' (Join-Path $payload 'offtab.exe')
Copy-Item -Force 'target\x86_64-pc-windows-msvc\release\offtab_addin.dll' (Join-Path $payload 'offtab_addin_x64.dll')
Copy-Item -Force 'target\i686-pc-windows-msvc\release\offtab_addin.dll' (Join-Path $payload 'offtab_addin_x86.dll')

# build.rs đọc biến này trước thư mục mặc định: ghim về payload vừa dựng, kẻo dùng nhầm payload cũ của shell gọi.
$env:OFFTAB_PAYLOAD_DIR = $payload
Invoke-Cargo build --release -p offtab-setup

$dist = Join-Path $root 'dist'
New-Item -ItemType Directory -Force $dist | Out-Null
$out = Join-Path $dist 'OffTab-Setup.exe'
Copy-Item -Force 'target\release\offtab-setup.exe' $out

$item = Get-Item $out
$hash = (Get-FileHash -Algorithm SHA256 $out).Hash
'{0}  {1:N2} MB ({2} bytes)' -f $out, ($item.Length / 1MB), $item.Length
"SHA-256: $hash"
