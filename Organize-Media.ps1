<#
Organizes photos & videos into Year\Month (YYYY\MM) using the best available capture date.

Priority:
  Images: EXIF DateTimeOriginal -> Shell "Date taken" -> Filename -> LastWriteTime
  Videos: Shell "Media created" (and friends) -> Filename -> LastWriteTime

Moves files (not copies) and aligns file timestamps to the chosen date.

Examples:
  .\Organize-Media.ps1 -Source "D:\Inbox" -Destination "E:\Library"
  .\Organize-Media.ps1 -Source "D:\Inbox" -Destination "E:\Library" -Recurse
#>

[CmdletBinding()]
param(
  [Parameter(Mandatory=$true)]
  [ValidateScript({ Test-Path $_ -PathType Container })]
  [string]$Source,

  [Parameter(Mandatory=$true)]
  [string]$Destination,

  [switch]$Recurse,

  # Extend/trim as needed
  [string[]]$Extensions = @(
    ".jpg",".jpeg",".tif",".tiff",".png",".gif",".heic",".dng",".cr2",".nef",".arw",
    ".mp4",".mov",".m4v",".avi",".mkv",".mts",".m2ts",".3gp",".3g2",".wmv",".mpg",".mpeg"
  )
)

New-Item -ItemType Directory -Path $Destination -Force | Out-Null

# --- Helpers ------------------------------------------------------------------

function Get-DateFromShellColumn {
  param(
    [string]$Path,
    [string[]]$PreferredLabels  # ordered list of property column labels to try
  )
  try {
    $shell  = New-Object -ComObject Shell.Application
    $folder = $shell.Namespace((Split-Path $Path))
    $file   = $folder.ParseName((Split-Path $Path -Leaf))
    if (-not $folder -or -not $file) { return $null }

    # Map visible column labels to their indexes (labels are localized; we probe text)
    $labelToIndex = @{}
    for ($i=0; $i -lt 400; $i++) {
      $hdr = $folder.GetDetailsOf($null,$i)
      if (-not [string]::IsNullOrWhiteSpace($hdr)) {
        $labelToIndex[$hdr] = $i
      }
    }

    foreach ($want in $PreferredLabels) {
      # find an index whose header equals (case-insensitive)
      $idx = ($labelToIndex.Keys | Where-Object { $_.ToLower() -eq $want.ToLower() } | Select-Object -First 1)
      if ($idx) {
        $val = $folder.GetDetailsOf($file, $labelToIndex[$idx])
        if (-not [string]::IsNullOrWhiteSpace($val)) {
          if ([datetime]::TryParse($val, [ref]([datetime]$dt))) { return $dt }
        }
      }
    }
  } catch { }
  return $null
}

function Get-DateTaken {
  param([string]$Path)

  $ext = [IO.Path]::GetExtension($Path).ToLowerInvariant()
  $imageExts = @(".jpg",".jpeg",".tif",".tiff",".png",".gif",".heic",".dng",".cr2",".nef",".arw")
  $videoExts = @(".mp4",".mov",".m4v",".avi",".mkv",".mts",".m2ts",".3gp",".3g2",".wmv",".mpg",".mpeg")

  if ($imageExts -contains $ext) {
    # Try EXIF via System.Drawing for common formats (JPG/TIFF/PNG/GIF)
    if (@(".jpg",".jpeg",".tif",".tiff",".png",".gif") -contains $ext) {
      try {
        Add-Type -AssemblyName System.Drawing -ErrorAction Stop
        $img = [System.Drawing.Image]::FromFile($Path)
        try {
          foreach ($t in 0x9003, 0x0132) {  # DateTimeOriginal, DateTime
            $pi = $img.PropertyItems | Where-Object { $_.Id -eq $t } | Select-Object -First 1
            if ($pi) {
              $raw = [System.Text.Encoding]::ASCII.GetString($pi.Value).Trim([char]0)
              # "yyyy:MM:dd HH:mm:ss" -> parseable
              $norm = $raw -replace ":", "-", 2
              if ([datetime]::TryParse($norm, [Globalization.CultureInfo]::InvariantCulture, [ref]([datetime]$dtExif))) {
                return $dtExif, "EXIF DateTimeOriginal/DateTime"
              }
            }
          }
        } finally { $img.Dispose() }
      } catch { }
    }

    # Shell "Date taken" for images (localized labels we try by exact header text)
    $imageLabels = @("Date taken","Date Taken","Aufnahmedatum","撮影日時","Data de captura","Fecha de captura")
    $dtShell = Get-DateFromShellColumn -Path $Path -PreferredLabels $imageLabels
    if ($dtShell) { return $dtShell, "Shell Date taken" }
  }

  if ($videoExts -contains $ext) {
    # Video-friendly columns, ordered by desirability
    $videoLabels = @(
      "Media created",
      "Date taken",
      "Date encoded",
      "Date acquired",
      "Content created",
      "Date created",
      "Date"
    )
    $dtVid = Get-DateFromShellColumn -Path $Path -PreferredLabels $videoLabels
    if ($dtVid) { return $dtVid, "Shell Media/Date columns" }
  }

  return $null
}

function Get-DateFromFilename {
  param([string]$FileName)

  $monMap = @{
    jan=1; feb=2; mar=3; apr=4; may=5; jun=6; jul=7; aug=8; sep=9; sept=9; oct=10; nov=11; dec=12
  }

  $patterns = @(
    # YYYYMMDD[HHmmss]
    '\b(?<year>19|20\d{2})(?<month>\d{2})(?<day>\d{2})(?:[_\- ]?(?<hour>\d{2})(?<minute>\d{2})(?<second>\d{2}))?\b',
    # YYYY[-_. ]MM[-_. ]DD[ time ]
    '\b(?<year>19|20\d{2})[-_\. ](?<month>\d{2})[-_\. ](?<day>\d{2})(?:[Tt _\.\-](?<hour>\d{2})[:\-]?(?<minute>\d{2})[:\-]?(?<second>\d{2}))?\b',
    # DD[-_. ]MM[-_. ]YYYY[ time ]
    '\b(?<day>\d{2})[-_\. ](?<month>\d{2})[-_\. ](?<year>19|20\d{2})(?:[Tt _\.\-](?<hour>\d{2})[:\-]?(?<minute>\d{2})[:\-]?(?<second>\d{2}))?\b',
    # Vendor-ish prefixes: IMG/PXL/VID/MOV/DSC/etc.
    '\b(?:IMG|PXL|VID|MOV|DSC|IMG_E|PHOTO|WA|Signal|WhatsApp|Snapseed|Snapchat|FB)[-_ ]?(?<year>19|20\d{2})(?<month>\d{2})(?<day>\d{2})(?:[_\- ]?(?<hour>\d{2})(?<minute>\d{2})(?<second>\d{2}))?\b',
    # Month words (e.g., 15-Aug-2023, Aug 15 2023)
    '\b(?<day>\d{1,2})[-_ ]?(?<monword>Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[-_ ,]?(?<year>19|20\d{2})\b',
    '\b(?<monword>Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[-_ ,]?(?<day>\d{1,2})[-_ ,]+(?<year>19|20\d{2})\b'
  )

  foreach ($pat in $patterns) {
    $m = [regex]::Match($FileName, $pat, 'IgnoreCase')
    if ($m.Success) {
      $yr  = [int]$m.Groups['year'].Value
      $dy  = if ($m.Groups['day'].Success) { [int]$m.Groups['day'].Value } else { 1 }
      $mn  = 1
      if ($m.Groups['month'].Success) {
        $mn = [int]$m.Groups['month'].Value
      } elseif ($m.Groups['monword'].Success) {
        $key = $m.Groups['monword'].Value.ToLowerInvariant()
        if (-not $monMap.ContainsKey($key)) { continue }
        $mn = $monMap[$key]
      }
      $hh = if ($m.Groups['hour'].Success)   { [int]$m.Groups['hour'].Value }   else { 0 }
      $mm = if ($m.Groups['minute'].Success) { [int]$m.Groups['minute'].Value } else { 0 }
      $ss = if ($m.Groups['second'].Success) { [int]$m.Groups['second'].Value } else { 0 }

      try { return [datetime]::new($yr,$mn,$dy,$hh,$mm,$ss), "Filename Date" } catch { }
    }
  }
  return $null
}

function Get-UniquePath {
  param(
    [string]$TargetDir,
    [string]$FileName,
    [datetime]$When
  )
  $base = [IO.Path]::GetFileNameWithoutExtension($FileName)
  $ext  = [IO.Path]::GetExtension($FileName)
  $dest = Join-Path $TargetDir $FileName
  if (-not (Test-Path $dest)) { return $dest }

  $stamp = $When.ToString("yyyyMMdd_HHmmss")
  $candidate = Join-Path $TargetDir ("{0}_{1}{2}" -f $base,$stamp,$ext)
  if (-not (Test-Path $candidate)) { return $candidate }

  $i = 1
  do {
    $candidate = Join-Path $TargetDir ("{0}_{1}{2}" -f $base,$i,$ext)
    $i++
  } while (Test-Path $candidate)
  return $candidate
}

# --- Main ---------------------------------------------------------------------

$files = Get-ChildItem -Path $Source -File -Recurse:$Recurse |
  Where-Object { $Extensions -contains $_.Extension.ToLowerInvariant() }

if (-not $files) {
  Write-Host "No matching files found in '$Source' (extensions: $($Extensions -join ', '))."
  return
}

$report = [System.Collections.Generic.List[object]]::new()

foreach ($f in $files) {
  $dateInfo = Get-DateTaken -Path $f.FullName
  $taken = $null; $sourceUsed = $null
  if ($dateInfo) { $taken = $dateInfo[0]; $sourceUsed = $dateInfo[1] }

  if (-not $taken) {
    $fnameInfo = Get-DateFromFilename -FileName $f.Name
    if ($fnameInfo) { $taken = $fnameInfo[0]; $sourceUsed = $fnameInfo[1] }
  }
  if (-not $taken) { $taken = $f.LastWriteTime; $sourceUsed = "LastWriteTime (fallback)" }

  $year = $taken.Year
  $month = "{0:00}" -f $taken.Month
  $targetDir = Join-Path $Destination (Join-Path $year $month)
  New-Item -ItemType Directory -Path $targetDir -Force | Out-Null

  $targetPath = Get-UniquePath -TargetDir $targetDir -FileName $f.Name -When $taken

  Move-Item -LiteralPath $f.FullName -Destination $targetPath

  # Sync filesystem timestamps
  [System.IO.File]::SetCreationTime($targetPath, $taken)
  [System.IO.File]::SetLastWriteTime($targetPath, $taken)
  [System.IO.File]::SetLastAccessTime($targetPath, $taken)

  $report.Add([pscustomobject]@{
    FileName    = $f.Name
    DateUsed    = $taken
    DateSource  = $sourceUsed
    Destination = $targetPath
  })
}

$report | Sort-Object DateUsed, FileName | Format-Table -AutoSize
Write-Host ""
Write-Host "Done. Moved $($report.Count) file(s) into '$Destination'."
