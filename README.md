# Organize-Media

> **Attribution:** Created by **GPT-5 Thinking (ChatGPT)** at the request of **Kristian Beckett**.  
> If you share or reuse this script, please keep this attribution.

PowerShell script to **organize photos and videos** into `Year\Month` folders based on the **best available capture date**, and to align each file's **Created/Modified/Accessed** timestamps to match.

## Features
- Organizes to `YYYY\MM` (e.g., `2023\08`)
- Uses EXIF `DateTimeOriginal` for images (JPG/TIFF/PNG/GIF)
- Uses Windows Shell properties (e.g., **Media created**, **Date taken**) for videos and other formats
- Parses many filename date formats (`YYYYMMDD`, `YYYY-MM-DD`, `IMG_YYYYMMDD_HHMMSS`, `15-Aug-2023`, etc.)
- Falls back to `LastWriteTime` when no metadata is present
- Moves files (not copies) and updates Created/Modified/Accessed timestamps
- Duplicate-safe destination naming

## Usage

```powershell
# Basic (non-recursive)
.\Organize-Media.ps1 -Source "D:\Inbox" -Destination "E:\Library"

# Include subfolders
.\Organize-Media.ps1 -Source "D:\Inbox" -Destination "E:\Library" -Recurse

# Limit processed extensions (optional)
.\Organize-Media.ps1 -Source "D:\Inbox" -Destination "E:\Library" -Extensions ".jpg",".mp4",".mov"
```

## Requirements
- Windows PowerShell 5.1 **or** PowerShell 7+ on Windows
- Read/write permissions on both source and destination folders

## Contributing
Issues and PRs welcome! See **CONTRIBUTING.md**.

## License
MIT © 2025 GPT-5 Thinking (ChatGPT) — created at the request of Kristian Beckett. See **LICENSE** and **NOTICE**.
