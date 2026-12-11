# InverScan — Windows 10/11 EXE & Setup Installer

Ushbu loyiha **MIT ochiq kodli litsenziyasi** ostida tarqatiladi (`LICENSE`).

## Antivirus (Windows Defender) nega urushmaydi?
1. **`--onedir --noupx` rejimi:** PyInstaller'ning `--onefile` va `UPX` siqish usullari ko'pincha antiviruslar tomonidan yolg'on signal (false positive) beradi. Biz `--onedir` + `--noupx` ishlatdik.
2. **PE Version Info & Icon:** `version_info.txt` va `inverscan.ico` fayl ichiga rasmiy metadata sifatida tikilgan.
3. **Inno Setup (`PrivilegesRequired=lowest`):** Foydalanuvchidan Admin parol so'ramasdan `%LocalAppData%\Programs\InverScan` papkasiga toza o'rnatiladi, ish stoliga (Desktop) va Start menyuga yorliq qo'shadi.
4. **Ma'lumotlar xavfsizligi:** `scanner_local.db` va `exports/` `%LocalAppData%\InverScan` papkasida saqlanadi — dastur yangilanganda skanerlangan ma'lumotlar o'chib ketmaydi.

## Yig'ishning 2 ta oson usuli:

### 1-usul: GitHub Actions orqali avtomatik (Tavsiya etiladi — 0 so'm)
1. GitHub'da yangi **Public** repository oching (masalan `inverscan-desktop`).
2. Ushbu arxiv ichidagi barcha fayllarni (`.github` papkasi bilan birga) yuklang.
3. GitHub'da **Actions** bo'limiga kiring -> `Build InverScan Windows Installer` avtomatik ishga tushadi (~2 daqiqa).
4. Tayyor **`InverScan_Setup_Windows_x64`** (`InverScan_Setup.exe`) faylini yuklab oling!

### 2-usul: O'z kompyuteringizda (Windows 10/11)
1. [Python 3.11+](https://www.python.org/downloads/) va [Inno Setup 6](https://jrsoftware.org/isdl.php) o'rnating.
2. `build_windows.bat` faylini ikki marta bosing.
3. Tayyor fayl `dist_installer\InverScan_Setup.exe` papkasida paydo bo'ladi.
