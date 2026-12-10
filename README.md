# KantorKu Office (Android)

Aplikasi Android Reader & Editor untuk **Word (`.docx`)**, **Excel (`.xlsx`, `.csv`)**, dan **PowerPoint (`.pptx`)** yang berjalan 100% offline.

## Auto-Update via GitHub Releases

Aplikasi sudah terhubung otomatis ke endpoint GitHub Releases:
`https://api.github.com/repos/mahzumirizal-lab/kantorku-office/releases/latest`

### Cara Rilis Versi Baru
1. Naikkan `versionCode` dan `versionName` di `android/app/build.gradle.kts`.
2. Build APK:
   ```powershell
   npm.cmd run build
   npm.cmd run sync:android
   cd android
   .\gradlew.bat assembleDebug
   ```
3. Buka GitHub repo `mahzumirizal-lab/kantorku-office` -> menu **Releases** -> **Draft a new release**.
4. Isi Tag versi (contoh `v1.2.0`), tulis changelog, lalu upload file `.apk` di bagian **Attach binaries** dan klik **Publish release**.
5. Pengguna yang membuka **KantorKu Office** akan otomatis mendapat notifikasi pembaruan dan bisa langsung **Unduh & Instal** dari dalam aplikasi.
