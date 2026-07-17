# User Flow Re-design SIMKOPDES Mobile

Berikut adalah rancangan alur pengguna (User Flow) yang disederhanakan.
*Copy blok kode di bawah ini dan paste ke dalam widget Mermaid di Figma.*

```mermaid
graph TD
    A([1. Welcome atau Onboarding])
    B[2. Layar Login atau Daftar]
    C{Akun Sudah Disetujui?}
    D1[3A. Status Keanggotaan - Stepper]
    D2[3B. Dashboard Utama]
    E[4. Hubungi Koperasi atau Bantuan]
    F[5. Profil dan Pengaturan Akun]
    G([Hapus Akun])

    A -->|Klik Selanjutnya| B
    B -->|Submit Kredensial| C
    C -->|Belum atau Proses| D1
    C -->|Sudah Aktif| D2
    D1 -.->|Tanya Admin| E
    D2 -->|Akses Bantuan| E
    D2 -->|Akses Profil| F
    F -->|Kelola Data| G
```

### Penjelasan Elemen untuk Desain Figma:
1. **Welcome / Onboarding**: Layar perkenalan singkat dengan logo dan tombol "Selanjutnya" atau "Mulai".
2. **Login / Daftar**: Form input NIK/Email dan Password.
3. **Status Keanggotaan (State Transisi)**: Jika user baru daftar dan belum di-approve pengurus, mereka dialihkan ke halaman ini. Tampilkan **Progress Stepper** (misal: *Data Dikirim -> Sedang Diverifikasi -> Aktif*) agar user tidak kebingungan menunggu 1 bulan tanpa kabar (berdasarkan ulasan Play Store).
4. **Dashboard Utama**: Jika status sudah aktif, user masuk ke sini. Berisi Kartu Anggota, Ringkasan Simpanan, dan Menu Navigasi bawah.
5. **Hubungi Koperasi**: Jangan sampai kosong/dead-end. Sediakan tombol yang bisa diklik (Actionable) seperti WhatsApp Pengurus, Email, atau Form Aduan.
6. **Profil & Hapus Akun**: Harus ada fitur hapus akun yang jelas untuk mematuhi prinsip kebebasan pengguna (*User Control and Freedom*).
