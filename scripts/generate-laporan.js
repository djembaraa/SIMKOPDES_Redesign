const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
        Header, Footer, AlignmentType, HeadingLevel, BorderStyle, WidthType,
        ShadingType, PageNumber, VerticalAlign } = require('docx');
const fs = require('fs');
const path = require('path');

// A4: 11906 x 16838 DXA
// Margin 4,3,4,3 cm = top 4, right 3, bottom 4, left 3
// 1 cm ≈ 567 DXA
const CM = 567;
const PAGE_W = 11906;
const MARGIN = { top: 4 * CM, right: 3 * CM, bottom: 4 * CM, left: 3 * CM };
const CONTENT_W = PAGE_W - MARGIN.left - MARGIN.right; // ~8505

const border = { style: BorderStyle.SINGLE, size: 4, color: "000000" };
const borders = { top: border, bottom: border, left: border, right: border };
const noBorder = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const noBorders = { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder };

function t(text, opts = {}) {
  return new TextRun({
    text,
    font: "Times New Roman",
    size: opts.size || 24, // 12pt
    bold: opts.bold || false,
    italics: opts.italics || false,
    color: opts.color || "000000",
  });
}

function p(text, opts = {}) {
  return new Paragraph({
    alignment: opts.align || AlignmentType.JUSTIFIED,
    spacing: { line: 480, after: opts.after ?? 0, before: opts.before ?? 0 }, // double = 480
    indent: opts.indent || {},
    children: [t(text, opts)],
  });
}

function pRuns(runs, opts = {}) {
  return new Paragraph({
    alignment: opts.align || AlignmentType.JUSTIFIED,
    spacing: { line: 480, after: opts.after ?? 0, before: opts.before ?? 0 },
    children: runs.map(r => (typeof r === 'string' ? t(r) : t(r.text, r))),
  });
}

function center(text, opts = {}) {
  return p(text, { ...opts, align: AlignmentType.CENTER });
}

function empty() {
  return new Paragraph({ spacing: { line: 480 }, children: [t("")] });
}

function headingBab(text) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { line: 480, before: 240, after: 240 },
    children: [t(text, { bold: true, size: 24 })],
  });
}

function headingSub(text) {
  return new Paragraph({
    alignment: AlignmentType.LEFT,
    spacing: { line: 480, before: 200, after: 120 },
    children: [t(text, { bold: true, size: 24 })],
  });
}

function cell(text, width, opts = {}) {
  return new TableCell({
    borders,
    width: { size: width, type: WidthType.DXA },
    shading: opts.fill ? { fill: opts.fill, type: ShadingType.CLEAR } : undefined,
    verticalAlign: VerticalAlign.CENTER,
    margins: { top: 60, bottom: 60, left: 80, right: 80 },
    children: [
      new Paragraph({
        alignment: opts.align || AlignmentType.LEFT,
        spacing: { line: 276, after: 0 },
        children: [t(text, { bold: opts.bold || false, size: opts.size || 18 })],
      }),
    ],
  });
}

function makeTable(colWidths, rows) {
  return new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    columnWidths: colWidths,
    rows: rows.map((row, ri) =>
      new TableRow({
        children: row.map((c, ci) =>
          cell(
            typeof c === 'string' ? c : c.text,
            colWidths[ci],
            {
              bold: ri === 0 || (typeof c === 'object' && c.bold),
              fill: ri === 0 ? "D9E2F3" : (typeof c === 'object' && c.fill) || undefined,
              align: (typeof c === 'object' && c.align) || (ri === 0 ? AlignmentType.CENTER : AlignmentType.LEFT),
              size: (typeof c === 'object' && c.size) || (ri === 0 ? 16 : 16),
            }
          )
        ),
      })
    ),
  });
}

function caption(text) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { line: 480, before: 120, after: 200 },
    children: [t(text, { bold: true, size: 22 })],
  });
}

function note(text) {
  return pRuns([{ text: "Catatan: ", bold: true }, { text, italics: true }], { align: AlignmentType.LEFT });
}

function placeholderImg(label) {
  return [
    empty(),
    center(`[ SISIPKAN GAMBAR / SCREENSHOT DI SINI: ${label} ]`, { bold: true, italics: true }),
    empty(),
  ];
}

const doc = new Document({
  styles: {
    default: {
      document: {
        run: { font: "Times New Roman", size: 24 },
      },
    },
  },
  sections: [
    // ========== HALAMAN JUDUL ==========
    {
      properties: {
        page: {
          size: { width: PAGE_W, height: 16838 },
          margin: MARGIN,
        },
      },
      children: [
        empty(), empty(),
        center("RE-DESIGN USER EXPERIENCE APLIKASI", { bold: true }),
        center("SIMKOPDES MOBILE", { bold: true }),
        center("(KOPERASI DESA/KELURAHAN MERAH PUTIH)", { bold: true }),
        empty(), empty(),
        center("Laporan Akhir Re-design UX Aplikasi", { bold: true }),
        empty(), empty(), empty(),
        center("Disusun Oleh:"),
        center("[NAMA LENGKAP] – [NIM] – [KELAS]", { bold: true }),
        empty(),
        center("Dosen Pengampu:"),
        center("Aulia Hamdi, M.Kom – 0628128702"),
        empty(), empty(), empty(), empty(),
        center("PROGRAM STUDI INFORMATIKA", { bold: true }),
        center("FAKULTAS ILMU KOMPUTER", { bold: true }),
        center("UNIVERSITAS AMIKOM PURWOKERTO", { bold: true }),
        center("PURWOKERTO", { bold: true }),
        center("2026", { bold: true }),
        empty(), empty(),
        headingSub("Link Desain & Prototipe (wajib)"),
        p("Link Desain UI (Figma/Stitch): ________________________________"),
        p("Link Prototipe UI: ________________________________"),
        note("Isi link setelah desain di Stitch/Figma selesai. Ganti [NAMA], [NIM], [KELAS] di halaman judul."),
      ],
    },

    // ========== ISI LAPORAN ==========
    {
      properties: {
        page: {
          size: { width: PAGE_W, height: 16838 },
          margin: MARGIN,
        },
      },
      headers: {
        default: new Header({
          children: [
            new Paragraph({
              alignment: AlignmentType.RIGHT,
              children: [t("Laporan Re-design UX — SIMKOPDES Mobile", { size: 18, italics: true })],
            }),
          ],
        }),
      },
      footers: {
        default: new Footer({
          children: [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              children: [
                t("Halaman ", { size: 18 }),
                new TextRun({ children: [PageNumber.CURRENT], font: "Times New Roman", size: 18 }),
              ],
            }),
          ],
        }),
      },
      children: [
        // ---- BAB 1 ----
        headingBab("BAB 1 LATAR BELAKANG & EKSPLORASI MASALAH"),
        headingSub("A. Deskripsi Aplikasi"),
        p("SIMKOPDES Mobile adalah super-app yang dikembangkan oleh Kementerian Koperasi Republik Indonesia melalui Asisten Deputi Digitalisasi. Aplikasi ini mendukung digitalisasi dan peningkatan operasional Koperasi Desa/Kelurahan Merah Putih (KDMP/KDKMP). Fungsi utamanya meliputi akses informasi keanggotaan, simpanan anggota, pelatihan (Corporate University), aduan, pemindaian QR, serta layanan pendukung koperasi secara digital dan terintegrasi."),
        p("Target pengguna utama adalah warga desa/kelurahan yang terdaftar atau akan mendaftar sebagai anggota koperasi, serta pengurus yang membutuhkan akses informasi dan layanan digital. Berdasarkan data Google Play Store, aplikasi SIMKOPDES memiliki rating sekitar 3,4 dari 5 bintang (≤ 3,5) dengan lebih dari 1.000 ulasan, sehingga memenuhi kriteria objek re-design UX pada mata kuliah User Experience."),
        p("Analisis antarmuka current state pada laporan ini dilakukan berdasarkan screenshot resmi di halaman Play Store, deskripsi fitur developer, serta ulasan pengguna publik. Akses penuh fitur dalam aplikasi memerlukan keanggotaan Koperasi Desa/Kelurahan Merah Putih yang tidak dimiliki peneliti; batasan ini dicatat sebagai keterbatasan metodologis dan diganti dengan pendekatan secondary research serta expert review."),
        p("Tautan aplikasi: https://play.google.com/store/apps/details?id=id.kop.merahputih.kdmp_mobile_app", { align: AlignmentType.LEFT }),
        ...placeholderImg("Halaman Play Store menampilkan rating 3,4 bintang (file: 2. halaman-google-play-simkopdes.png)"),
        caption("Gambar 1.1 Screenshot halaman Google Play Store aplikasi SIMKOPDES (rating ≤ 3,5)."),

        headingSub("B. Tabel Analisis Ulasan Play Store"),
        p("Berikut analisis minimal 10 ulasan pengguna yang merepresentasikan keluhan dominan. Teks ulasan disarikan dari screenshot ulasan di folder kerja (2.3–2.9) dan ringkasan keluhan publik di Play Store. Mahasiswa dapat mengganti kutipan dengan salinan teks ulasan asli dari screenshot masing-masing agar 100% sesuai bukti."),
        empty(),
        caption("Tabel 1.1 Analisis Ulasan Play Store"),
        makeTable(
          [500, 1200, 2800, 2000, 2005],
          [
            ["No.", "Nama & Versi", "Teks Ulasan (Rating)", "Identifikasi Pain Point", "Asumsi Akar Masalah"],
            ["1", "SIMKOPDES", "Konfirmasi keanggotaan sudah lebih dari 1 bulan masih proses. (★1)", "[Proses] Status keanggotaan stuck / tidak jelas", "Tidak ada progress indicator, estimasi waktu, atau feedback status transparan"],
            ["2", "SIMKOPDES", "Banyak bug di dalam aplikasi; fitur telepon koperasi hanya menampilkan nomor tidak tersedia. (★2)", "[Functional] Kontak koperasi tidak berfungsi", "Data kontak kosong / integrasi gagal; error handling menyesatkan"],
            ["3", "SIMKOPDES", "Fitur email koperasi juga tidak tersedia / tidak mengarahkan ke pengurus. (★2)", "[Functional] Email koperasi gagal", "Placeholder data / backend kontak tidak terisi"],
            ["4", "SIMKOPDES", "Bisa login dan keluar, tapi tidak bisa hapus akun; tombol hapus akun dulu ada lalu hilang. (★1–2)", "[Akun] Tidak ada / hilangnya fitur hapus akun", "Alur account management tidak lengkap; kontrol privasi lemah"],
            ["5", "SIMKOPDES", "Aplikasi terkesan dibuat asal-asalan. (★1)", "[UX/Kualitas] Persepsi kualitas rendah", "Inkonsistensi UI, bug, dan alur yang membingungkan menurunkan trust"],
            ["6", "SIMKOPDES", "Status keanggotaan membingungkan dibanding pengalaman di versi/app sebelumnya. (★2)", "[Navigasi/Info] Informasi status tidak informatif", "Hierarchy informasi lemah; label status generik"],
            ["7", "SIMKOPDES", "Masih banyak bug meski ada sedikit perkembangan akses situs pelatihan. (★2–3)", "[Stability] Bug mengganggu task utama", "Kurang QA / regression testing sebelum rilis"],
            ["8", "SIMKOPDES", "Proses verifikasi lama tanpa kepastian. (★1)", "[Feedback] Tidak ada kepastian SLA proses", "Sistem notifikasi status tidak memadai"],
            ["9", "SIMKOPDES", "Sulit menghubungi pihak terkait saat ada kendala di app. (★1–2)", "[Support] Bantuan / kontak sulit diakses", "Entry point bantuan tidak menonjol; dead-end UI"],
            ["10", "SIMKOPDES", "Pengalaman keseluruhan mengecewakan untuk super-app koperasi. (★1–2)", "[Holistic UX] Ekspektasi vs realita fitur", "Fitur banyak tetapi prioritas task kritis (status, kontak, akun) belum matang"],
          ]
        ),
        empty(),
        p("Ringkasan pain point utama yang menjadi fokus re-design:"),
        p("(1) Status keanggotaan / konfirmasi lama dan tidak jelas; (2) Fitur hubungi koperasi (telepon/email) gagal atau menampilkan “tidak tersedia”; (3) Alur profil lemah, termasuk ketiadaan atau hilangnya opsi hapus akun."),
        ...placeholderImg("Kumpulan screenshot ulasan buruk (file 2.3 s.d. 2.9)"),

        // ---- BAB 2 ----
        headingBab("BAB 2 RISET PENGGUNA (5W1H)"),
        headingSub("A. Instrumen Wawancara (5W1H)"),
        p("Instrumen wawancara disusun dengan kerangka What, Who, When, Where, Why, dan How untuk menggali pengalaman responden terkait SIMKOPDES atau layanan digital koperasi sejenis. Responden dapat berupa anggota/calon anggota koperasi, warga yang pernah mencoba app, atau pengguna yang merefleksikan keluhan di ulasan (dengan transparansi metode)."),
        empty(),
        caption("Tabel 2.1 Daftar pertanyaan 5W1H"),
        makeTable(
          [600, 1200, 6705],
          [
            ["No.", "Kerangka", "Pertanyaan"],
            ["1", "What", "Apa kendala utama yang Anda alami saat menggunakan aplikasi SIMKOPDES?"],
            ["2", "Who", "Siapa yang biasanya membantu Anda jika mengalami kesulitan di aplikasi (pengurus, keluarga, admin)?"],
            ["3", "When", "Kapan biasanya kendala tersebut muncul (saat daftar, cek status, bayar simpanan, menghubungi koperasi)?"],
            ["4", "Where", "Di mana Anda biasanya mengakses aplikasi (rumah, balai desa, saat rapat koperasi) dan apakah sinyal memengaruhi?"],
            ["5", "Why", "Menurut Anda, mengapa proses keanggotaan atau fitur kontak terasa sulit/membingungkan?"],
            ["6", "How", "Bagaimana alur ideal yang Anda inginkan untuk cek status keanggotaan dan menghubungi pengurus?"],
            ["7", "What", "Informasi apa yang paling Anda butuhkan di layar beranda setelah login?"],
            ["8", "How", "Bagaimana Anda ingin menghapus atau mengelola akun jika tidak lagi menjadi anggota?"],
          ]
        ),
        empty(),
        note("Lakukan wawancara minimal ke beberapa responden, lalu ringkas temuan di bawah tabel (isi setelah wawancara)."),
        p("Ringkasan hasil wawancara: _______________________________________________"),
        p("_________________________________________________________________________"),

        // ---- BAB 3 ----
        headingBab("BAB 3 USER PERSONA & EMPATHY MAP"),
        headingSub("A. Kartu User Persona"),
        p("Dibuat minimal 2 persona berdasarkan pola keluhan ulasan dan karakteristik target pengguna SIMKOPDES."),
        empty(),
        caption("Gambar 3.1 Kartu user persona"),
        p("Persona 1 — Siti Aminah (Calon / Anggota Baru)", { bold: true, align: AlignmentType.LEFT }),
        p("Usia: 34 tahun | Pekerjaan: Ibu rumah tangga / UMKM desa | Lokasi: Desa (percontohan KDMP)", { align: AlignmentType.LEFT }),
        p("Goals: (1) Mengetahui status pendaftaran keanggotaan dengan jelas; (2) Menghubungi pengurus jika ada kendala; (3) Melihat simpanan dan kartu anggota tanpa bingung.", { align: AlignmentType.LEFT }),
        p("Frustration: Proses verifikasi lama tanpa kabar; tombol telepon/email tidak jalan; takut data tersimpan tanpa opsi kelola akun.", { align: AlignmentType.LEFT }),
        p("Tech comfort: Menengah — terbiasa WhatsApp, kurang nyaman dengan form rumit.", { align: AlignmentType.LEFT }),
        empty(),
        p("Persona 2 — Budi Santoso (Anggota Aktif / Pengurus Informal)", { bold: true, align: AlignmentType.LEFT }),
        p("Usia: 42 tahun | Pekerjaan: Petani / pengurus unit usaha desa | Lokasi: Kelurahan", { align: AlignmentType.LEFT }),
        p("Goals: (1) Dashboard cepat untuk cek simpanan & info koperasi; (2) Akses pelatihan singkat; (3) Menyampaikan aduan kelembagaan dengan mudah.", { align: AlignmentType.LEFT }),
        p("Frustration: Bug dan fitur yang “ada di screenshot store” tetapi gagal di lapangan; navigasi terasa berat; tidak ada kepastian status.", { align: AlignmentType.LEFT }),
        p("Tech comfort: Menengah ke rendah — butuh tombol besar, bahasa sederhana, feedback jelas.", { align: AlignmentType.LEFT }),
        ...placeholderImg("Visual kartu persona (opsional, buat di Canva/Figma)"),

        headingSub("B. Empathy Map"),
        p("Empathy map membagi pemahaman pengguna (fokus Persona 1: Siti) ke dalam empat kuadran emosional/perilaku."),
        empty(),
        caption("Gambar 3.2 Kuadran emosional (Empathy Map)"),
        makeTable(
          [4252, 4253],
          [
            ["SAYS (Mengatakan)", "THINKS (Berpikir)"],
            [
              "“Sudah sebulan masih proses.” / “Nomor telepon tidak tersedia.” / “Tidak bisa hapus akun.”",
              "“Apakah pendaftaran saya gagal?” / “Harus ke kantor desa saja?” / “Dataku aman tidak?”",
            ],
            ["DOES (Melakukan)", "FEELS (Merasa)"],
            [
              "Cek app berulang; baca ulasan Play Store; tanya tetangga/pengurus; pertimbangkan uninstall.",
              "Frustrasi, cemas, tidak percaya, putus asa, ingin kepastian.",
            ],
          ]
        ),
        empty(),
        note("Boleh diganti dengan diagram visual 4 kuadran di Figma/Canva, lalu screenshot ke sini."),

        // ---- BAB 4 ----
        headingBab("BAB 4 CURRENT USER JOURNEY MAP (UJM)"),
        p("Pemetaan kondisi saat ini (current state) untuk mendiagnosis titik masalah. Baris emosi menggunakan color coding konseptual: Netral / Frustrasi (merah)."),
        empty(),
        caption("Tabel 4.1 Pemetaan kondisi (Current User Journey Map)"),
        makeTable(
          [1400, 1421, 1421, 1421, 1421, 1421],
          [
            ["Komponen", "Awareness", "Onboarding", "Main Task", "Error / Dead-end", "Exit"],
            ["Tindakan", "Cari SIMKOPDES di Play Store", "Install, buka welcome, login/daftar", "Cek status keanggotaan / hubungi koperasi", "Telepon/email “tidak tersedia”; status stuck", "Beri rating rendah / hapus app / datang offline"],
            ["Touchpoint", "Listing Play Store (rating 3,4)", "Layar welcome & login", "Dashboard, status, kontak, simpanan", "Pesan error / empty state buruk", "Halaman review Play Store"],
            ["Emosi", "Netral–ragu", "Netral–harap", "Frustrasi", "Frustrasi tinggi", "Kecewa"],
            ["Pain Point", "Rating & ulasan negatif", "Ketidakjelasan syarat keanggotaan", "Status tidak transparan; kontak gagal", "Tidak ada solusi di UI", "Tidak ada self-service hapus akun / bantuan"],
            ["Peluang", "Perbaiki first impression & onboarding jujur", "Wizard daftar + checklist dokumen", "Progress status + estimasi + notifikasi", "Kontak fallback (WA/salin nomor) + help center", "Profil lengkap + hapus akun + feedback channel"],
          ]
        ),

        // ---- BAB 5 ----
        headingBab("BAB 5 SOLUSI DESAIN (USER FLOW & WIREFRAME)"),
        headingSub("A. Redesign User Flow"),
        p("Alur baru disederhanakan minimal 5 layar, berfokus pada kepastian status keanggotaan, akses kontak koperasi, dan pengelolaan akun."),
        p("User Flow:", { bold: true, align: AlignmentType.LEFT }),
        center("[Welcome] → [Login / Daftar] → [Status Keanggotaan] → [Dashboard] → [Hubungi Koperasi / Profil]", { bold: true }),
        p("Penjelasan singkat: setelah autentikasi, pengguna diarahkan ke Status Keanggotaan jika belum aktif (progress Diajukan → Verifikasi → Aktif). Setelah aktif, Dashboard menjadi pusat navigasi. Hubungi Koperasi dan Profil (+ Hapus Akun) diakses dari menu cepat atau bottom navigation."),
        ...placeholderImg("Diagram User Flow 5 layar (Figma/Stitch)"),
        caption("Gambar 5.1 User flow minimal 5 layar"),

        headingSub("B. Wireframe Low-Fidelity"),
        p("Wireframe low-fidelity (hitam-putih) dirancang minimal 7 layar dengan pendekatan grid sederhana (4 kolom konseptual pada mobile). Daftar layar:"),
        p("1) Welcome  2) Login/Daftar  3) Status Keanggotaan  4) Dashboard  5) Hubungi Koperasi  6) Profil (+ Hapus Akun)  7) Simpanan Anggota", { align: AlignmentType.LEFT }),
        p("Komponen kunci per layar: header, area konten primer, primary button, secondary action, dan bottom nav (pada layar utama)."),
        ...placeholderImg("Wireframe low-fi 7 layar (grid, hitam-putih)"),
        caption("Gambar 5.2 Wireframe low-fidelity"),

        // ---- BAB 6 ----
        headingBab("BAB 6 UI KIT & HIGH-FIDELITY DESIGN"),
        headingSub("A. UI Kit (Design System)"),
        p("Standarisasi elemen visual untuk menjaga konsistensi re-design SIMKOPDES Mobile."),
        p("Color Styles:", { bold: true, align: AlignmentType.LEFT }),
        p("Primary (Teal/Hijau tua): #0B5C5A | Secondary: #1A7A76 | Neutral: #F5F7F7, #E5EAEA, #333333 | Success: #2E7D32 | Error/Danger: #C62828 | Warning: #F9A825", { align: AlignmentType.LEFT }),
        p("Text Styles:", { bold: true, align: AlignmentType.LEFT }),
        p("H1 28–32px Bold | H2 20–22px SemiBold | Body 14–16px Regular | Caption 12px Regular | Button label 14–16px SemiBold", { align: AlignmentType.LEFT }),
        p("Components:", { bold: true, align: AlignmentType.LEFT }),
        p("Button Primary (filled teal), Button Secondary (outline), Button Danger (hapus akun), Input field, Card, Badge status, Progress stepper, Bottom navigation.", { align: AlignmentType.LEFT }),
        ...placeholderImg("UI Kit / Design System dari Stitch atau Figma"),
        caption("Gambar 6.1 Desain sistem (UI Kit)"),

        headingSub("B. High-Fidelity UI Design"),
        p("Desain high-fidelity minimal 3 layar utama (disarankan lebih) dengan ikonografi konsisten dan hierarki visual jelas. Prioritas layar: (1) Status Keanggotaan, (2) Dashboard, (3) Hubungi Koperasi; ditambah Welcome, Login, dan Profil bila memungkinkan."),
        p("Prinsip perbaikan: proximity untuk mengelompokkan info terkait; white space memadai; hindari border berlebih; feedback status eksplisit; tombol aksi kritis berukuran besar dan berlabel jelas."),
        ...placeholderImg("High-fidelity minimal 3 layar utama (hasil Stitch → Figma)"),
        caption("Gambar 6.2 High-Fidelity UI Design"),
        p("Link Desain UI: ________________________________", { align: AlignmentType.LEFT }),
        p("Link Prototipe UI: ________________________________", { align: AlignmentType.LEFT }),

        // ---- BAB 7 ----
        headingBab("BAB 7 EVALUASI & USABILITY TESTING"),
        headingSub("A. Tabel Evaluasi Heuristik (Tukar Karya)"),
        p("Audit desain (karya sendiri atau tukar dengan teman) menggunakan 10 Prinsip Heuristik Nielsen. Contoh baris di bawah dilengkapi setelah ada desain high-fi; ganti dengan temuan aktual."),
        empty(),
        caption("Tabel 7.1 Evaluasi Heuristik"),
        makeTable(
          [1400, 1400, 2200, 2305, 1200],
          [
            ["Nama Layar", "Screenshot", "Prinsip yang Dilanggar", "Deskripsi Masalah UI", "Severity (1–4)"],
            ["Status Keanggotaan (current)", "[sisipkan]", "#1 Visibility of system status", "Status proses tidak menampilkan progres/estimasi", "3"],
            ["Hubungi Koperasi (current)", "[sisipkan]", "#9 Help users recognize/diagnose/recover errors", "Pesan “tidak tersedia” tanpa alternatif solusi", "3"],
            ["Profil / Akun (current)", "[sisipkan]", "#3 User control and freedom", "Tidak ada jalur hapus akun / kontrol data", "3"],
            ["[Desain teman – isi]", "[sisipkan]", "[No. prinsip Nielsen]", "[deskripsi]", "[1–4]"],
          ]
        ),
        empty(),
        note("Lengkapi baris tukar karya setelah review desain milik teman/kelompok lain."),

        headingSub("B. Log Observasi Usability Testing (UT)"),
        p("Pengujian terhadap minimal 3 responden pada prototipe re-design. Task contoh: (T1) Login dan temukan status keanggotaan; (T2) Hubungi koperasi; (T3) Temukan opsi hapus akun di profil."),
        empty(),
        caption("Tabel 7.2 Usability testing"),
        makeTable(
          [1500, 1000, 1000, 2805, 2200],
          [
            ["Nama Responden", "Nomor Task", "Status", "Kutipan Langsung (Verbatim)", "Observasi Non-Verbal"],
            ["R1 ([Nama])", "Task 1", "Pass/Fail", "[isi setelah UT]", "[isi]"],
            ["R1 ([Nama])", "Task 2", "Pass/Fail", "[isi setelah UT]", "[isi]"],
            ["R2 ([Nama])", "Task 1", "Pass/Fail", "[isi setelah UT]", "[isi]"],
            ["R2 ([Nama])", "Task 2", "Pass/Fail", "[isi setelah UT]", "[isi]"],
            ["R3 ([Nama])", "Task 1", "Pass/Fail", "[isi setelah UT]", "[isi]"],
            ["R3 ([Nama])", "Task 3", "Pass/Fail", "[isi setelah UT]", "[isi]"],
          ]
        ),

        headingSub("C. Kalkulasi System Usability Scale (SUS)"),
        p("Responden mengisi 10 butir kuesioner SUS (skala 1–5). Rumus:"),
        center("Skor SUS = [(Σ item ganjil − 1) + (Σ (5 − item genap))] × 2,5", { bold: true }),
        p("Isi skor per responden setelah pengujian:"),
        makeTable(
          [2126, 2126, 2126, 2127],
          [
            ["Responden", "Skor mentah (rumus)", "Skor SUS", "Interpretasi singkat"],
            ["R1", "[hitung]", "[0–100]", "—"],
            ["R2", "[hitung]", "[0–100]", "—"],
            ["R3", "[hitung]", "[0–100]", "—"],
            ["Rata-rata", "—", "[isi]", "Grade / Acceptability"],
          ]
        ),
        empty(),
        p("Hasil rata-rata SUS: ________  |  Interpretasi: ________ (mis. Acceptable / Good)."),

        // ---- BAB 8 ----
        headingBab("BAB 8 KESIMPULAN"),
        p("Aplikasi SIMKOPDES Mobile sebagai super-app Koperasi Desa/Kelurahan Merah Putih memiliki rating Play Store sekitar 3,4 (≤ 3,5) dan sejumlah keluhan berulang terkait kejelasan status keanggotaan, kegagalan fitur hubungi koperasi, serta kelemahan pengelolaan akun. Melalui re-design UX, diusulkan alur yang menekankan transparansi status (stepper + estimasi), kontak koperasi yang actionable, serta profil dengan kontrol hapus akun."),
        p("User flow disederhanakan minimal lima layar inti (Welcome, Login/Daftar, Status Keanggotaan, Dashboard, Hubungi Koperasi/Profil), didukung UI Kit konsisten dan high-fidelity design. Evaluasi heuristik dan usability testing (minimal tiga responden) beserta skor SUS digunakan untuk mengukur efektivitas desain baru dibandingkan pain point current state."),
        p("Keterbatasan penelitian meliputi akses terbatas ke fitur in-app yang memerlukan keanggotaan resmi, sehingga analisis current UI ditopang screenshot store, ulasan publik, dan secondary research. Pengembangan lanjutan disarankan mencakup pengujian dengan anggota koperasi aktual dan iterasi berdasarkan temuan SUS."),
        empty(),
        headingSub("Lampiran / File Pendukung"),
        p("Folder kerja screenshot: Desktop\\ux-testing", { align: AlignmentType.LEFT }),
        p("Format pengumpulan akhir: PDF dengan nama NIM_Nama_LaporanRedesignUX.pdf", { align: AlignmentType.LEFT }),
        p("Margin: 4, 3, 4, 3 cm | Font: Times New Roman 12 pt | Spasi: 2", { align: AlignmentType.LEFT }),
        p("Upload: https://s.id/UAS UX (folder kelas masing-masing)", { align: AlignmentType.LEFT }),
        empty(),
        center("— Akhir Laporan (lengkapi bagian bertanda [ ] dan sisipan gambar) —", { italics: true }),
      ],
    },
  ],
});

const out = path.join("C:", "Users", "djemb", "Desktop", "ux-testing", "Laporan_Redesign_UX_SIMKOPDES.docx");
Packer.toBuffer(doc).then((buffer) => {
  fs.writeFileSync(out, buffer);
  console.log("OK:", out);
}).catch((e) => {
  console.error(e);
  process.exit(1);
});
