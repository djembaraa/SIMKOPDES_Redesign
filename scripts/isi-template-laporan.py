# -*- coding: utf-8 -*-
"""
Isi Template Laporan UX mengikuti GAYA laporan contoh:
23SA11A016_SandiWinarno_LaporanRedesignUX.pdf
- Times New Roman 12pt
- Spasi 2 (double)
- Rata kiri-kanan (justify)
- Indent paragraf pertama ~1,27 cm
- Gaya bahasa formal/akademis
- Struktur template ASLI tetap (DAFTAR ISI, tabel, gambar)
"""
import copy
import shutil
from docx import Document
from docx.shared import Pt, Cm, Twips
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

SRC = r"C:\Users\djemb\Downloads\Template Laporan UX.docx"
OUT = r"C:\Users\djemb\Desktop\ux-testing\Laporan_Redesign_UX_SIMKOPDES.docx"


def set_run_font(run, size=12, bold=None, italic=None, name="Times New Roman"):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if italic is not None:
        run.font.italic = italic


def clear_runs_keep_one(paragraph):
    if not paragraph.runs:
        return paragraph.add_run("")
    for r in paragraph.runs[1:]:
        r.text = ""
    return paragraph.runs[0]


def set_para(
    paragraph,
    text,
    *,
    bold=False,
    italic=False,
    align=None,
    first_indent=False,
    space_before=0,
    space_after=0,
    size=12,
    center=False,
):
    """Set teks + format gaya laporan contoh (TNR 12, spasi 2, justify/indent)."""
    run = clear_runs_keep_one(paragraph)
    run.text = text
    set_run_font(run, size=size, bold=bold, italic=italic)

    pf = paragraph.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.DOUBLE
    pf.line_spacing = 2.0
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)

    if center or align == WD_ALIGN_PARAGRAPH.CENTER:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf.first_line_indent = Cm(0)
    elif align == WD_ALIGN_PARAGRAPH.LEFT:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf.first_line_indent = Cm(0)
    else:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf.first_line_indent = Cm(1.27) if first_indent else Cm(0)


def set_title_mixed(paragraph, parts):
    """parts: list of (text, bold, italic) for title with italic foreign words."""
    # clear existing runs
    if paragraph.runs:
        paragraph.runs[0].text = ""
        for r in paragraph.runs[1:]:
            r.text = ""
    else:
        paragraph.add_run("")

    # rebuild runs
    # remove all runs by setting first empty then add
    p = paragraph._p
    for child in list(p):
        if child.tag == qn("w:r"):
            p.remove(child)

    for text, bold, italic in parts:
        run = paragraph.add_run(text)
        set_run_font(run, size=12, bold=bold, italic=italic)

    pf = paragraph.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.DOUBLE
    pf.line_spacing = 2.0
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.first_line_indent = Cm(0)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER


def set_cell_text(cell, text, bold=False, size=10, center=False):
    """Isi cell tabel; font sedikit lebih kecil agar mirip contoh (tabel rapat)."""
    # keep first paragraph only content
    p0 = cell.paragraphs[0]
    if not p0.runs:
        p0.add_run(text)
    else:
        p0.runs[0].text = text
        for r in p0.runs[1:]:
            r.text = ""
    for r in p0.runs:
        set_run_font(r, size=size, bold=bold)
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.LEFT
    p0.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    p0.paragraph_format.line_spacing = 1.0
    p0.paragraph_format.space_before = Pt(2)
    p0.paragraph_format.space_after = Pt(2)
    p0.paragraph_format.first_line_indent = Cm(0)
    # clear extra paragraphs
    for p in cell.paragraphs[1:]:
        for r in p.runs:
            r.text = ""


def clone_row(table, row_idx=1):
    tr = table.rows[row_idx]._tr
    new_tr = copy.deepcopy(tr)
    table._tbl.append(new_tr)
    return table.rows[-1]


def ensure_table_rows(table, total_rows):
    while len(table.rows) < total_rows:
        clone_row(table, min(1, len(table.rows) - 1))


def shade_header_row(row, color="5B9BD5"):
    """Header biru mirip contoh teman."""
    for cell in row.cells:
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:fill"), color)
        shd.set(qn("w:val"), "clear")
        # remove old shd
        for old in tcPr.findall(qn("w:shd")):
            tcPr.remove(old)
        tcPr.append(shd)


def main():
    shutil.copy2(SRC, OUT)
    doc = Document(OUT)
    paras = doc.paragraphs

    # ---------- Margin sesuai catatan: 4, 3, 4, 3 cm ----------
    for sec in doc.sections:
        sec.top_margin = Cm(4)
        sec.right_margin = Cm(3)
        sec.bottom_margin = Cm(4)
        sec.left_margin = Cm(3)

    # ========== HALAMAN JUDUL (gaya Sandi) ==========
    # Judul utama: foreign words italic
    set_title_mixed(
        paras[0],
        [
            ("LAPORAN AKHIR ", True, False),
            ("RE-DESIGN USER EXPERIENCE", True, True),
            (" APLIKASI", True, False),
        ],
    )
    set_title_mixed(
        paras[1],
        [
            ("SIMKOPDES ", True, False),
            ("MOBILE", True, True),
        ],
    )
    # biarkan para lain (HALAMAN JUDUL, logo area, dsb.)
    set_para(paras[5], "Laporan Akhir Re-design UX Aplikasi", center=True, size=12)
    set_para(paras[11], "Disusun Oleh:", center=True)
    set_para(paras[12], "[NAMA LENGKAP] – [NIM] – [KELAS]", bold=True, center=True)
    set_para(paras[14], "Dosen Pengampu:", center=True)
    set_para(paras[15], "Aulia Hamdi, M.Kom – 0628128702", bold=True, center=True)
    set_para(paras[19], "PROGRAM STUDI INFORMATIKA", bold=True, center=True)
    set_para(paras[20], "FAKULTAS ILMU KOMPUTER", bold=True, center=True)
    set_para(paras[21], "UNIVERSITAS AMIKOM PURWOKERTO", bold=True, center=True)
    set_para(paras[22], "PURWOKERTO", bold=True, center=True)
    set_para(paras[23], "2026", bold=True, center=True)

    # ========== BAB 1 ==========
    # Heading LATAR BELAKANG — biarkan style heading, pastikan teks
    set_para(
        paras[45],
        "LATAR BELAKANG & EKSPLORASI MASALAH",
        bold=True,
        center=True,
        size=12,
    )
    set_para(paras[47], "A. Deskripsi Aplikasi", bold=True, align=WD_ALIGN_PARAGRAPH.LEFT)

    # Gaya paragraf: formal, multi-paragraf, first-line indent (seperti contoh)
    # Template cuma 1 slot para 48 → gabung 2 paragraf dengan \n\n tidak ideal di docx.
    # Pakai satu alur formal panjang yang rapi (2–3 alinea digabung dengan spasi logis).
    set_para(
        paras[48],
        "Aplikasi yang dipilih sebagai objek analisis dalam studi kasus ini adalah "
        "SIMKOPDES Mobile. Aplikasi ini merupakan super-app yang dikembangkan oleh "
        "Kementerian Koperasi Republik Indonesia melalui Asisten Deputi Digitalisasi, "
        "sebagai bagian dari inisiatif digitalisasi Koperasi Desa/Kelurahan Merah Putih "
        "(KDMP/KDKMP). Fungsi utamanya meliputi pengelolaan informasi keanggotaan, "
        "simpanan anggota, akses pelatihan (Kemenkop Corporate University), pengajuan "
        "aduan, pemindaian QR, serta layanan pendukung koperasi secara digital dan "
        "terintegrasi. Target pengguna aplikasi ini mencakup warga desa/kelurahan yang "
        "terdaftar atau akan mendaftar sebagai anggota koperasi, serta pengurus yang "
        "membutuhkan akses informasi dan layanan digital di tingkat desa/kelurahan.",
        first_indent=True,
    )

    set_para(
        paras[49],
        "B. Tabel Analisis Ulasan Play Store",
        bold=True,
        align=WD_ALIGN_PARAGRAPH.LEFT,
    )

    set_para(
        paras[50],
        "Meskipun menargetkan transformasi digital koperasi di tingkat desa, aplikasi ini "
        "saat ini memiliki rating rata-rata 3,4 dengan total lebih dari 1.000 ulasan di "
        "Google Play Store. Hal ini menjadikannya memenuhi kriteria empiris (rating ≤ 3,5) "
        "untuk dieksplorasi. Ulasan pengguna secara konsisten menunjukkan pola permasalahan "
        "pada kejelasan status keanggotaan, kegagalan fitur hubungi koperasi (telepon/email), "
        "kelemahan pengelolaan akun (termasuk opsi hapus akun), serta stabilitas fitur yang "
        "dinilai belum matang. Analisis antarmuka current state didukung screenshot resmi "
        "Play Store, deskripsi fitur developer, dan ulasan publik. Akses penuh fitur dalam "
        "aplikasi memerlukan keanggotaan resmi koperasi yang tidak dimiliki peneliti, "
        "sehingga batasan ini dicatat sebagai keterbatasan metodologis. Tautan aplikasi: "
        "https://play.google.com/store/apps/details?id=id.kop.merahputih.kdmp_mobile_app",
        first_indent=True,
    )

    set_para(
        paras[51],
        "Tabel 1.1 Analisis Ulasan Play Store.",
        bold=True,
        center=True,
    )

    # ========== BAB 2 ==========
    set_para(paras[53], "RISET PENGGUNA (5W1H)", bold=True, center=True)
    set_para(paras[55], "A. Instrumen Wawancara (5W1H)", bold=True, align=WD_ALIGN_PARAGRAPH.LEFT)
    set_para(
        paras[56],
        "Daftar pertanyaan wawancara berikut disusun berdasarkan kerangka 5W1H untuk "
        "menggali pengalaman penggunaan aplikasi secara mendalam. Responden diarahkan "
        "untuk merefleksikan kendala saat login/daftar, memeriksa status keanggotaan, "
        "menghubungi pengurus koperasi, serta mengelola akun pada aplikasi SIMKOPDES Mobile.",
        first_indent=True,
    )
    set_para(paras[57], "Tabel 2.1 Daftar pertanyaan 5W1H.", bold=True, center=True)

    # ========== BAB 3 ==========
    set_para(paras[59], "USER PERSONA & EMPATHY MAP", bold=True, center=True)
    set_para(paras[61], "A. Kartu User Persona", bold=True, align=WD_ALIGN_PARAGRAPH.LEFT)
    set_para(
        paras[62],
        "User persona disusun berdasarkan pola keluhan pada ulasan Play Store serta "
        "karakteristik target pengguna SIMKOPDES. Minimal dua persona mewakili calon/"
        "anggota baru dan anggota aktif di tingkat desa/kelurahan. Visual kartu persona "
        "disajikan pada Gambar 3.1 (ganti gambar contoh template dengan desain kartu "
        "persona yang telah dibuat).",
        first_indent=True,
    )
    set_para(paras[64], "Gambar 3.1 Kartu user persona.", bold=True, center=True)
    set_para(paras[65], "B. Empathy Map", bold=True, align=WD_ALIGN_PARAGRAPH.LEFT)
    set_para(
        paras[66],
        "Empathy map membagi pemahaman pengguna ke dalam empat kuadran emosional untuk "
        "memperdalam diagnosis masalah. Kuadran SAYS merekam keluhan verbal (proses "
        "keanggotaan lama, kontak tidak tersedia, akun sulit dikelola). Kuadran THINKS "
        "mencerminkan keraguan terhadap status pendaftaran dan keamanan data. Kuadran DOES "
        "menggambarkan perilaku cek berulang, bertanya ke pengurus, hingga mempertimbangkan "
        "uninstall. Kuadran FEELS menyoroti frustrasi, kecemasan, dan hilangnya kepercayaan. "
        "Sesuaikan Gambar 3.2 di bawah dengan kuadran tersebut.",
        first_indent=True,
    )
    set_para(paras[68], "Gambar 3.2 Kuadran emosional.", bold=True, center=True)

    # ========== BAB 4 ==========
    set_para(paras[70], "CURRENT USER JOURNEY MAP (UJM)", bold=True, center=True)
    set_para(
        paras[72],
        "Pemetaan kondisi saat ini dilakukan untuk mendiagnosis titik masalah pengguna. "
        "Gunakan color coding pada baris Emosi: Hijau (lancar), Netral, atau Merah "
        "(frustrasi). Journey difokuskan pada alur awareness di Play Store, onboarding "
        "login/daftar, main task pengecekan status keanggotaan dan hubungi koperasi, "
        "situasi error/dead-end, hingga exit (rating rendah atau uninstall).",
        first_indent=True,
    )
    set_para(paras[73], "Tabel 4.1 Pemetaan kondisi.", bold=True, center=True)

    # ========== BAB 5 ==========
    set_para(paras[75], "SOLUSI DESAIN (USER FLOW & WIREFRAME)", bold=True, center=True)
    set_para(paras[77], "A. Redesign User Flow", bold=True, align=WD_ALIGN_PARAGRAPH.LEFT)
    set_para(
        paras[78],
        "Alur baru yang disederhanakan dari minimal 5 kotak layar untuk skenario aktivasi "
        "dan pemantauan keanggotaan serta akses bantuan: [Welcome/Onboarding] → "
        "[Login/Daftar] → [Status Keanggotaan] → [Dashboard] → [Hubungi Koperasi / Profil "
        "(+ Hapus Akun)]. Setelah autentikasi, pengguna diarahkan ke Status Keanggotaan "
        "apabila belum aktif, dengan progress Diajukan → Sedang Diverifikasi → Aktif. "
        "Setelah aktif, Dashboard menjadi pusat navigasi layanan koperasi.",
        first_indent=True,
    )
    set_para(paras[80], "Gambar 5.1 User flow 5 layer.", bold=True, center=True)
    set_para(paras[81], "B. Wireframe Low-Fidelity", bold=True, align=WD_ALIGN_PARAGRAPH.LEFT)
    set_para(
        paras[82],
        "Sketsa digital (hitam-putih) minimal 7 layar menggunakan grid 4 kolom untuk "
        "memvisualisasikan perbaikan kejelasan status, kontak koperasi yang actionable, "
        "serta kelengkapan alur profil/hapus akun pada re-design SIMKOPDES Mobile.",
        first_indent=True,
    )
    set_para(
        paras[83],
        "1. Welcome/Onboarding — Atas: logo SIMKOPDES Mobile. Tengah: judul sambutan dan "
        "subteks manfaat. Bawah: tombol utama “Selanjutnya”. Kunci perbaikan: onboarding "
        "singkat tanpa overload informasi.",
        first_indent=True,
    )
    set_para(
        paras[84],
        "2–7. Login/Daftar; Status Keanggotaan (stepper + estimasi + nomor pengajuan); "
        "Dashboard (kartu anggota, ringkasan simpanan, menu cepat 4 kolom, bottom nav); "
        "Hubungi Koperasi (Telepon/Email aktif + alamat); Profil (+ Hapus Akun); "
        "Simpanan Anggota. Kunci perbaikan: feedback status eksplisit, touch target memadai, "
        "dan tidak ada dead-end “tidak tersedia” tanpa alternatif.",
        first_indent=True,
    )
    set_para(paras[86], "Gambar 5.2 Low fidelity.", bold=True, center=True)

    # ========== BAB 6 ==========
    set_para(paras[88], "UI KIT & HIGH-FIDELITY DESIGN", bold=True, center=True)
    set_para(paras[90], "A. UI Kit (Design System)", bold=True, align=WD_ALIGN_PARAGRAPH.LEFT)
    set_para(
        paras[91],
        "Standarisasi elemen visual aplikasi re-design SIMKOPDES Mobile disusun agar "
        "konsisten antar layar dan mudah diimplementasikan pada tahap high-fidelity.",
        first_indent=True,
    )
    set_para(
        paras[92],
        "Color Styles: Primary Teal/Hijau tua (#0B5C5A), Secondary (#1A7A76), Neutral "
        "(#F5F7F7, #E5EAEA, #333333), Semantic Success (#2E7D32), Error (#C62828), "
        "Warning (#F9A825).",
        first_indent=True,
    )
    set_para(
        paras[93],
        "Text Styles: H1 (28–32px Bold), H2 (20–22px SemiBold), Body (14–16px Regular), "
        "Caption (12px Regular), Button label (14–16px SemiBold).",
        first_indent=True,
    )
    set_para(
        paras[94],
        "Components: Button Primary (filled teal), Button Secondary (outline), Button "
        "Danger (hapus akun), Input field, Card, Badge status, Progress stepper, dan "
        "Bottom navigation. UI Kit ditampilkan pada Gambar 6.1.",
        first_indent=True,
    )
    set_para(paras[96], "Gambar 6.1 Desain sistem.", bold=True, center=True)
    set_para(paras[97], "B. High-Fidelity UI Design", bold=True, align=WD_ALIGN_PARAGRAPH.LEFT)
    set_para(
        paras[98],
        "Desain pixel-perfect minimal 3 layar utama dengan gambar antarmuka dan "
        "ikonografi yang konsisten. Prioritas layar: (1) Status Keanggotaan, (2) Dashboard, "
        "dan (3) Hubungi Koperasi; dilengkapi Welcome, Login, serta Profil apabila memungkinkan. "
        "Prinsip penataan meliputi proximity, white space yang memadai, pengurangan border "
        "berlebih, serta tombol aksi kritis yang mudah dikenali. Setelah desain selesai, "
        "wajib mencantumkan Link Desain UI dan Link Prototipe UI (Figma/Stitch) sesuai "
        "ketentuan UAS. Hasil high-fidelity ditampilkan pada Gambar 6.2.",
        first_indent=True,
    )
    set_para(paras[100], "Gambar 6.2 High Fidelity.", bold=True, center=True)

    # ========== BAB 7 ==========
    set_para(paras[102], "EVALUASI & USABILITY TESTING", bold=True, center=True)
    set_para(
        paras[104],
        "A. Tabel Evaluasi Heuristik (Tukar Karya)",
        bold=True,
        align=WD_ALIGN_PARAGRAPH.LEFT,
    )
    set_para(
        paras[105],
        "Audit desain dilakukan terhadap karya sendiri dan/atau melalui tukar karya dengan "
        "teman menggunakan 10 Prinsip Heuristik Nielsen. Temuan awal pada current state "
        "mencakup pelanggaran Visibility of system status (status keanggotaan tidak "
        "transparan), Help users recognize, diagnose, and recover from errors (pesan "
        "“tidak tersedia” tanpa alternatif), serta User control and freedom (jalur hapus "
        "akun yang lemah). Lengkapi Tabel 7.1 setelah desain high-fidelity dan kegiatan "
        "tukar karya.",
        first_indent=True,
    )
    set_para(paras[106], "Tabel 7.1 Evaluasi Heuristik.", bold=True, center=True)
    set_para(
        paras[108],
        "B. Log Observasi Usability Testing (UT)",
        bold=True,
        align=WD_ALIGN_PARAGRAPH.LEFT,
    )
    set_para(
        paras[109],
        "Pencatatan real-time hasil pengujian dilakukan terhadap minimal 3 responden pada "
        "prototipe re-design. Contoh task: (T1) Login dan temukan status keanggotaan; "
        "(T2) Hubungi koperasi; (T3) Temukan opsi hapus akun pada profil. Isi Tabel 7.2 "
        "setelah sesi usability testing selesai.",
        first_indent=True,
    )
    set_para(paras[110], "Tabel 7.2 Usability testing.", bold=True, center=True)
    set_para(
        paras[112],
        "C. Kalkulasi System Usability Scale (SUS)",
        bold=True,
        align=WD_ALIGN_PARAGRAPH.LEFT,
    )
    set_para(
        paras[113],
        "Menghitung tingkat kepuasan pengguna terhadap prototipe re-design SIMKOPDES "
        "menggunakan kuesioner System Usability Scale (SUS) 10 butir dengan skala 1–5 "
        "pada minimal 3 responden.",
        first_indent=True,
    )
    set_para(
        paras[114],
        "Rumus: Skor SUS = [(ΣGanjil − 1) + (Σ(5 − Genap))] × 2,5.",
        first_indent=True,
    )
    set_para(
        paras[115],
        "Hasil Rata-rata: [Skor Akhir, misal: 75].",
        first_indent=True,
    )
    set_para(
        paras[116],
        "Interpretasi: Grade B (Good) / Acceptable. (Sesuaikan setelah perhitungan aktual.)",
        first_indent=True,
    )

    # ========== BAB 8 ==========
    set_para(paras[118], "KESIMPULAN", bold=True, center=True)
    set_para(
        paras[120],
        "Aplikasi SIMKOPDES Mobile sebagai super-app Koperasi Desa/Kelurahan Merah Putih "
        "memiliki rating Play Store sekitar 3,4 (≤ 3,5) dengan pola keluhan berulang pada "
        "kejelasan status keanggotaan, kegagalan fitur hubungi koperasi, serta kelemahan "
        "pengelolaan akun. Melalui re-design UX, diusulkan alur minimal lima layar inti "
        "yang menekankan transparansi status (stepper dan estimasi), kontak koperasi yang "
        "actionable, serta profil dengan kontrol hapus akun. User flow, wireframe "
        "low-fidelity, UI Kit, dan high-fidelity design disusun untuk menjawab pain point "
        "tersebut. Evaluasi heuristik, usability testing (minimal tiga responden), serta "
        "skor SUS digunakan untuk mengukur efektivitas desain baru. Keterbatasan penelitian "
        "meliputi akses terbatas pada fitur in-app yang memerlukan keanggotaan resmi, "
        "sehingga analisis current UI ditopang screenshot store, ulasan publik, dan "
        "secondary research. Pengembangan lanjutan disarankan melibatkan anggota koperasi "
        "aktual dan iterasi berdasarkan temuan pengujian.",
        first_indent=True,
    )
    set_para(paras[121], "Catatan Pengumpulan:", bold=True, align=WD_ALIGN_PARAGRAPH.LEFT)
    set_para(
        paras[122],
        "Format file: PDF (NIM_Nama_LaporanRedesignUX.pdf).",
        align=WD_ALIGN_PARAGRAPH.LEFT,
    )
    set_para(
        paras[123],
        "Margin: Normal (4, 3, 4, 3 cm). Font: Times New Roman 12pt. Spasi: 2.",
        align=WD_ALIGN_PARAGRAPH.LEFT,
    )

    # ========== TABEL 0: Ulasan (gaya Sandi: quote + [Kategori] + "Kemungkinan disebabkan...") ==========
    t0 = doc.tables[0]
    reviews = [
        (
            "1",
            "SIMKOPDES Mobile",
            "★ (1/5) - \"Konfirmasi keanggotaan kayaknya sampai sudah 1 bulan lebih masih aja proses.\"",
            "[Proses] - Status keanggotaan stuck tanpa kejelasan progres.",
            "Kemungkinan disebabkan oleh tidak adanya progress indicator, estimasi waktu, maupun notifikasi status yang transparan. Hal ini melanggar heuristik Visibility of System Status (Nielsen).",
        ),
        (
            "2",
            "SIMKOPDES Mobile",
            "★ (2/5) - \"Fitur Telepon Koperasi tidak langsung mengarahkan ke nomor pengurus; hanya ada kalimat Nomor Telepon Tidak Tersedia.\"",
            "[Functional] - Kontak telepon koperasi gagal / empty state menyesatkan.",
            "Kemungkinan disebabkan oleh data kontak yang tidak terisi atau kegagalan integrasi, sementara UI tidak menyediakan alternatif (salin nomor, WhatsApp, atau help center).",
        ),
        (
            "3",
            "SIMKOPDES Mobile",
            "★ (2/5) - \"Begitu juga fitur Email Koperasi.\"",
            "[Functional] - Fitur email koperasi tidak berfungsi.",
            "Kemungkinan disebabkan oleh backend kontak yang kosong dan absennya fallback komunikasi, sehingga pengguna menemui dead end.",
        ),
        (
            "4",
            "SIMKOPDES Mobile",
            "★ (1/5) - \"Bisa login, bisa keluar, tapi tidak bisa hapus akun. Tadinya ada tombol hapus akun tapi pas dipencet notif fitur akan segera hadir, eh malah hilang.\"",
            "[Akun] - Tidak ada / hilangnya kontrol hapus akun.",
            "Kemungkinan disebabkan oleh alur account management yang tidak lengkap, melanggar prinsip User control and freedom karena pengguna kehilangan kendali atas data akun.",
        ),
        (
            "5",
            "SIMKOPDES Mobile",
            "★ (1/5) - \"Aplikasi-nya apa emang hanya dibuat asal-asalan ya.\"",
            "[UX/Kualitas] - Persepsi kualitas dan kepercayaan rendah.",
            "Kemungkinan disebabkan oleh akumulasi bug, inkonsistensi antarmuka, dan alur kritis yang belum matang sehingga menurunkan trust terhadap aplikasi pemerintah.",
        ),
        (
            "6",
            "SIMKOPDES Mobile",
            "★ (2/5) - \"Status keanggotaan saya membingungkan dibanding pengalaman di app sebelumnya.\"",
            "[Navigasi/Info] - Informasi status keanggotaan tidak informatif.",
            "Kemungkinan disebabkan oleh hierarki informasi yang lemah dan label status yang generik, meningkatkan beban kognitif pengguna.",
        ),
        (
            "7",
            "SIMKOPDES Mobile",
            "★ (2/5) - \"Masih ada banyak bug di dalam aplikasi Simkopdes ini.\"",
            "[Stability] - Bug mengganggu penyelesaian task utama.",
            "Kemungkinan disebabkan oleh kurangnya quality assurance atau regression testing sebelum rilis pembaruan.",
        ),
        (
            "8",
            "SIMKOPDES Mobile",
            "★ (1/5) - \"Proses verifikasi lama tanpa kepastian.\"",
            "[Feedback] - Tidak ada kepastian SLA atau umpan balik proses.",
            "Kemungkinan disebabkan oleh sistem notifikasi status yang tidak memadai dan absennya estimasi waktu penyelesaian.",
        ),
        (
            "9",
            "SIMKOPDES Mobile",
            "★ (1/5) - \"Sulit menghubungi pihak terkait saat ada kendala di aplikasi.\"",
            "[Support] - Bantuan dan kontak sulit diakses.",
            "Kemungkinan disebabkan oleh entry point bantuan yang tidak menonjol serta dead-end pada fitur kontak koperasi.",
        ),
        (
            "10",
            "SIMKOPDES Mobile",
            "★ (1/5) - \"Pengalaman keseluruhan mengecewakan untuk super-app koperasi.\"",
            "[Holistic UX] - Ekspektasi fitur tidak sejalan dengan realita penggunaan.",
            "Kemungkinan disebabkan oleh penambahan fitur yang luas tanpa mematangkan task kritis (status keanggotaan, kontak, dan pengelolaan akun) terlebih dahulu.",
        ),
    ]
    ensure_table_rows(t0, 1 + len(reviews))
    shade_header_row(t0.rows[0], "5B9BD5")
    for j, h in enumerate(
        ["No.", "Nama & Versi", "Teks Ulasan (Rating)", "Identifikasi Pain Point", "Asumsi Akar Masalah"]
    ):
        set_cell_text(t0.rows[0].cells[j], h, bold=True, size=10, center=True)
    for i, row_data in enumerate(reviews):
        for j, val in enumerate(row_data):
            set_cell_text(t0.rows[i + 1].cells[j], val, size=9, center=(j == 0))

    # ========== TABEL 1: 5W1H (gaya pertanyaan panjang seperti Sandi) ==========
    t1 = doc.tables[1]
    q5w1h = [
        (
            "1",
            "What",
            "Apa kendala atau kesulitan utama yang pernah Anda alami saat berinteraksi dengan aplikasi SIMKOPDES Mobile, misalnya saat mencoba login/daftar, memeriksa status keanggotaan, atau menghubungi pengurus koperasi?",
        ),
        (
            "2",
            "Who",
            "Siapa pihak yang biasanya Anda tanyai atau mintai bantuan jika Anda kebingungan mencari status keanggotaan atau fitur kontak di dalam aplikasi ini?",
        ),
        (
            "3",
            "When",
            "Kapan biasanya Anda menggunakan aplikasi ini, dan pada situasi apa kendala tersebut paling sering muncul atau terasa paling mengganggu?",
        ),
        (
            "4",
            "Where",
            "Di mana tepatnya letak bagian atau halaman dari aplikasi ini yang membuat Anda merasa paling bingung, kesulitan, atau tersendat (status, kontak, profil, simpanan)?",
        ),
        (
            "5",
            "Why",
            "Menurut Anda, mengapa masalah tersebut bisa terjadi? Apakah ada hal terkait desain tampilan (seperti kejelasan status, tombol, atau pesan error) yang menurut Anda menjadi penyebabnya?",
        ),
        (
            "6",
            "How",
            "Bagaimana cara Anda mengatasi kendala tersebut selama ini? Apakah Anda memiliki saran khusus agar antarmuka aplikasi ini menjadi lebih ramah pengguna?",
        ),
        (
            "7",
            "What",
            "Informasi apa yang paling Anda butuhkan di layar beranda setelah berhasil login?",
        ),
        (
            "8",
            "How",
            "Bagaimana Anda ingin menghapus atau mengelola akun apabila tidak lagi menjadi anggota koperasi?",
        ),
    ]
    ensure_table_rows(t1, 1 + len(q5w1h))
    shade_header_row(t1.rows[0], "5B9BD5")
    for j, h in enumerate(["No.", "Kerangka", "Pertanyaan"]):
        set_cell_text(t1.rows[0].cells[j], h, bold=True, size=10, center=True)
    for i, row_data in enumerate(q5w1h):
        for j, val in enumerate(row_data):
            set_cell_text(t1.rows[i + 1].cells[j], val, size=9, center=(j < 2))

    # ========== TABEL 2: UJM ==========
    t2 = doc.tables[2]
    ujm = [
        ["Komponen", "Awareness", "Onboarding", "Main Task", "Error", "Exit"],
        [
            "Tindakan",
            "Pengguna mencari dan mengunduh aplikasi SIMKOPDES di Play Store karena butuh akses keanggotaan/layanan koperasi desa.",
            "Membuka aplikasi, membaca welcome, mencoba login/daftar, dan menunggu proses aktivasi.",
            "Memeriksa status keanggotaan, membuka simpanan, mencoba hubungi koperasi, mengakses pelatihan/aduan.",
            "Menemukan status stuck, telepon/email “tidak tersedia”, atau fitur akun tidak lengkap.",
            "Memberi rating rendah di Play Store, uninstall, atau beralih ke saluran offline (datang ke pengurus).",
        ],
        [
            "Touchpoint",
            "Halaman Google Play Store",
            "Layar Welcome, Login/Daftar",
            "Dashboard, Status Keanggotaan, Kontak, Simpanan, Profil",
            "Empty state kontak, status generik, opsi hapus akun hilang",
            "Halaman Review Play Store / Home Screen HP",
        ],
        ["Emosi", "Netral", "Netral–Harap", "Frustrasi", "Frustrasi", "Kecewa"],
        [
            "Pain Point",
            "Rating rendah dan ulasan negatif menurunkan kepercayaan awal.",
            "Ketidakjelasan syarat dan umpan balik proses keanggotaan.",
            "Status tidak transparan; kontak gagal; navigasi terasa berat.",
            "Tidak ada solusi di UI; dead end tanpa alternatif.",
            "Tidak ada self-service hapus akun / saluran bantuan yang jelas.",
        ],
        [
            "Peluang",
            "Perbaiki first impression dan kejujuran aset visual di store.",
            "Wizard daftar + checklist + feedback status sejak awal.",
            "Progress stepper + estimasi + notifikasi; kontak actionable.",
            "Fallback WA/salin nomor + help center; hindari empty state kosong.",
            "Profil lengkap + hapus akun + kanal umpan balik.",
        ],
    ]
    shade_header_row(t2.rows[0], "5B9BD5")
    for i, row_data in enumerate(ujm):
        for j, val in enumerate(row_data):
            set_cell_text(
                t2.rows[i].cells[j],
                val,
                bold=(i == 0 or j == 0),
                size=8,
                center=(i == 0),
            )

    # ========== TABEL 3: Heuristik ==========
    t3 = doc.tables[3]
    heur = [
        ["Nama Layar", "Screenshot", "Prinsip yang Dilanggar", "Deskripsi Masalah UI", "Severity (1-4)"],
        [
            "Status Keanggotaan (current)",
            "[Gambar]",
            "#1 Visibility of system status",
            "Status proses tidak menampilkan progres maupun estimasi waktu.",
            "3",
        ],
        [
            "Hubungi Koperasi (current)",
            "[Gambar]",
            "#9 Help users recognize, diagnose, and recover from errors",
            "Pesan “tidak tersedia” muncul tanpa alternatif solusi bagi pengguna.",
            "3",
        ],
        [
            "Profil / Akun (current)",
            "[Gambar]",
            "#3 User control and freedom",
            "Tidak ada jalur hapus akun / kontrol data yang jelas dan stabil.",
            "3",
        ],
        [
            "[Desain teman – isi]",
            "[Gambar]",
            "[No. prinsip Nielsen]",
            "[Deskripsi temuan tukar karya]",
            "[1–4]",
        ],
    ]
    ensure_table_rows(t3, len(heur))
    shade_header_row(t3.rows[0], "5B9BD5")
    for i, row_data in enumerate(heur):
        for j, val in enumerate(row_data):
            set_cell_text(t3.rows[i].cells[j], val, bold=(i == 0), size=9, center=(i == 0 or j == 4))

    # ========== TABEL 4: UT ==========
    t4 = doc.tables[4]
    ut = [
        ["Nama Responden", "Nomor Task", "Status", "Kutipan Langsung (Verbatim)", "Observasi Non-Verbal"],
        ["R1 ([Nama])", "Task 1", "Pass/Fail", "[isi setelah UT]", "[isi]"],
        ["R1 ([Nama])", "Task 2", "Pass/Fail", "[isi setelah UT]", "[isi]"],
        ["R2 ([Nama])", "Task 1", "Pass/Fail", "[isi setelah UT]", "[isi]"],
        ["R2 ([Nama])", "Task 2", "Pass/Fail", "[isi setelah UT]", "[isi]"],
        ["R3 ([Nama])", "Task 1", "Pass/Fail", "[isi setelah UT]", "[isi]"],
        ["R3 ([Nama])", "Task 3", "Pass/Fail", "[isi setelah UT]", "[isi]"],
    ]
    ensure_table_rows(t4, len(ut))
    shade_header_row(t4.rows[0], "5B9BD5")
    for i, row_data in enumerate(ut):
        for j, val in enumerate(row_data):
            set_cell_text(t4.rows[i].cells[j], val, bold=(i == 0), size=9, center=(i == 0))

    # ---------- Sisipkan blok Link Figma di awal isi (setelah heading Bab 1) ----------
    # Cari paragraph 45 (heading) lalu insert setelahnya meniru contoh teman
    # python-docx: insert paragraph after by XML
    def insert_paragraph_after(paragraph, text, bold=False, first_indent=False, center=False):
        new_p = OxmlElement("w:p")
        paragraph._p.addnext(new_p)
        from docx.text.paragraph import Paragraph

        new_para = Paragraph(new_p, paragraph._parent)
        run = new_para.add_run(text)
        set_run_font(run, size=12, bold=bold)
        pf = new_para.paragraph_format
        pf.line_spacing_rule = WD_LINE_SPACING.DOUBLE
        pf.line_spacing = 2.0
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        if center:
            new_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf.first_line_indent = Cm(0)
        else:
            new_para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY if first_indent else WD_ALIGN_PARAGRAPH.LEFT
            pf.first_line_indent = Cm(1.27) if first_indent else Cm(0)
        return new_para

    # Insert in reverse order after heading para[45]
    # Actually addnext puts immediately after, so insert last first
    insert_paragraph_after(
        paras[45],
        "[tempel tautan Figma desain & prototype di sini setelah selesai]",
        first_indent=False,
    )
    insert_paragraph_after(
        paras[45],
        "Link Desain UI & Prototipe Figma:",
        bold=True,
    )

    # Apply default font on styles if possible
    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(12)
    style._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    style.paragraph_format.line_spacing_rule = WD_LINE_SPACING.DOUBLE
    style.paragraph_format.line_spacing = 2.0

    doc.save(OUT)
    print("OK:", OUT)
    print("Gaya disesuaikan dengan contoh Sandi Winarno:")
    print("- Judul: RE-DESIGN / MOBILE italic")
    print("- Body: TNR 12, spasi 2, justify, first-line indent")
    print("- Paragraf formal multi-alinea")
    print("- Tabel header biru, quote ulasan ★ (x/5)")
    print("- Asumsi: 'Kemungkinan disebabkan oleh...'")
    print("- Link Figma diletakkan di awal Bab 1 (bukan mengganti DAFTAR ISI)")
    print("- Struktur DAFTAR ISI / TABEL / GAMBAR dari template tetap")


if __name__ == "__main__":
    main()
