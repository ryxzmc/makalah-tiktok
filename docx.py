cat > buat_pakai_docx.py << 'PYEOF'
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os
doc = Document()
for s in doc.sections:
    s.top_margin = Inches(1); s.bottom_margin = Inches(1); s.left_margin = Inches(1.2); s.right_margin = Inches(1)
def judul(t):
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; r=p.add_run(t); r.bold=True; r.font.size=Pt(14); return p
def isi(t):
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY; p.paragraph_format.first_line_indent=Inches(0.5); r=p.add_run(t); r.font.size=Pt(12); return p
def sub(t):
    p=doc.add_paragraph(); r=p.add_run(t); r.bold=True; r.font.size=Pt(12); return p
def link(paragraph, text, url):
    r_id = paragraph.part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
    h = OxmlElement('w:hyperlink'); h.set(qn('r:id'), r_id)
    run = OxmlElement('w:r'); rPr = OxmlElement('w:rPr')
    c = OxmlElement('w:color'); c.set(qn('w:val'), '0563C1')
    u = OxmlElement('w:u'); u.set(qn('w:val'), 'single')
    rPr.append(c); rPr.append(u); run.append(rPr); run.text=text; h.append(run); paragraph._p.append(h)

if os.path.exists("logo.png"):
    try:
        p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.add_run().add_picture("logo.png", width=Inches(2))
    except: pass
p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; r=p.add_run("PENGARUH APLIKASI TIKTOK TERHADAP MINAT BELAJAR SISWA"); r.bold=True; r.font.size=Pt(16)
p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; r=p.add_run("MAKALAH"); r.bold=True; r.font.size=Pt(14)
p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.add_run("Disusun Untuk Memenuhi Tugas Mata Pelajaran Informatika").font.size=Pt(12)
doc.add_paragraph()
p=doc.add_paragraph(); p.add_run("Disusun Oleh : Kelompok 2").font.size=Pt(12)
p=doc.add_paragraph(); p.add_run("Nama : 1. Sopia Maharani").font.size=Pt(12)
p=doc.add_paragraph(); p.add_run("           2. Anggi Aulia Hidayanti").font.size=Pt(12)
p=doc.add_paragraph(); p.add_run("Kelas : X").font.size=Pt(12)
p=doc.add_paragraph(); p.add_run("Sekolah : SMK Bangun Bangsa").font.size=Pt(12)
doc.add_page_break()
judul("KATA PENGANTAR")
isi("Puji syukur kehadirat Tuhan Yang Maha Esa atas rahmat dan karunia-Nya sehingga kami dapat menyelesaikan makalah yang berjudul Pengaruh Aplikasi TikTok Terhadap Minat Belajar Siswa.")
isi("Makalah ini disusun untuk memenuhi tugas mata pelajaran Informatika. Kami menyadari bahwa makalah ini masih jauh dari sempurna, oleh karena itu kritik dan saran yang membangun sangat kami harapkan.")
doc.add_paragraph()
p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.RIGHT; p.add_run("Mataram, 2 Desember 2026").font.size=Pt(12)
p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.RIGHT; p.add_run("Penyusun").font.size=Pt(12)
doc.add_page_break()
judul("DAFTAR ISI")
for x in ["KATA PENGANTAR","DAFTAR ISI","BAB I PENDAHULUAN","BAB II PEMBAHASAN","BAB III ANALISIS PENGARUH TIKTOK","BAB IV PENUTUP","BAB V KESIMPULAN DAN SARAN","DAFTAR PUSTAKA","LAMPIRAN - KODE PROGRAM"]:
    p=doc.add_paragraph(); p.add_run(x).font.size=Pt(12)
doc.add_page_break()
judul("BAB I"); judul("PENDAHULUAN")
sub("1.1 Latar Belakang")
isi("Perkembangan teknologi informasi saat ini sangat pesat. Salah satu aplikasi yang paling populer di kalangan pelajar adalah TikTok.")
isi("Namun di balik hiburannya, TikTok juga membawa dampak bagi siswa. Banyak siswa yang menghabiskan waktu berjam-jam untuk menonton TikTok hingga lupa waktu belajar.")
sub("1.2 Rumusan Masalah")
isi("Bagaimana pengaruh aplikasi TikTok terhadap minat belajar siswa? Apa saja dampak positif dan negatif dari penggunaan TikTok bagi siswa?")
sub("1.3 Tujuan Penulisan")
isi("Tujuan dari penulisan makalah ini adalah untuk mengetahui pengaruh aplikasi TikTok terhadap minat belajar siswa dan memberikan saran agar siswa dapat menggunakan TikTok secara bijak.")
judul("BAB II"); judul("PEMBAHASAN")
sub("2.1 Pengertian TikTok")
isi("TikTok adalah aplikasi media sosial berbasis video pendek yang memungkinkan pengguna membuat video berdurasi 15 detik hingga 10 menit.")
sub("2.2 Pengertian Minat Belajar")
isi("Minat belajar adalah kecenderungan dan keinginan siswa untuk belajar dengan sungguh-sungguh tanpa ada paksaan dari pihak lain.")
sub("2.3 Sejarah Singkat TikTok")
isi("TikTok pertama kali diluncurkan pada tahun 2016 oleh perusahaan ByteDance di Tiongkok dan menjadi populer di kalangan remaja dan pelajar.")
judul("BAB III"); judul("ANALISIS PENGARUH TIKTOK")
sub("3.1 Dampak Positif TikTok")
isi("TikTok dapat digunakan sebagai media belajar yang menarik. Banyak guru dan kreator yang membuat konten edukasi seperti tips belajar dan tutorial.")
sub("3.2 Dampak Negatif TikTok")
isi("Dampak negatif yang paling sering terjadi adalah kecanduan. Siswa menjadi malas belajar, sering menunda tugas, dan kurang fokus di kelas.")
sub("3.3 Pengaruh Terhadap Minat Belajar")
isi("Penggunaan TikTok yang berlebihan dapat menurunkan minat belajar siswa. Namun jika digunakan secara bijak, TikTok justru dapat meningkatkan semangat belajar.")
judul("BAB IV"); judul("PENUTUP")
sub("4.1 Pembahasan Hasil")
isi("Berdasarkan pembahasan di atas, TikTok memiliki dua sisi, yaitu sisi positif dan negatif. Kuncinya ada pada cara siswa menggunakan aplikasi tersebut.")
sub("4.2 Upaya Mengatasi Dampak Negatif")
isi("Beberapa upaya yang dapat dilakukan adalah membatasi waktu penggunaan TikTok, menggunakan TikTok untuk mencari konten edukasi, dan membuat jadwal belajar yang teratur.")
judul("BAB V"); judul("KESIMPULAN DAN SARAN")
sub("5.1 Kesimpulan")
isi("Aplikasi TikTok berpengaruh terhadap minat belajar siswa. Pengaruh tersebut bisa positif jika digunakan untuk belajar, dan bisa negatif jika digunakan secara berlebihan.")
sub("5.2 Saran")
isi("Kami menyarankan agar siswa menggunakan TikTok secara bijak, maksimal 1-2 jam per hari, dan lebih banyak mengikuti akun-akun edukasi.")
doc.add_page_break()
judul("DAFTAR PUSTAKA")
for x in ["ByteDance. (2024). TikTok - Aplikasi Video Pendek.", "Kementerian Pendidikan dan Kebudayaan. (2023). Pengaruh Media Sosial Terhadap Pendidikan.", "Sugiyono. (2022). Metode Penelitian Pendidikan. Bandung: Alfabeta."]:
    p=doc.add_paragraph(); p.add_run(x).font.size=Pt(12)
doc.add_page_break()
judul("LAMPIRAN")
judul("KODE PROGRAM PEMBUAT DOKUMEN INI")
isi("Kode lengkap dokumen ini bisa di-clone oleh siapa saja di GitHub. Klik link di bawah:")
p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; link(p, "KLIK DI SINI UNTUK CLONE / DOWNLOAD KODENYA DI GITHUB - ryxzmc", "https://github.com/ryxzmc/makalah-tiktok")
p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; link(p, "git clone https://github.com/ryxzmc/makalah-tiktok.git", "https://github.com/ryxzmc/makalah-tiktok")
isi("Cara menggunakannya: clone repo di atas, lalu jalankan perintah python buat_pakai_docx.py di Termux, maka file makalah-tiktok.docx akan dibuat secara otomatis.")
doc.save("makalah-tiktok.docx")
print("BERHASIL - FILE KECIL PASTI BISA DIBUKA")
PYEOF
python buat_pakai_docx.py
cp makalah-tiktok.docx /sdcard/Download/
ls -lh /sdcard/Download/makalah-tiktok.docx
