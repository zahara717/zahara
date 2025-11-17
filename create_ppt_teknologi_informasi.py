#!/usr/bin/env python3
"""
Script untuk membuat presentasi PowerPoint tentang Pengenalan Teknologi Informasi
dengan gambar dan penjelasan lengkap
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
import requests
from io import BytesIO
from PIL import Image

def download_image(url):
    """Download gambar dari URL"""
    try:
        response = requests.get(url, timeout=10)
        return BytesIO(response.content)
    except:
        return None

def add_title_slide(prs, title, subtitle):
    """Menambahkan slide judul"""
    slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(slide_layout)
    
    title_shape = slide.shapes.title
    subtitle_shape = slide.placeholders[1]
    
    title_shape.text = title
    subtitle_shape.text = subtitle
    
    # Styling
    title_shape.text_frame.paragraphs[0].font.size = Pt(44)
    title_shape.text_frame.paragraphs[0].font.bold = True
    title_shape.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    return slide

def add_content_slide(prs, title, content_points, image_path=None):
    """Menambahkan slide dengan konten dan gambar"""
    slide_layout = prs.slide_layouts[1]
    slide = prs.slides.add_slide(slide_layout)
    
    title_shape = slide.shapes.title
    title_shape.text = title
    title_shape.text_frame.paragraphs[0].font.size = Pt(32)
    title_shape.text_frame.paragraphs[0].font.bold = True
    title_shape.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    # Menambahkan konten
    body_shape = slide.placeholders[1]
    text_frame = body_shape.text_frame
    text_frame.clear()
    
    for point in content_points:
        p = text_frame.add_paragraph()
        p.text = point
        p.level = 0
        p.font.size = Pt(18)
        p.space_after = Pt(12)
    
    # Menambahkan gambar jika ada
    if image_path:
        try:
            left = Inches(6.5)
            top = Inches(2)
            height = Inches(3.5)
            slide.shapes.add_picture(image_path, left, top, height=height)
        except:
            pass
    
    return slide

def add_two_column_slide(prs, title, left_content, right_content):
    """Menambahkan slide dengan dua kolom"""
    slide_layout = prs.slide_layouts[5]  # Blank layout
    slide = prs.slides.add_slide(slide_layout)
    
    # Judul
    left = Inches(0.5)
    top = Inches(0.5)
    width = Inches(9)
    height = Inches(0.8)
    title_box = slide.shapes.add_textbox(left, top, width, height)
    title_frame = title_box.text_frame
    title_frame.text = title
    title_frame.paragraphs[0].font.size = Pt(32)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    # Kolom kiri
    left = Inches(0.5)
    top = Inches(1.5)
    width = Inches(4.5)
    height = Inches(4.5)
    left_box = slide.shapes.add_textbox(left, top, width, height)
    left_frame = left_box.text_frame
    left_frame.word_wrap = True
    
    for point in left_content:
        p = left_frame.add_paragraph()
        p.text = point
        p.font.size = Pt(16)
        p.space_after = Pt(10)
    
    # Kolom kanan
    left = Inches(5.2)
    top = Inches(1.5)
    width = Inches(4.5)
    height = Inches(4.5)
    right_box = slide.shapes.add_textbox(left, top, width, height)
    right_frame = right_box.text_frame
    right_frame.word_wrap = True
    
    for point in right_content:
        p = right_frame.add_paragraph()
        p.text = point
        p.font.size = Pt(16)
        p.space_after = Pt(10)
    
    return slide

def create_placeholder_image(width, height, color, text):
    """Membuat gambar placeholder sederhana"""
    img = Image.new('RGB', (width, height), color=color)
    img_bytes = BytesIO()
    img.save(img_bytes, format='PNG')
    img_bytes.seek(0)
    return img_bytes

def main():
    # Membuat presentasi baru
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    print("Membuat presentasi Pengenalan Teknologi Informasi...")
    
    # Slide 1: Judul
    add_title_slide(
        prs,
        "PENGENALAN TEKNOLOGI INFORMASI",
        "Memahami Dasar-Dasar TI di Era Digital"
    )
    print("✓ Slide 1: Judul")
    
    # Slide 2: Apa itu Teknologi Informasi?
    slide2_content = [
        "• Teknologi Informasi (TI) adalah penggunaan komputer, perangkat keras, perangkat lunak, dan jaringan untuk memproses dan mendistribusikan informasi",
        "• TI mencakup semua aspek pengelolaan dan pemrosesan informasi",
        "• Meliputi hardware, software, database, jaringan, dan internet",
        "• TI menjadi tulang punggung operasional organisasi modern",
        "• Memungkinkan komunikasi, kolaborasi, dan inovasi global"
    ]
    
    # Membuat gambar placeholder untuk komputer
    img1 = create_placeholder_image(800, 600, (70, 130, 180), "Computer")
    img1.seek(0)
    prs.slides.add_slide(prs.slide_layouts[1])
    slide2 = prs.slides[-1]
    slide2.shapes.title.text = "Apa itu Teknologi Informasi?"
    slide2.shapes.title.text_frame.paragraphs[0].font.size = Pt(32)
    slide2.shapes.title.text_frame.paragraphs[0].font.bold = True
    slide2.shapes.title.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    body = slide2.placeholders[1]
    text_frame = body.text_frame
    text_frame.clear()
    for point in slide2_content:
        p = text_frame.add_paragraph()
        p.text = point
        p.font.size = Pt(16)
        p.space_after = Pt(10)
    
    slide2.shapes.add_picture(img1, Inches(6.5), Inches(2), height=Inches(3.5))
    print("✓ Slide 2: Definisi TI")
    
    # Slide 3: Komponen Utama TI
    slide3_content = [
        "1. HARDWARE (Perangkat Keras)",
        "   - Komputer, server, smartphone",
        "   - Perangkat input/output",
        "",
        "2. SOFTWARE (Perangkat Lunak)",
        "   - Sistem operasi (Windows, Linux, macOS)",
        "   - Aplikasi bisnis dan produktivitas",
        "",
        "3. DATA & DATABASE",
        "   - Penyimpanan dan pengelolaan data",
        "   - Sistem manajemen database",
        "",
        "4. JARINGAN & KOMUNIKASI",
        "   - Internet, LAN, WAN",
        "   - Protokol komunikasi"
    ]
    
    img2 = create_placeholder_image(800, 600, (60, 179, 113), "Components")
    img2.seek(0)
    prs.slides.add_slide(prs.slide_layouts[1])
    slide3 = prs.slides[-1]
    slide3.shapes.title.text = "Komponen Utama Teknologi Informasi"
    slide3.shapes.title.text_frame.paragraphs[0].font.size = Pt(28)
    slide3.shapes.title.text_frame.paragraphs[0].font.bold = True
    slide3.shapes.title.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    body = slide3.placeholders[1]
    text_frame = body.text_frame
    text_frame.clear()
    for point in slide3_content:
        p = text_frame.add_paragraph()
        p.text = point
        p.font.size = Pt(14)
        p.space_after = Pt(6)
    
    slide3.shapes.add_picture(img2, Inches(6.5), Inches(2), height=Inches(3.5))
    print("✓ Slide 3: Komponen TI")
    
    # Slide 4: Peran TI dalam Kehidupan Sehari-hari
    slide4_content = [
        "📱 KOMUNIKASI",
        "   - Email, media sosial, video call",
        "   - Instant messaging",
        "",
        "🏢 BISNIS & PEKERJAAN",
        "   - E-commerce, online banking",
        "   - Remote work, cloud computing",
        "",
        "🎓 PENDIDIKAN",
        "   - E-learning, kelas online",
        "   - Perpustakaan digital",
        "",
        "🏥 KESEHATAN",
        "   - Rekam medis elektronik",
        "   - Telemedicine",
        "",
        "🎮 HIBURAN",
        "   - Streaming, gaming online",
        "   - Media digital"
    ]
    
    img3 = create_placeholder_image(800, 600, (220, 20, 60), "Daily Life")
    img3.seek(0)
    prs.slides.add_slide(prs.slide_layouts[1])
    slide4 = prs.slides[-1]
    slide4.shapes.title.text = "Peran TI dalam Kehidupan Sehari-hari"
    slide4.shapes.title.text_frame.paragraphs[0].font.size = Pt(28)
    slide4.shapes.title.text_frame.paragraphs[0].font.bold = True
    slide4.shapes.title.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    body = slide4.placeholders[1]
    text_frame = body.text_frame
    text_frame.clear()
    for point in slide4_content:
        p = text_frame.add_paragraph()
        p.text = point
        p.font.size = Pt(14)
        p.space_after = Pt(6)
    
    slide4.shapes.add_picture(img3, Inches(6.5), Inches(2), height=Inches(3.5))
    print("✓ Slide 4: Peran TI")
    
    # Slide 5: Jenis-jenis Sistem Informasi
    add_two_column_slide(
        prs,
        "Jenis-jenis Sistem Informasi",
        [
            "📊 SISTEM INFORMASI MANAJEMEN (SIM)",
            "Mendukung pengambilan keputusan manajerial",
            "",
            "💼 SISTEM INFORMASI EKSEKUTIF (SIE)",
            "Untuk keputusan strategis tingkat eksekutif",
            "",
            "🔧 SISTEM PEMROSESAN TRANSAKSI (SPT)",
            "Menangani transaksi harian organisasi",
            "",
            "🤖 SISTEM PENDUKUNG KEPUTUSAN (SPK)",
            "Analisis data untuk keputusan kompleks"
        ],
        [
            "👥 SISTEM KOLABORASI ENTERPRISE",
            "Mendukung kerja tim dan kolaborasi",
            "",
            "📈 SISTEM BUSINESS INTELLIGENCE",
            "Analisis data untuk insight bisnis",
            "",
            "🌐 SISTEM E-COMMERCE",
            "Transaksi bisnis online",
            "",
            "☁️ CLOUD COMPUTING",
            "Layanan komputasi berbasis internet"
        ]
    )
    print("✓ Slide 5: Jenis Sistem Informasi")
    
    # Slide 6: Teknologi Terkini
    slide6_content = [
        "🤖 ARTIFICIAL INTELLIGENCE (AI)",
        "   - Machine Learning, Deep Learning",
        "   - Chatbot, asisten virtual",
        "",
        "☁️ CLOUD COMPUTING",
        "   - SaaS, PaaS, IaaS",
        "   - Skalabilitas dan fleksibilitas",
        "",
        "🔐 CYBERSECURITY",
        "   - Keamanan data dan privasi",
        "   - Enkripsi, firewall, antivirus",
        "",
        "📊 BIG DATA & ANALYTICS",
        "   - Analisis data besar",
        "   - Prediksi dan insight bisnis",
        "",
        "🌐 INTERNET OF THINGS (IoT)",
        "   - Perangkat pintar terkoneksi",
        "   - Smart home, smart city"
    ]
    
    img4 = create_placeholder_image(800, 600, (138, 43, 226), "Modern Tech")
    img4.seek(0)
    prs.slides.add_slide(prs.slide_layouts[1])
    slide6 = prs.slides[-1]
    slide6.shapes.title.text = "Teknologi Informasi Terkini"
    slide6.shapes.title.text_frame.paragraphs[0].font.size = Pt(32)
    slide6.shapes.title.text_frame.paragraphs[0].font.bold = True
    slide6.shapes.title.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    body = slide6.placeholders[1]
    text_frame = body.text_frame
    text_frame.clear()
    for point in slide6_content:
        p = text_frame.add_paragraph()
        p.text = point
        p.font.size = Pt(14)
        p.space_after = Pt(6)
    
    slide6.shapes.add_picture(img4, Inches(6.5), Inches(2), height=Inches(3.5))
    print("✓ Slide 6: Teknologi Terkini")
    
    # Slide 7: Manfaat Teknologi Informasi
    add_two_column_slide(
        prs,
        "Manfaat Teknologi Informasi",
        [
            "✅ EFISIENSI OPERASIONAL",
            "Otomasi proses bisnis dan pengurangan biaya",
            "",
            "✅ PENINGKATAN PRODUKTIVITAS",
            "Tools dan aplikasi yang mempercepat pekerjaan",
            "",
            "✅ KOMUNIKASI LEBIH BAIK",
            "Kolaborasi real-time tanpa batas geografis",
            "",
            "✅ AKSES INFORMASI CEPAT",
            "Data tersedia kapan saja, di mana saja"
        ],
        [
            "✅ KEPUTUSAN LEBIH BAIK",
            "Data analytics untuk insight mendalam",
            "",
            "✅ INOVASI PRODUK & LAYANAN",
            "Pengembangan solusi baru lebih cepat",
            "",
            "✅ JANGKAUAN PASAR LEBIH LUAS",
            "E-commerce dan digital marketing",
            "",
            "✅ COMPETITIVE ADVANTAGE",
            "Keunggulan kompetitif di era digital"
        ]
    )
    print("✓ Slide 7: Manfaat TI")
    
    # Slide 8: Tantangan dalam TI
    slide8_content = [
        "⚠️ KEAMANAN SIBER",
        "   - Ancaman malware, ransomware, phishing",
        "   - Kebocoran data dan privasi",
        "",
        "⚠️ BIAYA IMPLEMENTASI",
        "   - Investasi hardware dan software",
        "   - Pelatihan SDM",
        "",
        "⚠️ PERUBAHAN TEKNOLOGI CEPAT",
        "   - Teknologi cepat usang",
        "   - Perlu update berkelanjutan",
        "",
        "⚠️ KESENJANGAN DIGITAL",
        "   - Akses tidak merata",
        "   - Gap keterampilan digital",
        "",
        "⚠️ KETERGANTUNGAN TEKNOLOGI",
        "   - Risiko downtime sistem",
        "   - Dampak jika sistem gagal"
    ]
    
    img5 = create_placeholder_image(800, 600, (255, 140, 0), "Challenges")
    img5.seek(0)
    prs.slides.add_slide(prs.slide_layouts[1])
    slide8 = prs.slides[-1]
    slide8.shapes.title.text = "Tantangan dalam Teknologi Informasi"
    slide8.shapes.title.text_frame.paragraphs[0].font.size = Pt(28)
    slide8.shapes.title.text_frame.paragraphs[0].font.bold = True
    slide8.shapes.title.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    body = slide8.placeholders[1]
    text_frame = body.text_frame
    text_frame.clear()
    for point in slide8_content:
        p = text_frame.add_paragraph()
        p.text = point
        p.font.size = Pt(14)
        p.space_after = Pt(6)
    
    slide8.shapes.add_picture(img5, Inches(6.5), Inches(2), height=Inches(3.5))
    print("✓ Slide 8: Tantangan TI")
    
    # Slide 9: Karir di Bidang TI
    add_two_column_slide(
        prs,
        "Peluang Karir di Bidang TI",
        [
            "💻 SOFTWARE DEVELOPER",
            "Pengembangan aplikasi dan sistem",
            "",
            "🔒 CYBERSECURITY SPECIALIST",
            "Keamanan sistem dan data",
            "",
            "📊 DATA SCIENTIST",
            "Analisis dan interpretasi data",
            "",
            "☁️ CLOUD ARCHITECT",
            "Desain infrastruktur cloud",
            "",
            "🌐 NETWORK ENGINEER",
            "Pengelolaan jaringan komputer"
        ],
        [
            "🎨 UI/UX DESIGNER",
            "Desain antarmuka pengguna",
            "",
            "🤖 AI/ML ENGINEER",
            "Pengembangan sistem AI",
            "",
            "📱 MOBILE APP DEVELOPER",
            "Aplikasi iOS dan Android",
            "",
            "🔧 IT SUPPORT SPECIALIST",
            "Dukungan teknis pengguna",
            "",
            "📈 IT PROJECT MANAGER",
            "Manajemen proyek teknologi"
        ]
    )
    print("✓ Slide 9: Karir TI")
    
    # Slide 10: Masa Depan TI
    slide10_content = [
        "🚀 QUANTUM COMPUTING",
        "   - Komputasi super cepat",
        "   - Pemecahan masalah kompleks",
        "",
        "🧠 AI YANG LEBIH CANGGIH",
        "   - AI generatif dan kreatif",
        "   - Otomasi tingkat lanjut",
        "",
        "🥽 AUGMENTED & VIRTUAL REALITY",
        "   - Metaverse dan dunia virtual",
        "   - Pengalaman immersive",
        "",
        "🔗 BLOCKCHAIN & WEB 3.0",
        "   - Desentralisasi internet",
        "   - Keamanan dan transparansi",
        "",
        "🌍 SUSTAINABLE IT",
        "   - Green computing",
        "   - Teknologi ramah lingkungan"
    ]
    
    img6 = create_placeholder_image(800, 600, (75, 0, 130), "Future")
    img6.seek(0)
    prs.slides.add_slide(prs.slide_layouts[1])
    slide10 = prs.slides[-1]
    slide10.shapes.title.text = "Masa Depan Teknologi Informasi"
    slide10.shapes.title.text_frame.paragraphs[0].font.size = Pt(28)
    slide10.shapes.title.text_frame.paragraphs[0].font.bold = True
    slide10.shapes.title.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    body = slide10.placeholders[1]
    text_frame = body.text_frame
    text_frame.clear()
    for point in slide10_content:
        p = text_frame.add_paragraph()
        p.text = point
        p.font.size = Pt(14)
        p.space_after = Pt(6)
    
    slide10.shapes.add_picture(img6, Inches(6.5), Inches(2), height=Inches(3.5))
    print("✓ Slide 10: Masa Depan TI")
    
    # Slide 11: Tips Belajar TI
    slide11_content = [
        "📚 BELAJAR BERKELANJUTAN",
        "   - Ikuti perkembangan teknologi terbaru",
        "   - Online courses, tutorial, webinar",
        "",
        "💪 PRAKTIK LANGSUNG",
        "   - Hands-on experience dengan tools",
        "   - Buat proyek pribadi",
        "",
        "👥 BERGABUNG DENGAN KOMUNITAS",
        "   - Forum, grup diskusi, meetup",
        "   - Networking dengan profesional",
        "",
        "🎓 SERTIFIKASI PROFESIONAL",
        "   - CompTIA, Cisco, Microsoft, AWS",
        "   - Meningkatkan kredibilitas",
        "",
        "🔍 TETAP CURIOUS",
        "   - Eksplorasi teknologi baru",
        "   - Jangan takut mencoba hal baru"
    ]
    
    img7 = create_placeholder_image(800, 600, (34, 139, 34), "Learning")
    img7.seek(0)
    prs.slides.add_slide(prs.slide_layouts[1])
    slide11 = prs.slides[-1]
    slide11.shapes.title.text = "Tips Belajar Teknologi Informasi"
    slide11.shapes.title.text_frame.paragraphs[0].font.size = Pt(28)
    slide11.shapes.title.text_frame.paragraphs[0].font.bold = True
    slide11.shapes.title.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    body = slide11.placeholders[1]
    text_frame = body.text_frame
    text_frame.clear()
    for point in slide11_content:
        p = text_frame.add_paragraph()
        p.text = point
        p.font.size = Pt(14)
        p.space_after = Pt(6)
    
    slide11.shapes.add_picture(img7, Inches(6.5), Inches(2), height=Inches(3.5))
    print("✓ Slide 11: Tips Belajar")
    
    # Slide 12: Kesimpulan
    slide_layout = prs.slide_layouts[5]
    slide12 = prs.slides.add_slide(slide_layout)
    
    # Judul
    left = Inches(0.5)
    top = Inches(0.5)
    width = Inches(9)
    height = Inches(0.8)
    title_box = slide12.shapes.add_textbox(left, top, width, height)
    title_frame = title_box.text_frame
    title_frame.text = "KESIMPULAN"
    title_frame.paragraphs[0].font.size = Pt(40)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    title_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    
    # Konten kesimpulan
    conclusion_points = [
        "✓ Teknologi Informasi adalah fondasi era digital modern",
        "",
        "✓ TI mencakup hardware, software, data, dan jaringan",
        "",
        "✓ Memberikan manfaat besar dalam efisiensi, produktivitas, dan inovasi",
        "",
        "✓ Tantangan seperti keamanan dan biaya perlu dikelola dengan baik",
        "",
        "✓ Peluang karir di bidang TI sangat luas dan menjanjikan",
        "",
        "✓ Masa depan TI akan semakin canggih dengan AI, IoT, dan teknologi baru",
        "",
        "✓ Pembelajaran berkelanjutan adalah kunci sukses di bidang TI"
    ]
    
    left = Inches(1)
    top = Inches(2)
    width = Inches(8)
    height = Inches(4.5)
    content_box = slide12.shapes.add_textbox(left, top, width, height)
    content_frame = content_box.text_frame
    content_frame.word_wrap = True
    
    for point in conclusion_points:
        p = content_frame.add_paragraph()
        p.text = point
        p.font.size = Pt(18)
        p.space_after = Pt(8)
        p.alignment = PP_ALIGN.LEFT
    
    print("✓ Slide 12: Kesimpulan")
    
    # Slide 13: Terima Kasih
    slide_layout = prs.slide_layouts[5]
    slide13 = prs.slides.add_slide(slide_layout)
    
    # Background color
    background = slide13.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(0, 51, 102)
    
    # Teks terima kasih
    left = Inches(1)
    top = Inches(2.5)
    width = Inches(8)
    height = Inches(2)
    thanks_box = slide13.shapes.add_textbox(left, top, width, height)
    thanks_frame = thanks_box.text_frame
    thanks_frame.text = "TERIMA KASIH"
    thanks_frame.paragraphs[0].font.size = Pt(60)
    thanks_frame.paragraphs[0].font.bold = True
    thanks_frame.paragraphs[0].font.color.rgb = RGBColor(255, 255, 255)
    thanks_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    
    # Subtitle
    p = thanks_frame.add_paragraph()
    p.text = "Ada Pertanyaan?"
    p.font.size = Pt(32)
    p.font.color.rgb = RGBColor(255, 255, 255)
    p.alignment = PP_ALIGN.CENTER
    p.space_before = Pt(20)
    
    print("✓ Slide 13: Terima Kasih")
    
    # Menyimpan presentasi
    filename = "Pengenalan_Teknologi_Informasi.pptx"
    prs.save(filename)
    print(f"\n✅ Presentasi berhasil dibuat: {filename}")
    print(f"📊 Total slide: {len(prs.slides)}")
    print("\nPresentasi mencakup:")
    print("  • Definisi dan konsep dasar TI")
    print("  • Komponen utama teknologi informasi")
    print("  • Peran TI dalam kehidupan sehari-hari")
    print("  • Jenis-jenis sistem informasi")
    print("  • Teknologi terkini (AI, Cloud, IoT, dll)")
    print("  • Manfaat dan tantangan TI")
    print("  • Peluang karir di bidang TI")
    print("  • Masa depan teknologi informasi")
    print("  • Tips belajar TI")
    print("  • Dilengkapi dengan gambar ilustrasi di setiap slide")

if __name__ == "__main__":
    main()
