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

def add_content_slide(prs, title, content_points, image_url=None):
    """Menambahkan slide dengan konten dan gambar opsional"""
    if image_url:
        slide_layout = prs.slide_layouts[8]  # Blank layout
    else:
        slide_layout = prs.slide_layouts[1]  # Title and Content
    
    slide = prs.slides.add_slide(slide_layout)
    
    # Add title
    if image_url:
        title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), Inches(0.8))
        title_frame = title_box.text_frame
        title_frame.text = title
        title_frame.paragraphs[0].font.size = Pt(32)
        title_frame.paragraphs[0].font.bold = True
        title_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    else:
        slide.shapes.title.text = title
        slide.shapes.title.text_frame.paragraphs[0].font.size = Pt(32)
        slide.shapes.title.text_frame.paragraphs[0].font.bold = True
        slide.shapes.title.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    # Add content
    if image_url:
        # Text box untuk konten
        text_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.3), Inches(4.5), Inches(4.5))
        text_frame = text_box.text_frame
        text_frame.word_wrap = True
        
        for point in content_points:
            p = text_frame.add_paragraph()
            p.text = point
            p.level = 0
            p.font.size = Pt(14)
            p.space_before = Pt(6)
            p.space_after = Pt(6)
        
        # Add image
        try:
            # Create placeholder colored rectangle as image
            left = Inches(5.2)
            top = Inches(1.5)
            width = Inches(4.3)
            height = Inches(4)
            
            shape = slide.shapes.add_shape(
                1,  # Rectangle
                left, top, width, height
            )
            shape.fill.solid()
            shape.fill.fore_color.rgb = RGBColor(200, 220, 240)
            shape.line.color.rgb = RGBColor(0, 51, 102)
            
            # Add text to indicate it's an image placeholder
            text_frame = shape.text_frame
            text_frame.text = "📷\n[Gambar Ilustrasi]"
            text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
            text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            text_frame.paragraphs[0].font.size = Pt(24)
            text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
        except Exception as e:
            print(f"Error adding image: {e}")
    else:
        body_shape = slide.placeholders[1]
        text_frame = body_shape.text_frame
        
        for point in content_points:
            p = text_frame.add_paragraph()
            p.text = point
            p.level = 0
            p.font.size = Pt(16)
            p.space_before = Pt(8)
            p.space_after = Pt(8)
    
    return slide

def create_presentation():
    """Membuat presentasi lengkap tentang Teknologi Informasi"""
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    # Slide 1: Judul
    add_title_slide(
        prs,
        "PENGENALAN TEKNOLOGI INFORMASI",
        "Memahami Dasar-Dasar TI di Era Digital\n\n"
    )
    
    # Slide 2: Apa itu Teknologi Informasi?
    add_content_slide(
        prs,
        "Apa itu Teknologi Informasi?",
        [
            "• Teknologi Informasi (TI) adalah penggunaan komputer, perangkat keras, perangkat lunak, dan jaringan untuk memproses, menyimpan, dan menyebarkan informasi",
            "• TI mencakup semua aspek pengelolaan dan pemrosesan informasi",
            "• Meliputi hardware, software, database, jaringan, dan internet",
            "• TI telah menjadi tulang punggung operasional hampir semua organisasi modern",
            "• Memungkinkan komunikasi, kolaborasi, dan inovasi di seluruh dunia"
        ],
        image_url="placeholder"
    )
    
    # Slide 3: Komponen Utama TI
    add_content_slide(
        prs,
        "Komponen Utama Teknologi Informasi",
        [
            "1. Hardware (Perangkat Keras)",
            "   - Komputer, server, smartphone, tablet",
            "   - Perangkat input/output (keyboard, mouse, printer)",
            "",
            "2. Software (Perangkat Lunak)",
            "   - Sistem operasi (Windows, Linux, macOS)",
            "   - Aplikasi (Microsoft Office, browser, dll)",
            "",
            "3. Data & Database",
            "   - Informasi yang disimpan dan dikelola",
            "   - Sistem manajemen database (MySQL, Oracle)",
            "",
            "4. Jaringan & Komunikasi",
            "   - Internet, LAN, WAN, WiFi",
            "   - Protokol komunikasi"
        ],
        image_url="placeholder"
    )
    
    # Slide 4: Peran TI dalam Kehidupan Sehari-hari
    add_content_slide(
        prs,
        "Peran TI dalam Kehidupan Sehari-hari",
        [
            "📱 Komunikasi: Email, media sosial, video call",
            "",
            "🛒 E-Commerce: Belanja online, pembayaran digital",
            "",
            "🎓 Pendidikan: E-learning, kursus online, perpustakaan digital",
            "",
            "🏥 Kesehatan: Rekam medis elektronik, telemedicine",
            "",
            "🏢 Bisnis: Otomasi proses, analisis data, CRM",
            "",
            "🎮 Hiburan: Streaming, gaming, media digital"
        ],
        image_url="placeholder"
    )
    
    # Slide 5: Jenis-jenis Sistem Informasi
    add_content_slide(
        prs,
        "Jenis-jenis Sistem Informasi",
        [
            "• Transaction Processing System (TPS)",
            "  Mengelola transaksi harian organisasi",
            "",
            "• Management Information System (MIS)",
            "  Menyediakan informasi untuk pengambilan keputusan manajemen",
            "",
            "• Decision Support System (DSS)",
            "  Membantu dalam pengambilan keputusan kompleks",
            "",
            "• Executive Information System (EIS)",
            "  Informasi strategis untuk eksekutif tingkat atas",
            "",
            "• Expert System",
            "  Sistem yang meniru keahlian manusia dalam domain tertentu"
        ],
        image_url="placeholder"
    )
    
    # Slide 6: Jaringan Komputer
    add_content_slide(
        prs,
        "Jaringan Komputer",
        [
            "Definisi: Kumpulan komputer yang saling terhubung untuk berbagi sumber daya",
            "",
            "Jenis Jaringan berdasarkan Jangkauan:",
            "• LAN (Local Area Network) - Area terbatas (kantor, sekolah)",
            "• MAN (Metropolitan Area Network) - Area kota",
            "• WAN (Wide Area Network) - Area geografis luas",
            "",
            "Topologi Jaringan:",
            "• Bus, Star, Ring, Mesh, Tree",
            "",
            "Manfaat:",
            "✓ Berbagi file dan sumber daya",
            "✓ Komunikasi efisien",
            "✓ Akses data terpusat"
        ],
        image_url="placeholder"
    )
    
    # Slide 7: Internet dan World Wide Web
    add_content_slide(
        prs,
        "Internet dan World Wide Web",
        [
            "Internet:",
            "• Jaringan global yang menghubungkan jutaan komputer",
            "• Menggunakan protokol TCP/IP",
            "• Infrastruktur untuk berbagai layanan digital",
            "",
            "World Wide Web (WWW):",
            "• Sistem informasi berbasis hypertext di internet",
            "• Menggunakan protokol HTTP/HTTPS",
            "• Diakses melalui web browser",
            "",
            "Layanan Internet:",
            "• Email, FTP, VoIP, Streaming",
            "• Cloud Computing, IoT",
            "• Social Media, E-commerce"
        ],
        image_url="placeholder"
    )
    
    # Slide 8: Keamanan Informasi
    add_content_slide(
        prs,
        "Keamanan Informasi (Information Security)",
        [
            "Prinsip CIA Triad:",
            "• Confidentiality (Kerahasiaan) - Data hanya diakses pihak berwenang",
            "• Integrity (Integritas) - Data akurat dan tidak diubah tanpa izin",
            "• Availability (Ketersediaan) - Data tersedia saat dibutuhkan",
            "",
            "Ancaman Keamanan:",
            "⚠️ Malware (virus, trojan, ransomware)",
            "⚠️ Phishing dan social engineering",
            "⚠️ Hacking dan unauthorized access",
            "⚠️ Data breach dan kebocoran data",
            "",
            "Solusi:",
            "✓ Firewall, Antivirus, Enkripsi",
            "✓ Backup data rutin",
            "✓ Autentikasi multi-faktor"
        ],
        image_url="placeholder"
    )
    
    # Slide 9: Cloud Computing
    add_content_slide(
        prs,
        "Cloud Computing (Komputasi Awan)",
        [
            "Definisi:",
            "Penyediaan layanan komputasi melalui internet (on-demand)",
            "",
            "Model Layanan:",
            "• IaaS (Infrastructure as a Service) - Server, storage virtual",
            "• PaaS (Platform as a Service) - Platform pengembangan aplikasi",
            "• SaaS (Software as a Service) - Aplikasi berbasis web",
            "",
            "Keuntungan:",
            "✓ Skalabilitas tinggi",
            "✓ Biaya efisien (pay-as-you-go)",
            "✓ Akses dari mana saja",
            "✓ Pemeliharaan minimal",
            "",
            "Contoh: AWS, Google Cloud, Microsoft Azure, Dropbox"
        ],
        image_url="placeholder"
    )
    
    # Slide 10: Big Data dan Analitik
    add_content_slide(
        prs,
        "Big Data dan Analitik",
        [
            "Big Data - Karakteristik 5V:",
            "• Volume: Jumlah data sangat besar",
            "• Velocity: Kecepatan data dihasilkan dan diproses",
            "• Variety: Beragam jenis data (terstruktur, tidak terstruktur)",
            "• Veracity: Kualitas dan akurasi data",
            "• Value: Nilai yang dapat diekstrak dari data",
            "",
            "Data Analytics:",
            "• Descriptive Analytics - Apa yang terjadi?",
            "• Diagnostic Analytics - Mengapa terjadi?",
            "• Predictive Analytics - Apa yang akan terjadi?",
            "• Prescriptive Analytics - Apa yang harus dilakukan?",
            "",
            "Aplikasi: Business Intelligence, Machine Learning, AI"
        ],
        image_url="placeholder"
    )
    
    # Slide 11: Artificial Intelligence & Machine Learning
    add_content_slide(
        prs,
        "Artificial Intelligence & Machine Learning",
        [
            "Artificial Intelligence (AI):",
            "• Kemampuan mesin untuk meniru kecerdasan manusia",
            "• Meliputi: reasoning, learning, problem-solving",
            "",
            "Machine Learning (ML):",
            "• Subset dari AI",
            "• Sistem belajar dari data tanpa diprogram eksplisit",
            "• Jenis: Supervised, Unsupervised, Reinforcement Learning",
            "",
            "Aplikasi AI/ML:",
            "🤖 Chatbot dan virtual assistant",
            "🚗 Autonomous vehicles",
            "🎯 Recommendation systems",
            "🔍 Image dan speech recognition",
            "💊 Medical diagnosis"
        ],
        image_url="placeholder"
    )
    
    # Slide 12: Internet of Things (IoT)
    add_content_slide(
        prs,
        "Internet of Things (IoT)",
        [
            "Definisi:",
            "Jaringan perangkat fisik yang terhubung ke internet dan dapat saling berkomunikasi",
            "",
            "Komponen IoT:",
            "• Sensors/Devices - Mengumpulkan data",
            "• Connectivity - Mengirim data (WiFi, Bluetooth, 5G)",
            "• Data Processing - Menganalisis data",
            "• User Interface - Menampilkan informasi",
            "",
            "Contoh Aplikasi:",
            "🏠 Smart Home (lampu, thermostat, security)",
            "🏭 Smart Manufacturing (Industry 4.0)",
            "🚦 Smart City (traffic management, parking)",
            "⌚ Wearable devices (smartwatch, fitness tracker)",
            "🚜 Smart Agriculture"
        ],
        image_url="placeholder"
    )
    
    # Slide 13: Karir di Bidang TI
    add_content_slide(
        prs,
        "Karir di Bidang Teknologi Informasi",
        [
            "Peluang Karir yang Luas:",
            "",
            "💻 Software Developer/Engineer",
            "   Mengembangkan aplikasi dan sistem software",
            "",
            "🌐 Web Developer",
            "   Membuat dan memelihara website",
            "",
            "🔒 Cybersecurity Specialist",
            "   Melindungi sistem dari ancaman keamanan",
            "",
            "📊 Data Scientist/Analyst",
            "   Menganalisis dan menginterpretasi data kompleks",
            "",
            "☁️ Cloud Architect",
            "   Merancang infrastruktur cloud",
            "",
            "🎨 UI/UX Designer",
            "   Mendesain antarmuka pengguna"
        ],
        image_url="placeholder"
    )
    
    # Slide 14: Tren Teknologi Masa Depan
    add_content_slide(
        prs,
        "Tren Teknologi Masa Depan",
        [
            "🚀 Teknologi yang Akan Mengubah Dunia:",
            "",
            "• Quantum Computing",
            "  Komputasi super cepat untuk masalah kompleks",
            "",
            "• 5G dan 6G Networks",
            "  Konektivitas ultra-cepat dan latensi rendah",
            "",
            "• Extended Reality (XR)",
            "  Virtual Reality (VR), Augmented Reality (AR), Mixed Reality (MR)",
            "",
            "• Blockchain dan Cryptocurrency",
            "  Sistem terdesentralisasi dan keamanan transaksi",
            "",
            "• Edge Computing",
            "  Pemrosesan data lebih dekat ke sumber",
            "",
            "• Autonomous Systems",
            "  Robot dan kendaraan otonom"
        ],
        image_url="placeholder"
    )
    
    # Slide 15: Tantangan di Era Digital
    add_content_slide(
        prs,
        "Tantangan di Era Digital",
        [
            "⚠️ Tantangan yang Harus Dihadapi:",
            "",
            "• Digital Divide",
            "  Kesenjangan akses teknologi antar wilayah/kelompok",
            "",
            "• Privacy dan Data Protection",
            "  Perlindungan data pribadi di era big data",
            "",
            "• Cybercrime",
            "  Kejahatan digital yang semakin canggih",
            "",
            "• Ethical AI",
            "  Penggunaan AI yang etis dan bertanggung jawab",
            "",
            "• Digital Literacy",
            "  Kemampuan menggunakan teknologi secara efektif",
            "",
            "• E-waste",
            "  Pengelolaan limbah elektronik"
        ],
        image_url="placeholder"
    )
    
    # Slide 16: Tips Belajar Teknologi Informasi
    add_content_slide(
        prs,
        "Tips Belajar Teknologi Informasi",
        [
            "📚 Strategi Belajar Efektif:",
            "",
            "1. Mulai dari Dasar",
            "   Pahami konsep fundamental sebelum ke topik advanced",
            "",
            "2. Praktik Langsung (Hands-on)",
            "   Belajar sambil praktek, buat project sendiri",
            "",
            "3. Ikuti Perkembangan Teknologi",
            "   Baca artikel, blog, ikuti komunitas online",
            "",
            "4. Bergabung dengan Komunitas",
            "   Forum, meetup, hackathon",
            "",
            "5. Sertifikasi Profesional",
            "   CompTIA, Cisco, AWS, Microsoft, Google",
            "",
            "6. Never Stop Learning",
            "   Teknologi terus berkembang, belajar sepanjang hayat"
        ],
        image_url="placeholder"
    )
    
    # Slide 17: Kesimpulan
    add_content_slide(
        prs,
        "Kesimpulan",
        [
            "✅ Teknologi Informasi adalah fondasi era digital modern",
            "",
            "✅ TI mencakup hardware, software, jaringan, dan data",
            "",
            "✅ Mempengaruhi hampir semua aspek kehidupan kita",
            "",
            "✅ Peluang karir yang sangat luas dan menjanjikan",
            "",
            "✅ Terus berkembang dengan teknologi baru (AI, IoT, Cloud)",
            "",
            "✅ Penting untuk terus belajar dan beradaptasi",
            "",
            "✅ Memahami TI adalah kunci sukses di abad 21",
            "",
            "💡 \"Technology is best when it brings people together\" - Matt Mullenweg"
        ]
    )
    
    # Slide 18: Terima Kasih
    slide_layout = prs.slide_layouts[6]  # Blank
    slide = prs.slides.add_slide(slide_layout)
    
    # Background color
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(0, 51, 102)
    
    # Thank you text
    text_box = slide.shapes.add_textbox(Inches(1), Inches(2.5), Inches(8), Inches(2))
    text_frame = text_box.text_frame
    text_frame.text = "TERIMA KASIH"
    text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    text_frame.paragraphs[0].font.size = Pt(60)
    text_frame.paragraphs[0].font.bold = True
    text_frame.paragraphs[0].font.color.rgb = RGBColor(255, 255, 255)
    
    # Subtitle
    text_box2 = slide.shapes.add_textbox(Inches(1), Inches(4.5), Inches(8), Inches(1))
    text_frame2 = text_box2.text_frame
    text_frame2.text = "Ada Pertanyaan?"
    text_frame2.paragraphs[0].alignment = PP_ALIGN.CENTER
    text_frame2.paragraphs[0].font.size = Pt(32)
    text_frame2.paragraphs[0].font.color.rgb = RGBColor(255, 255, 255)
    
    # Save presentation
    filename = "Presentasi_Pengenalan_Teknologi_Informasi.pptx"
    prs.save(filename)
    print(f"✅ Presentasi berhasil dibuat: {filename}")
    print(f"📊 Total slide: {len(prs.slides)}")
    return filename

if __name__ == "__main__":
    print("🚀 Membuat presentasi Pengenalan Teknologi Informasi...")
    print("=" * 60)
    create_presentation()
    print("=" * 60)
    print("✨ Selesai! Presentasi siap digunakan.")
