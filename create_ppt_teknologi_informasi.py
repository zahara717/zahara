#!/usr/bin/env python3
"""
Script untuk membuat presentasi PowerPoint tentang Pengenalan Teknologi Informasi
Lengkap dengan gambar dan penjelasan yang komprehensif
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
import io
import base64

def create_placeholder_image(width, height, color, text=""):
    """Membuat gambar placeholder sederhana"""
    from PIL import Image, ImageDraw, ImageFont
    
    img = Image.new('RGB', (width, height), color=color)
    draw = ImageDraw.Draw(img)
    
    if text:
        try:
            font = ImageFont.truetype("/usr/share/fonts/dejavu/DejaVuSans-Bold.ttf", 40)
        except:
            font = ImageFont.load_default()
        
        bbox = draw.textbbox((0, 0), text, font=font)
        text_width = bbox[2] - bbox[0]
        text_height = bbox[3] - bbox[1]
        
        position = ((width - text_width) // 2, (height - text_height) // 2)
        draw.text(position, text, fill='white', font=font)
    
    img_byte_arr = io.BytesIO()
    img.save(img_byte_arr, format='PNG')
    img_byte_arr.seek(0)
    return img_byte_arr

def add_title_slide(prs):
    """Slide 1: Judul Presentasi"""
    slide_layout = prs.slide_layouts[6]  # Blank layout
    slide = prs.slides.add_slide(slide_layout)
    
    # Background color
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(0, 102, 204)  # Biru
    
    # Judul
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(2), Inches(9), Inches(1.5))
    title_frame = title_box.text_frame
    title_frame.text = "PENGENALAN TEKNOLOGI INFORMASI"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(54)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)
    title_para.alignment = PP_ALIGN.CENTER
    
    # Subtitle
    subtitle_box = slide.shapes.add_textbox(Inches(0.5), Inches(4), Inches(9), Inches(1))
    subtitle_frame = subtitle_box.text_frame
    subtitle_frame.text = "Memahami Dasar-Dasar TI di Era Digital"
    subtitle_para = subtitle_frame.paragraphs[0]
    subtitle_para.font.size = Pt(28)
    subtitle_para.font.color.rgb = RGBColor(255, 255, 255)
    subtitle_para.alignment = PP_ALIGN.CENTER

def add_content_slide(prs, title, content_points, image_color, image_text):
    """Menambahkan slide dengan konten dan gambar"""
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    
    # Background
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(255, 255, 255)
    
    # Judul
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = title
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(36)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(0, 102, 204)
    
    # Garis pemisah
    line = slide.shapes.add_shape(
        1,  # Line shape
        Inches(0.5), Inches(1.1),
        Inches(9), Inches(0)
    )
    line.line.color.rgb = RGBColor(0, 102, 204)
    line.line.width = Pt(3)
    
    # Gambar placeholder
    img_stream = create_placeholder_image(800, 600, image_color, image_text)
    left = Inches(5.5)
    top = Inches(1.5)
    pic = slide.shapes.add_picture(img_stream, left, top, width=Inches(4))
    
    # Konten teks
    text_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.5), Inches(4.5), Inches(5))
    text_frame = text_box.text_frame
    text_frame.word_wrap = True
    
    for i, point in enumerate(content_points):
        if i > 0:
            text_frame.add_paragraph()
        p = text_frame.paragraphs[i]
        p.text = point
        p.font.size = Pt(16)
        p.font.color.rgb = RGBColor(51, 51, 51)
        p.space_before = Pt(12)
        p.level = 0
        
        if point.startswith("•"):
            p.level = 0
        elif point.startswith("  -"):
            p.level = 1
            p.font.size = Pt(14)

def add_definition_slide(prs):
    """Slide 2: Definisi Teknologi Informasi"""
    content = [
        "• Teknologi Informasi (TI) adalah penggunaan komputer, perangkat penyimpanan, jaringan, dan perangkat lainnya untuk membuat, memproses, menyimpan, mengamankan, dan bertukar semua bentuk data elektronik.",
        "",
        "• Komponen Utama TI:",
        "  - Hardware (Perangkat Keras)",
        "  - Software (Perangkat Lunak)",
        "  - Data & Informasi",
        "  - Jaringan & Komunikasi",
        "  - Sumber Daya Manusia",
        "",
        "• TI mencakup berbagai bidang seperti komputasi, telekomunikasi, dan elektronika."
    ]
    add_content_slide(prs, "Apa itu Teknologi Informasi?", content, 
                     (41, 128, 185), "IT")

def add_history_slide(prs):
    """Slide 3: Sejarah Perkembangan TI"""
    content = [
        "• Era 1940-1950an:",
        "  - Komputer generasi pertama (ENIAC)",
        "  - Menggunakan tabung vakum",
        "",
        "• Era 1960-1970an:",
        "  - Komputer mainframe",
        "  - Pengembangan bahasa pemrograman",
        "",
        "• Era 1980-1990an:",
        "  - Personal Computer (PC)",
        "  - Internet mulai berkembang",
        "",
        "• Era 2000-sekarang:",
        "  - Cloud Computing",
        "  - Mobile Technology",
        "  - AI & Big Data"
    ]
    add_content_slide(prs, "Sejarah Perkembangan TI", content,
                     (52, 152, 219), "HISTORY")

def add_hardware_slide(prs):
    """Slide 4: Hardware (Perangkat Keras)"""
    content = [
        "• Input Devices:",
        "  - Keyboard, Mouse, Scanner",
        "  - Microphone, Webcam",
        "",
        "• Processing Unit:",
        "  - CPU (Central Processing Unit)",
        "  - RAM (Random Access Memory)",
        "  - Motherboard",
        "",
        "• Output Devices:",
        "  - Monitor, Printer, Speaker",
        "",
        "• Storage Devices:",
        "  - Hard Disk, SSD, Flash Drive",
        "  - Cloud Storage"
    ]
    add_content_slide(prs, "Hardware (Perangkat Keras)", content,
                     (46, 204, 113), "HARDWARE")

def add_software_slide(prs):
    """Slide 5: Software (Perangkat Lunak)"""
    content = [
        "• System Software:",
        "  - Operating System (Windows, Linux, macOS)",
        "  - Device Drivers",
        "  - Utilities",
        "",
        "• Application Software:",
        "  - Productivity (MS Office, Google Workspace)",
        "  - Graphics & Design (Photoshop, Canva)",
        "  - Communication (Email, Messaging)",
        "",
        "• Programming Software:",
        "  - Compilers & Interpreters",
        "  - IDEs (Integrated Development Environment)",
        "  - Version Control (Git)"
    ]
    add_content_slide(prs, "Software (Perangkat Lunak)", content,
                     (155, 89, 182), "SOFTWARE")

def add_network_slide(prs):
    """Slide 6: Jaringan Komputer"""
    content = [
        "• Jenis Jaringan:",
        "  - LAN (Local Area Network)",
        "  - WAN (Wide Area Network)",
        "  - Internet",
        "",
        "• Komponen Jaringan:",
        "  - Router, Switch, Modem",
        "  - Kabel & Wireless",
        "",
        "• Protokol Jaringan:",
        "  - TCP/IP, HTTP/HTTPS",
        "  - FTP, DNS",
        "",
        "• Keamanan Jaringan:",
        "  - Firewall, VPN",
        "  - Enkripsi Data"
    ]
    add_content_slide(prs, "Jaringan Komputer & Internet", content,
                     (230, 126, 34), "NETWORK")

def add_internet_slide(prs):
    """Slide 7: Internet & World Wide Web"""
    content = [
        "• Internet:",
        "  - Jaringan global komputer",
        "  - Menghubungkan miliaran perangkat",
        "",
        "• World Wide Web (WWW):",
        "  - Sistem informasi berbasis internet",
        "  - Menggunakan protokol HTTP/HTTPS",
        "",
        "• Layanan Internet:",
        "  - Email, Social Media",
        "  - E-commerce, Online Banking",
        "  - Streaming, Cloud Services",
        "",
        "• Web Technologies:",
        "  - HTML, CSS, JavaScript",
        "  - Web Servers & Browsers"
    ]
    add_content_slide(prs, "Internet & World Wide Web", content,
                     (231, 76, 60), "WWW")

def add_database_slide(prs):
    """Slide 8: Database & Sistem Informasi"""
    content = [
        "• Database:",
        "  - Kumpulan data terorganisir",
        "  - Relational Database (SQL)",
        "  - NoSQL Database",
        "",
        "• Database Management System:",
        "  - MySQL, PostgreSQL",
        "  - MongoDB, Oracle",
        "",
        "• Sistem Informasi:",
        "  - Transaction Processing System",
        "  - Management Information System",
        "  - Decision Support System",
        "  - Expert System"
    ]
    add_content_slide(prs, "Database & Sistem Informasi", content,
                     (26, 188, 156), "DATABASE")

def add_security_slide(prs):
    """Slide 9: Keamanan Informasi"""
    content = [
        "• Ancaman Keamanan:",
        "  - Malware (Virus, Trojan, Ransomware)",
        "  - Phishing & Social Engineering",
        "  - Hacking & Data Breach",
        "",
        "• Prinsip Keamanan:",
        "  - Confidentiality (Kerahasiaan)",
        "  - Integrity (Integritas)",
        "  - Availability (Ketersediaan)",
        "",
        "• Solusi Keamanan:",
        "  - Antivirus & Firewall",
        "  - Enkripsi & Authentication",
        "  - Backup & Recovery",
        "  - Security Awareness Training"
    ]
    add_content_slide(prs, "Keamanan Informasi", content,
                     (192, 57, 43), "SECURITY")

def add_cloud_slide(prs):
    """Slide 10: Cloud Computing"""
    content = [
        "• Definisi Cloud Computing:",
        "  - Layanan komputasi via internet",
        "  - On-demand resources",
        "",
        "• Model Layanan:",
        "  - IaaS (Infrastructure as a Service)",
        "  - PaaS (Platform as a Service)",
        "  - SaaS (Software as a Service)",
        "",
        "• Keuntungan Cloud:",
        "  - Skalabilitas & Fleksibilitas",
        "  - Cost-effective",
        "  - Akses dari mana saja",
        "",
        "• Provider: AWS, Azure, Google Cloud"
    ]
    add_content_slide(prs, "Cloud Computing", content,
                     (52, 73, 94), "CLOUD")

def add_ai_slide(prs):
    """Slide 11: AI & Teknologi Emerging"""
    content = [
        "• Artificial Intelligence (AI):",
        "  - Machine Learning",
        "  - Deep Learning",
        "  - Natural Language Processing",
        "",
        "• Big Data:",
        "  - Volume, Velocity, Variety",
        "  - Data Analytics",
        "",
        "• Internet of Things (IoT):",
        "  - Smart Devices",
        "  - Connected Systems",
        "",
        "• Blockchain & Cryptocurrency",
        "• Virtual Reality (VR) & Augmented Reality (AR)"
    ]
    add_content_slide(prs, "AI & Teknologi Emerging", content,
                     (142, 68, 173), "AI")

def add_career_slide(prs):
    """Slide 12: Karir di Bidang TI"""
    content = [
        "• Software Development:",
        "  - Web Developer, Mobile Developer",
        "  - Full Stack Developer",
        "",
        "• Infrastructure & Operations:",
        "  - System Administrator",
        "  - Network Engineer, DevOps",
        "",
        "• Data & Analytics:",
        "  - Data Scientist, Data Analyst",
        "  - Database Administrator",
        "",
        "• Security & Support:",
        "  - Cybersecurity Specialist",
        "  - IT Support, Help Desk"
    ]
    add_content_slide(prs, "Karir di Bidang TI", content,
                     (243, 156, 18), "CAREER")

def add_impact_slide(prs):
    """Slide 13: Dampak TI dalam Kehidupan"""
    content = [
        "• Pendidikan:",
        "  - E-learning & Online Courses",
        "  - Digital Libraries",
        "",
        "• Bisnis & Ekonomi:",
        "  - E-commerce & Digital Marketing",
        "  - Fintech & Digital Payment",
        "",
        "• Kesehatan:",
        "  - Telemedicine",
        "  - Electronic Health Records",
        "",
        "• Sosial & Komunikasi:",
        "  - Social Media",
        "  - Video Conferencing",
        "  - Remote Work"
    ]
    add_content_slide(prs, "Dampak TI dalam Kehidupan", content,
                     (22, 160, 133), "IMPACT")

def add_future_slide(prs):
    """Slide 14: Masa Depan Teknologi Informasi"""
    content = [
        "• Quantum Computing:",
        "  - Komputasi super cepat",
        "  - Pemecahan masalah kompleks",
        "",
        "• 5G & 6G Networks:",
        "  - Konektivitas ultra-cepat",
        "",
        "• Edge Computing:",
        "  - Pemrosesan data lokal",
        "",
        "• Autonomous Systems:",
        "  - Self-driving cars",
        "  - Robotics & Automation",
        "",
        "• Sustainable IT:",
        "  - Green Computing",
        "  - Energy-efficient Technology"
    ]
    add_content_slide(prs, "Masa Depan Teknologi Informasi", content,
                     (41, 128, 185), "FUTURE")

def add_closing_slide(prs):
    """Slide 15: Penutup"""
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    
    # Background
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(0, 102, 204)
    
    # Judul
    title_box = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(1))
    title_frame = title_box.text_frame
    title_frame.text = "TERIMA KASIH"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(54)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)
    title_para.alignment = PP_ALIGN.CENTER
    
    # Pesan penutup
    content_box = slide.shapes.add_textbox(Inches(1), Inches(3.5), Inches(8), Inches(2))
    content_frame = content_box.text_frame
    content_frame.text = "Teknologi Informasi terus berkembang\ndan mengubah cara kita hidup, bekerja, dan berkomunikasi.\n\nMari kita manfaatkan TI dengan bijak\nuntuk masa depan yang lebih baik!"
    
    for paragraph in content_frame.paragraphs:
        paragraph.font.size = Pt(20)
        paragraph.font.color.rgb = RGBColor(255, 255, 255)
        paragraph.alignment = PP_ALIGN.CENTER
        paragraph.space_after = Pt(12)

def main():
    """Fungsi utama untuk membuat presentasi"""
    print("🎨 Membuat Presentasi PowerPoint: Pengenalan Teknologi Informasi")
    print("=" * 70)
    
    # Membuat presentasi baru
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    # Menambahkan slides
    print("📄 Menambahkan Slide 1: Judul Presentasi...")
    add_title_slide(prs)
    
    print("📄 Menambahkan Slide 2: Definisi TI...")
    add_definition_slide(prs)
    
    print("📄 Menambahkan Slide 3: Sejarah Perkembangan TI...")
    add_history_slide(prs)
    
    print("📄 Menambahkan Slide 4: Hardware...")
    add_hardware_slide(prs)
    
    print("📄 Menambahkan Slide 5: Software...")
    add_software_slide(prs)
    
    print("📄 Menambahkan Slide 6: Jaringan Komputer...")
    add_network_slide(prs)
    
    print("📄 Menambahkan Slide 7: Internet & WWW...")
    add_internet_slide(prs)
    
    print("📄 Menambahkan Slide 8: Database & Sistem Informasi...")
    add_database_slide(prs)
    
    print("📄 Menambahkan Slide 9: Keamanan Informasi...")
    add_security_slide(prs)
    
    print("📄 Menambahkan Slide 10: Cloud Computing...")
    add_cloud_slide(prs)
    
    print("📄 Menambahkan Slide 11: AI & Teknologi Emerging...")
    add_ai_slide(prs)
    
    print("📄 Menambahkan Slide 12: Karir di Bidang TI...")
    add_career_slide(prs)
    
    print("📄 Menambahkan Slide 13: Dampak TI dalam Kehidupan...")
    add_impact_slide(prs)
    
    print("📄 Menambahkan Slide 14: Masa Depan TI...")
    add_future_slide(prs)
    
    print("📄 Menambahkan Slide 15: Penutup...")
    add_closing_slide(prs)
    
    # Menyimpan presentasi
    output_file = "Pengenalan_Teknologi_Informasi.pptx"
    prs.save(output_file)
    
    print("=" * 70)
    print(f"✅ Presentasi berhasil dibuat: {output_file}")
    print(f"📊 Total Slides: {len(prs.slides)}")
    print("\n📝 Isi Presentasi:")
    print("   1. Judul Presentasi")
    print("   2. Definisi Teknologi Informasi")
    print("   3. Sejarah Perkembangan TI")
    print("   4. Hardware (Perangkat Keras)")
    print("   5. Software (Perangkat Lunak)")
    print("   6. Jaringan Komputer & Internet")
    print("   7. Internet & World Wide Web")
    print("   8. Database & Sistem Informasi")
    print("   9. Keamanan Informasi")
    print("   10. Cloud Computing")
    print("   11. AI & Teknologi Emerging")
    print("   12. Karir di Bidang TI")
    print("   13. Dampak TI dalam Kehidupan")
    print("   14. Masa Depan Teknologi Informasi")
    print("   15. Penutup")
    print("\n🎉 Presentasi siap digunakan!")

if __name__ == "__main__":
    main()
