from pptx import Presentation
from pptx.util import Inches
import requests
from PIL import Image
import os

# Function to download image
def download_image(url, filename):
    response = requests.get(url)
    with open(filename, 'wb') as f:
        f.write(response.content)

# Create presentation
prs = Presentation()

# Slide 1: Title Slide
slide = prs.slides.add_slide(prs.slide_layouts[0])
title = slide.shapes.title
subtitle = slide.placeholders[1]
title.text = "Pengantar Teknologi Informasi"
subtitle.text = "Presentasi Lengkap dengan Penjelasan dan Gambar\nOleh: [Nama Anda]"

# Download title image
download_image("https://images.unsplash.com/photo-1518709268805-4e9042af2176?w=800", "title.jpg")
slide.shapes.add_picture("title.jpg", Inches(1), Inches(1), width=Inches(4))

# Slide 2: Definisi Teknologi Informasi
slide = prs.slides.add_slide(prs.slide_layouts[1])
title = slide.shapes.title
title.text = "Definisi Teknologi Informasi"
content = slide.placeholders[1].text_frame
content.text = "Teknologi Informasi (TI) adalah penggunaan komputer dan perangkat lunak untuk mengelola, memproses, dan menyimpan informasi."
content.add_paragraph().text = "- Meliputi hardware, software, dan jaringan."
content.add_paragraph().text = "- Membantu dalam pengambilan keputusan dan efisiensi."

download_image("https://images.unsplash.com/photo-1516321318423-f06f85e504b3?w=800", "definition.jpg")
slide.shapes.add_picture("definition.jpg", Inches(5), Inches(1), width=Inches(3))

# Slide 3: Sejarah Teknologi Informasi
slide = prs.slides.add_slide(prs.slide_layouts[1])
title = slide.shapes.title
title.text = "Sejarah Teknologi Informasi"
content = slide.placeholders[1].text_frame
content.text = "Awalnya dimulai dengan mesin hitung pada abad ke-19."
content.add_paragraph().text = "- 1940-an: Komputer pertama seperti ENIAC."
content.add_paragraph().text = "- 1970-an: Munculnya PC dan internet."
content.add_paragraph().text = "- Era digital saat ini: AI, big data, dan cloud computing."

download_image("https://images.unsplash.com/photo-1451187580459-43490279c0fa?w=800", "history.jpg")
slide.shapes.add_picture("history.jpg", Inches(5), Inches(1), width=Inches(3))

# Slide 4: Komponen Teknologi Informasi
slide = prs.slides.add_slide(prs.slide_layouts[1])
title = slide.shapes.title
title.text = "Komponen Teknologi Informasi"
content = slide.placeholders[1].text_frame
content.text = "1. Hardware: Perangkat fisik seperti komputer, server."
content.add_paragraph().text = "2. Software: Program dan aplikasi."
content.add_paragraph().text = "3. Jaringan: Koneksi antar perangkat."
content.add_paragraph().text = "4. Data: Informasi yang diproses."

download_image("https://images.unsplash.com/photo-1558494949-ef010cbdcc31?w=800", "components.jpg")
slide.shapes.add_picture("components.jpg", Inches(5), Inches(1), width=Inches(3))

# Slide 5: Aplikasi Teknologi Informasi
slide = prs.slides.add_slide(prs.slide_layouts[1])
title = slide.shapes.title
title.text = "Aplikasi Teknologi Informasi"
content = slide.placeholders[1].text_frame
content.text = "Bisnis: Manajemen inventori, e-commerce."
content.add_paragraph().text = "Pendidikan: Pembelajaran online, LMS."
content.add_paragraph().text = "Kesehatan: Rekam medis elektronik, telemedicine."
content.add_paragraph().text = "Hiburan: Streaming, game online."

download_image("https://images.unsplash.com/photo-1551288049-bebda4e38f71?w=800", "applications.jpg")
slide.shapes.add_picture("applications.jpg", Inches(5), Inches(1), width=Inches(3))

# Slide 6: Tren Masa Depan
slide = prs.slides.add_slide(prs.slide_layouts[1])
title = slide.shapes.title
title.text = "Tren Masa Depan Teknologi Informasi"
content = slide.placeholders[1].text_frame
content.text = "Kecerdasan Buatan (AI): Otomasi dan analisis data."
content.add_paragraph().text = "Internet of Things (IoT): Perangkat terhubung."
content.add_paragraph().text = "Cloud Computing: Penyimpanan dan komputasi jarak jauh."
content.add_paragraph().text = "Keamanan Siber: Perlindungan data."

download_image("https://images.unsplash.com/photo-1485827404703-89b55fcc595e?w=800", "future.jpg")
slide.shapes.add_picture("future.jpg", Inches(5), Inches(1), width=Inches(3))

# Slide 7: Kesimpulan
slide = prs.slides.add_slide(prs.slide_layouts[1])
title = slide.shapes.title
title.text = "Kesimpulan"
content = slide.placeholders[1].text_frame
content.text = "Teknologi Informasi telah mengubah cara kita hidup dan bekerja."
content.add_paragraph().text = "Penting untuk terus belajar dan beradaptasi dengan perkembangan TI."
content.add_paragraph().text = "Masa depan TI penuh dengan inovasi yang menarik."

download_image("https://images.unsplash.com/photo-1507003211169-0a1dd7228f2d?w=800", "conclusion.jpg")
slide.shapes.add_picture("conclusion.jpg", Inches(5), Inches(1), width=Inches(3))

# Slide 8: Terima Kasih
slide = prs.slides.add_slide(prs.slide_layouts[0])
title = slide.shapes.title
title.text = "Terima Kasih"
subtitle = slide.placeholders[1]
subtitle.text = "Pertanyaan?\nKontak: [Email Anda]"

download_image("https://images.unsplash.com/photo-1552664730-d307ca884978?w=800", "thankyou.jpg")
slide.shapes.add_picture("thankyou.jpg", Inches(1), Inches(1), width=Inches(4))

# Save presentation
prs.save('Pengantar_Teknologi_Informasi.pptx')

# Clean up images
for file in ["title.jpg", "definition.jpg", "history.jpg", "components.jpg", "applications.jpg", "future.jpg", "conclusion.jpg", "thankyou.jpg"]:
    if os.path.exists(file):
        os.remove(file)

print("Presentasi PowerPoint telah dibuat: Pengantar_Teknologi_Informasi.pptx")