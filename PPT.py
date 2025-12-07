"""
Script untuk Generate PPT tentang Peran Pemuda dalam Agama dan Era Digital.

Dependencies: python-pptx
Cara jalankan: python generate_ppt.py
Output: peran_pemuda.pptx
"""

from pptx import Presentation
from pptx.util import Inches

def create_slide(prs, layout_index, title_text, content_text):
    """
    Fungsi helper untuk membuat slide dengan judul dan konten.
    
    Args:
        prs (Presentation): Objek presentasi.
        layout_index (int): Index layout slide (0 untuk judul, 1 untuk konten).
        title_text (str): Teks judul slide.
        content_text (str): Teks konten slide.
    
    Returns:
        Slide: Objek slide yang dibuat.
    """
    slide = prs.slides.add_slide(prs.slide_layouts[layout_index])
    slide.shapes.title.text = title_text
    if layout_index == 1:  # Layout dengan placeholder konten
        slide.placeholders[1].text = content_text
    return slide

def main():
    """
    Fungsi utama untuk membuat presentasi PPT.
    """
    try:
        # Buat presentasi baru
        prs = Presentation()
        
        # Slide 1: Judul
        create_slide(prs, 0, "Peran Pemuda Zaman Sekarang dalam Agama dan Era Digital", 
                     "Menjelajahi Tanggung Jawab, Tantangan, dan Peluang\nPresenter: [Nama Anda]\nTanggal: [Tanggal]")
        
        # Slide 2: Pendahuluan
        create_slide(prs, 1, "Pendahuluan", 
                     "- Definisi pemuda: Usia 15-35 tahun, generasi aktif dan adaptif.\n"
                     "- Tujuan: Membahas kontribusi pemuda di agama dan digital.\n"
                     "- Fakta: UNESCO: Pemuda 25% populasi dunia.")
        
        # Slide 3: Peran Pemuda dalam Agama
        create_slide(prs, 1, "Peran Pemuda dalam Agama", 
                     "- Pewaris nilai: Melestarikan tradisi, ibadah, dakwah.\n"
                     "- Agen perubahan: Memerangi intoleransi, promosi perdamaian.\n"
                     "- Contoh: Relawan sosial berbasis agama.")
        
        # Slide 4: Tantangan Pemuda dalam Agama
        create_slide(prs, 1, "Tantangan Pemuda dalam Agama", 
                     "- Modernisasi vs. Tradisi: Konflik gaya hidup.\n"
                     "- Radikalisme: Tekanan media sosial.\n"
                     "- Solusi: Pendidikan agama relevan.")
        
        # Slide 5: Peluang Pemuda dalam Agama
        create_slide(prs, 1, "Peluang Pemuda dalam Agama", 
                     "- Inovasi: Teknologi untuk dakwah digital.\n"
                     "- Kepemimpinan: Pemimpin komunitas.\n"
                     "- Dampak: Solidaritas sosial.")
        
        # Slide 6: Peran Pemuda dalam Era Digital
        create_slide(prs, 1, "Peran Pemuda dalam Era Digital", 
                     "- Inovator: Mengembangkan aplikasi, AI.\n"
                     "- Penggerak informasi: Edukasi, lawan hoaks.\n"
                     "- Contoh: Startup digital.")
        
        # Slide 7: Tantangan Pemuda dalam Era Digital
        create_slide(prs, 1, "Tantangan Pemuda dalam Era Digital", 
                     "- Kecanduan: Cyberbullying, privasi.\n"
                     "- Kesenjangan: Akses internet.\n"
                     "- Solusi: Pendidikan digital etis.")
        
        # Slide 8: Peluang Pemuda dalam Era Digital
        create_slide(prs, 1, "Peluang Pemuda dalam Era Digital", 
                     "- Ekonomi kreatif: Konten YouTube, e-commerce.\n"
                     "- Advokasi: Kampanye sosial.\n"
                     "- Dampak: Revolusi industri 4.0.")
        
        # Slide 9: Hubungan antara Agama dan Era Digital
        create_slide(prs, 1, "Hubungan antara Agama dan Era Digital", 
                     "- Integrasi: Digital untuk kuatkan agama.\n"
                     "- Tantangan: Konten sesuai nilai.\n"
                     "- Peran: Jembatan generasi.")
        
        # Slide 10: Kesimpulan
        create_slide(prs, 1, "Kesimpulan", 
                     "- Pemuda sebagai pewaris agama dan inovator digital.\n"
                     "- Tantangan diatasi dengan pendidikan.\n"
                     "- Ajakan: Jadikan agen perubahan.")
        
        # Slide 11: Referensi
        create_slide(prs, 1, "Referensi", 
                     "- UNESCO Report on Youth (2023).\n"
                     "- Pew Research Center.\n"
                     "- Kementerian Komunikasi Indonesia.")
        
        # Slide 12: Terima Kasih
        create_slide(prs, 1, "Terima Kasih", 
                     "Terima kasih atas perhatian.\nPertanyaan?")
        
        # Simpan file
        output_file = 'peran_pemuda.pptx'
        prs.save(output_file)
        print(f"PPT berhasil dibuat: {output_file}")
    
    except Exception as e:
        print(f"Error saat membuat PPT: {e}")

if __name__ == "__main__":
    main()
