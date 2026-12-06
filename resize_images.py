import os
from PIL import Image
from pillow_heif import register_heif_opener

# Daftarkan heif opener agar bisa membaca .HEIC
try:
    register_heif_opener()
except ImportError:
    pass

categories = ['Almond', 'Mete', 'Pistachio']
data_dir = '.'
TARGET_SIZE = (300, 300)  

print("=" * 50)
print("     MENGECILKAN UKURAN RESOLUSI GAMBAR ASLI")
print("=" * 50)

for category in categories:
    path = os.path.join(data_dir, category)
    if not os.path.exists(path):
        print(f"Folder '{category}' tidak ditemukan.")
        continue
        
    count = 0
    for img_name in os.listdir(path):
        if img_name.startswith('.'):
            continue
            
        img_path = os.path.join(path, img_name)
        
        try:
            # Buka gambar, ubah ukurannya, lalu simpan kembali (overwrite)
            img = Image.open(img_path).convert('RGB')
            img = img.resize(TARGET_SIZE, Image.Resampling.LANCZOS)
            
            # Jika file aslinya HEIC, kita simpan ulang sebagai JPG agar lebih ringan dan universal
            if img_name.lower().endswith('.heic'):
                new_name = os.path.splitext(img_name)[0] + '.jpg'
                new_path = os.path.join(path, new_name)
                img.save(new_path, 'JPEG', quality=85)
                os.remove(img_path) # Hapus file HEIC aslinya yang besar
            else:
                img.save(img_path, 'JPEG', quality=85) # Timpa dengan ukuran baru yang kecil
                
            count += 1
        except Exception as e:
            print(f"Gagal meresize {img_name}: {e}")
            
    print(f"[INFO] Kategori '{category:<10}' : {count} gambar berhasil diperkecil resolusinya.")

print("=" * 50)
print("✨ SELESAI! Semua gambar kini sudah berukuran kecil dan aman untuk laptop.")