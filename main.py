import os
import cv2
import numpy as np
import pandas as pd
from PIL import Image
from skimage.feature import graycomatrix, graycoprops
from sklearn.model_selection import train_test_split
from sklearn.neighbors import KNeighborsClassifier  # <--- DIUBAH KE KNN
from sklearn.preprocessing import StandardScaler      # <--- DITAMBAHKAN UNTUK NORMALISASI
from sklearn.metrics import classification_report, accuracy_score, confusion_matrix

# Daftarkan heif opener agar PIL bisa membaca file .HEIC
try:
    from pillow_heif import register_heif_opener
    register_heif_opener()
except ImportError:
    pass

categories = ['Almond', 'Mete', 'Pistachio']
data_dir = '.'

# 1. Fungsi Ekstraksi Fitur HSV (Warna)
def extract_hsv_features(image):
    hsv = cv2.cvtColor(image, cv2.COLOR_RGB2HSV)
    features = []
    for i in range(3):
        channel = hsv[:, :, i]
        features.append(np.mean(channel))
        features.append(np.std(channel))
    return features

# 2. Fungsi Ekstraksi Fitur GLCM (Tekstur)
def extract_glcm_features(image):
    gray = cv2.cvtColor(image, cv2.COLOR_RGB2GRAY)
    
    glcm = graycomatrix(gray, distances=[1], angles=[0, np.pi/4, np.pi/2, 3*np.pi/4], 
                        levels=256, symmetric=True)
    
    contrast = graycoprops(glcm, 'contrast').mean()
    dissimilarity = graycoprops(glcm, 'dissimilarity').mean()
    homogeneity = graycoprops(glcm, 'homogeneity').mean()
    energy = graycoprops(glcm, 'energy').mean()
    correlation = graycoprops(glcm, 'correlation').mean()
    asm = graycoprops(glcm, 'ASM').mean()
    
    return [contrast, dissimilarity, homogeneity, energy, correlation, asm]

# 3. Fungsi Gabungan Ekstraksi Fitur
def extract_features(image_path):
    try:
        pil_img = Image.open(image_path).convert('RGB')
        pil_img = pil_img.resize((300, 300))        
        image = np.array(pil_img)
        
        hsv_feat = extract_hsv_features(image)
        glcm_feat = extract_glcm_features(image)
        
        return hsv_feat + glcm_feat
    except Exception as e:
        print(f"Gagal memproses file {image_path}: {e}")
        return None

# 4. Proses Ekstraksi Dataset
data_rows = []
print("=" * 60)
print("     EKSTRAKSI FITUR CITRA (HSV + GLCM) - KNN MODEL")
print("=" * 60)

for category in categories:
    path = os.path.join(data_dir, category)
    if not os.path.exists(path):
        
        print(f"Peringatan: Folder '{category}' tidak ditemukan!")
        continue
        
    count = 0
    seen_files = set()
    for img_name in os.listdir(path):
        if img_name.startswith('.'):
            continue
        
        base_name = os.path.splitext(img_name)[0]
        if base_name in seen_files:
            continue
        seen_files.add(base_name)
        
        target_ext = '.jpg' if os.path.exists(os.path.join(path, base_name + '.jpg')) else '.HEIC'
        actual_img_name = base_name + target_ext
        img_path = os.path.join(path, actual_img_name)
        
        if not os.path.exists(img_path):
            img_path = os.path.join(path, img_name)

        features = extract_features(img_path)
        if features is not None:
            row = [actual_img_name] + features + [category]
            data_rows.append(row)
            count += 1
            
    print(f"[INFO] Kategori '{category:<10}' : {count} citra berhasil diekstrak.")

print("-" * 60)

# 5. Menyimpan Data ke Format Excel (.xlsx)
if len(data_rows) > 0:
    columns = [
        'Nama_File',
        'Hue_Mean', 'Hue_Std', 'Saturation_Mean', 'Saturation_Std', 'Value_Mean', 'Value_Std',
        'GLCM_Contrast', 'GLCM_Dissimilarity', 'GLCM_Homogeneity', 'GLCM_Energy', 'GLCM_Correlation', 'GLCM_ASM',
        'Label'
    ]
    
    df = pd.DataFrame(data_rows, columns=columns)
    excel_filename = 'dataset_fitur_hsv_glcm.xlsx'
    df.to_excel(excel_filename, index=False)
    print(f"✨ [SUKSES] Dataset berhasil disimpan ke file: {excel_filename}")
    
    # 6. Training dan Evaluasi Model Klasifikasi (KNN)
    X = df.iloc[:, 1:-1].values  # Fitur numerik
    y = df['Label'].values       # Label kategori
    
    # Proporsi standar: 80% data latih (training), 20% data uji (testing)
    X_train, X_test, y_train, y_test = train_test_split(X, y, test_size=0.2, random_state=42)
    
    # Normalisasi fitur (PENTING untuk KNN agar skala jaraknya seimbang)
    scaler = StandardScaler()
    X_train_scaled = scaler.fit_transform(X_train)
    X_test_scaled = scaler.transform(X_test)
    
    # Inisialisasi dan Latih Model KNN (Contoh: n_neighbors=5)
    clf = KNeighborsClassifier(n_neighbors=5)
    clf.fit(X_train_scaled, y_train)
    
    y_pred = clf.predict(X_test_scaled)
    
    print("\n" + "=" * 60)
    print("            HASIL EVALUASI MODEL KNN KLASIFIKASI")
    print("=" * 60)
    print(f"Akurasi Model : {accuracy_score(y_test, y_pred) * 100:.2f}%\n")
    print("Classification Report:")
    print(classification_report(y_test, y_pred))

    cm = confusion_matrix(y_test, y_pred, labels=categories)
    print("Confusion Matrix (Baris = Aktual, Kolom = Prediksi):")
    cm_df = pd.DataFrame(cm, index=[f"{c} (Akt)" for c in categories], columns=[f"{c} (Pred)" for c in categories])
    print(cm_df)

    print("\nSpesifisitas (Specificity = TN / (TN + FP)) per Kelas:")
    total_uji = cm.sum()
    for idx, cls_name in enumerate(categories):
        tp = cm[idx, idx]
        fp = cm[:, idx].sum() - tp
        fn = cm[idx, :].sum() - tp
        tn = total_uji - tp - fp - fn
        spec = tn / (tn + fp) if (tn + fp) > 0 else 0.0
        print(f"  - {cls_name:<10}: {spec:.4f} (TN={tn}, FP={fp})")
    print("=" * 60)
else:
    print("\n[ERROR] Tidak ada data citra yang berhasil diproses. Periksa kembali isi folder Anda.")