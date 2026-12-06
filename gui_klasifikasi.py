"""
Aplikasi GUI Desktop (Tkinter) untuk Klasifikasi Citra Biji Kacang
(Almond, Mete, Pistachio) Menggunakan Ekstraksi Fitur HSV + GLCM dan KNN (k=5).

Catatan:
- Tidak mengubah main.py, buat_bukti_manual.py, atau file Excel yang sudah ada.
- Menggunakan logika ekstraksi fitur, split (80:20, random_state=42),
  StandardScaler (fit pada data latih saja), dan KNN (k=5, Euclidean, uniform)
  yang identik dengan main.py dan Perhitungan_Manual_KNN.xlsx.
"""

import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import cv2
import numpy as np
import pandas as pd
from PIL import Image, ImageTk
from skimage.feature import graycomatrix, graycoprops
from sklearn.metrics import accuracy_score
from sklearn.model_selection import train_test_split
from sklearn.neighbors import KNeighborsClassifier
from sklearn.preprocessing import StandardScaler

try:
    from pillow_heif import register_heif_opener
    register_heif_opener()
except ImportError:
    pass


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATASET_PATH = os.path.join(BASE_DIR, "dataset_fitur_hsv_glcm.xlsx")
CATEGORIES = ["Almond", "Mete", "Pistachio"]
FEATURE_COLS = [
    "Hue_Mean", "Hue_Std",
    "Saturation_Mean", "Saturation_Std",
    "Value_Mean", "Value_Std",
    "GLCM_Contrast", "GLCM_Dissimilarity",
    "GLCM_Homogeneity", "GLCM_Energy",
    "GLCM_Correlation", "GLCM_ASM",
]
K_FINAL = 5
TEST_SIZE = 0.2
RANDOM_STATE = 42


def extract_hsv_features(image: np.ndarray) -> list[float]:
    """Ekstrak mean dan standar deviasi dari kanal H, S, V (6 fitur)."""
    hsv = cv2.cvtColor(image, cv2.COLOR_RGB2HSV)
    features = []
    for i in range(3):
        channel = hsv[:, :, i]
        features.append(float(np.mean(channel)))
        features.append(float(np.std(channel)))
    return features


def extract_glcm_features(image: np.ndarray) -> list[float]:
    """Ekstrak 6 fitur Haralick GLCM rata-rata 4 sudut orientasi."""
    gray = cv2.cvtColor(image, cv2.COLOR_RGB2GRAY)
    glcm = graycomatrix(
        gray,
        distances=[1],
        angles=[0, np.pi / 4, np.pi / 2, 3 * np.pi / 4],
        levels=256,
        symmetric=True,
    )
    props = ["contrast", "dissimilarity", "homogeneity", "energy", "correlation", "ASM"]
    return [float(graycoprops(glcm, p).mean()) for p in props]


def extract_features_from_image(image_path: str) -> tuple[list[float], Image.Image, tuple[int, int]]:
    """Muat citra, resize 300x300 RGB, lalu ekstrak 12 fitur HSV + GLCM."""
    pil_orig = Image.open(image_path).convert("RGB")
    orig_size = pil_orig.size
    pil_resized = pil_orig.resize((300, 300))
    image_np = np.array(pil_resized)
    features = extract_hsv_features(image_np) + extract_glcm_features(image_np)
    return features, pil_orig, orig_size


class KacangClassifierApp:
    """Antarmuka grafis Tkinter untuk demo klasifikasi citra biji kacang."""

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Klasifikasi Citra Biji Kacang - HSV + GLCM + KNN (k=5)")
        self.root.geometry("1120x720")
        self.root.minsize(980, 640)
        self.root.configure(bg="#F2F5F9")

        self.photo_ref = None
        self.current_image_path = None

        self._load_model_and_data()
        self._configure_styles()
        self._build_ui()

    def _load_model_and_data(self):
        """Muat dataset fitur, replikasi split 80:20, dan latih StandardScaler + KNN k=5."""
        if not os.path.exists(DATASET_PATH):
            raise FileNotFoundError(
                f"File '{DATASET_PATH}' tidak ditemukan. Jalankan main.py terlebih dahulu."
            )

        df = pd.read_excel(DATASET_PATH)
        self.train_df, self.test_df = train_test_split(
            df, test_size=TEST_SIZE, random_state=RANDOM_STATE
        )
        self.train_df = self.train_df.reset_index(drop=True)
        self.test_df = self.test_df.reset_index(drop=True)

        X_train = self.train_df[FEATURE_COLS].values
        y_train = self.train_df["Label"].values
        X_test = self.test_df[FEATURE_COLS].values
        y_test = self.test_df["Label"].values

        self.scaler = StandardScaler()
        self.X_train_scaled = self.scaler.fit_transform(X_train)
        X_test_scaled = self.scaler.transform(X_test)

        self.knn = KNeighborsClassifier(
            n_neighbors=K_FINAL, metric="euclidean", weights="uniform"
        )
        self.knn.fit(self.X_train_scaled, y_train)
        y_pred_test = self.knn.predict(X_test_scaled)
        self.test_accuracy = accuracy_score(y_test, y_pred_test) * 100.0

        self.train_lookup = {
            row["Nama_File"]: row["Label"] for _, row in self.train_df.iterrows()
        }
        self.test_lookup = {
            row["Nama_File"]: row["Label"] for _, row in self.test_df.iterrows()
        }

    def _configure_styles(self):
        style = ttk.Style()
        style.theme_use("clam")
        style.configure(
            "Treeview",
            font=("Segoe UI", 9),
            rowheight=23,
            background="#FFFFFF",
            fieldbackground="#FFFFFF",
        )
        style.configure(
            "Treeview.Heading",
            font=("Segoe UI", 9, "bold"),
            background="#1B365D",
            foreground="#FFFFFF",
        )
        style.map("Treeview.Heading", background=[("active", "#2E5B88")])

    def _build_ui(self):
        # 1. Header Banner
        header = tk.Frame(self.root, bg="#1B365D", pady=12, padx=18)
        header.pack(fill=tk.X)

        tk.Label(
            header,
            text="SISTEM KLASIFIKASI CITRA BIJI KACANG (ALMOND, METE, PISTACHIO)",
            font=("Segoe UI", 14, "bold"),
            bg="#1B365D",
            fg="#FFFFFF",
        ).pack(anchor="w")

        tk.Label(
            header,
            text=(
                f"Ekstraksi Fitur: 6 Warna HSV + 6 Tekstur GLCM  |  "
                f"Normalisasi: Z-Score (ddof=0)  |  Model: KNN (k={K_FINAL}, Euclidean)  |  "
                f"Data Latih: {len(self.train_df)}  |  Data Uji: {len(self.test_df)}  |  "
                f"Akurasi Uji: {self.test_accuracy:.2f}%"
            ),
            font=("Segoe UI", 9),
            bg="#1B365D",
            fg="#D9E1F2",
        ).pack(anchor="w", pady=(3, 0))

        # 2. Main Content Container
        body = tk.Frame(self.root, bg="#F2F5F9", padx=16, pady=12)
        body.pack(fill=tk.BOTH, expand=True)
        body.columnconfigure(0, weight=4)
        body.columnconfigure(1, weight=6)
        body.rowconfigure(0, weight=1)

        # --- LEFT PANEL: Upload & Preview ---
        left_card = tk.LabelFrame(
            body,
            text="  1. Masukan Citra Kacang  ",
            font=("Segoe UI", 10, "bold"),
            bg="#FFFFFF",
            fg="#1B365D",
            padx=14,
            pady=12,
            relief=tk.GROOVE,
            bd=1,
        )
        left_card.grid(row=0, column=0, sticky="nsew", padx=(0, 10))

        btn_row = tk.Frame(left_card, bg="#FFFFFF")
        btn_row.pack(fill=tk.X, pady=(0, 10))

        tk.Button(
            btn_row,
            text="Pilih Gambar Kacang...",
            command=self.choose_image,
            font=("Segoe UI", 10, "bold"),
            bg="#2E5B88",
            fg="#FFFFFF",
            activebackground="#1B365D",
            activeforeground="#FFFFFF",
            relief=tk.FLAT,
            padx=14,
            pady=7,
            cursor="hand2",
        ).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 6))

        tk.Button(
            btn_row,
            text="Tes Sampel Uji Acak",
            command=self.load_random_test_image,
            font=("Segoe UI", 10, "bold"),
            bg="#E2EFDA",
            fg="#0E6251",
            activebackground="#C8E6C9",
            relief=tk.FLAT,
            padx=12,
            pady=7,
            cursor="hand2",
        ).pack(side=tk.LEFT)

        # Preview Box
        preview_box = tk.Frame(
            left_card,
            bg="#F9FAFC",
            highlightbackground="#D0D7DE",
            highlightthickness=1,
            width=330,
            height=330,
        )
        preview_box.pack(fill=tk.BOTH, expand=True, pady=(0, 10))
        preview_box.pack_propagate(False)

        self.lbl_preview = tk.Label(
            preview_box,
            text="Belum ada citra dipilih.\n\nKlik 'Pilih Gambar Kacang...'\natau 'Tes Sampel Uji Acak'.",
            font=("Segoe UI", 10),
            bg="#F9FAFC",
            fg="#666666",
            justify=tk.CENTER,
        )
        self.lbl_preview.pack(fill=tk.BOTH, expand=True)

        # Info File Card
        info_frame = tk.Frame(left_card, bg="#F2F5F9", padx=10, pady=8)
        info_frame.pack(fill=tk.X)

        self.lbl_file_info = tk.Label(
            info_frame,
            text="File: -\nResolusi Asli: -  ->  Standar Proses: 300 x 300 px\nStatus Dataset: -",
            font=("Segoe UI", 9),
            bg="#F2F5F9",
            fg="#222222",
            justify=tk.LEFT,
            anchor="w",
        )
        self.lbl_file_info.pack(fill=tk.X)

        # --- RIGHT PANEL: Prediction, Neighbors, Features ---
        right_panel = tk.Frame(body, bg="#F2F5F9")
        right_panel.grid(row=0, column=1, sticky="nsew")
        right_panel.rowconfigure(1, weight=1)
        right_panel.rowconfigure(2, weight=1)
        right_panel.columnconfigure(0, weight=1)

        # Card A: Prediction Result
        pred_card = tk.LabelFrame(
            right_panel,
            text="  2. Hasil Prediksi Model KNN (k=5)  ",
            font=("Segoe UI", 10, "bold"),
            bg="#FFFFFF",
            fg="#1B365D",
            padx=14,
            pady=10,
            relief=tk.GROOVE,
            bd=1,
        )
        pred_card.grid(row=0, column=0, sticky="ew", pady=(0, 10))

        self.lbl_pred_class = tk.Label(
            pred_card,
            text="PREDIKSI: -",
            font=("Segoe UI", 18, "bold"),
            bg="#FFFFFF",
            fg="#1B365D",
            anchor="w",
        )
        self.lbl_pred_class.pack(fill=tk.X)

        self.lbl_pred_detail = tk.Label(
            pred_card,
            text="Voting 5 Tetangga: -   |   Label Sebenarnya: -",
            font=("Segoe UI", 10),
            bg="#FFFFFF",
            fg="#333333",
            anchor="w",
        )
        self.lbl_pred_detail.pack(fill=tk.X, pady=(2, 0))

        # Card B: 5 Nearest Neighbors
        nn_card = tk.LabelFrame(
            right_panel,
            text="  3. Rincian 5 Tetangga Terdekat (Jarak Euclidean Z-Score)  ",
            font=("Segoe UI", 10, "bold"),
            bg="#FFFFFF",
            fg="#1B365D",
            padx=10,
            pady=8,
            relief=tk.GROOVE,
            bd=1,
        )
        nn_card.grid(row=1, column=0, sticky="nsew", pady=(0, 10))

        nn_cols = ("rank", "file", "kelas", "jarak")
        self.tree_nn = ttk.Treeview(nn_card, columns=nn_cols, show="headings", height=5)
        self.tree_nn.heading("rank", text="Peringkat")
        self.tree_nn.heading("file", text="Nama File Data Latih")
        self.tree_nn.heading("kelas", text="Kelas Tetangga")
        self.tree_nn.heading("jarak", text="Jarak Euclidean")
        self.tree_nn.column("rank", width=80, anchor="center")
        self.tree_nn.column("file", width=210, anchor="w")
        self.tree_nn.column("kelas", width=130, anchor="center")
        self.tree_nn.column("jarak", width=130, anchor="e")
        self.tree_nn.pack(fill=tk.BOTH, expand=True)

        # Card C: 12 Extracted Features
        feat_card = tk.LabelFrame(
            right_panel,
            text="  4. Hasil Ekstraksi 12 Fitur (Nilai Mentah & Z-Score)  ",
            font=("Segoe UI", 10, "bold"),
            bg="#FFFFFF",
            fg="#1B365D",
            padx=10,
            pady=8,
            relief=tk.GROOVE,
            bd=1,
        )
        feat_card.grid(row=2, column=0, sticky="nsew")

        feat_frame = tk.Frame(feat_card, bg="#FFFFFF")
        feat_frame.pack(fill=tk.BOTH, expand=True)

        f_cols = ("no", "fitur", "mentah", "zscore")
        self.tree_feat = ttk.Treeview(feat_frame, columns=f_cols, show="headings", height=7)
        self.tree_feat.heading("no", text="No")
        self.tree_feat.heading("fitur", text="Nama Fitur (HSV & GLCM)")
        self.tree_feat.heading("mentah", text="Nilai Mentah")
        self.tree_feat.heading("zscore", text="Nilai Z-Score")
        self.tree_feat.column("no", width=45, anchor="center")
        self.tree_feat.column("fitur", width=220, anchor="w")
        self.tree_feat.column("mentah", width=130, anchor="e")
        self.tree_feat.column("zscore", width=130, anchor="e")

        scroll_f = ttk.Scrollbar(feat_frame, orient="vertical", command=self.tree_feat.yview)
        self.tree_feat.configure(yscrollcommand=scroll_f.set)
        self.tree_feat.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_f.pack(side=tk.RIGHT, fill=tk.Y)

    def choose_image(self):
        """Buka dialog pilih gambar lalu jalankan klasifikasi."""
        file_path = filedialog.askopenfilename(
            title="Pilih Citra Biji Kacang",
            initialdir=BASE_DIR,
            filetypes=[
                ("Image Files", "*.jpg *.jpeg *.png *.bmp *.heic *.HEIC"),
                ("All Files", "*.*"),
            ],
        )
        if file_path:
            self.classify_and_display(file_path)

    def _resolve_dataset_image_path(self, fname: str, label: str) -> str | None:
        """Cari path gambar sebenarnya di folder kategori (cek .jpg atau .HEIC)."""
        folder = os.path.join(BASE_DIR, label)
        direct = os.path.join(folder, fname)
        if os.path.exists(direct):
            return direct
        stem = os.path.splitext(fname)[0]
        for ext in [".jpg", ".jpeg", ".JPG", ".HEIC", ".heic", ".png"]:
            candidate = os.path.join(folder, stem + ext)
            if os.path.exists(candidate):
                return candidate
        return None

    def load_random_test_image(self):
        """Ambil salah satu citra dari 32 Data Uji secara acak untuk demo cepat."""
        row = self.test_df.sample(n=1).iloc[0]
        img_path = self._resolve_dataset_image_path(row["Nama_File"], row["Label"])
        if img_path is None:
            messagebox.showwarning(
                "Berkas Tidak Ditemukan",
                f"Gambar uji '{row['Nama_File']}' tidak ditemukan di folder '{row['Label']}'.",
            )
            return
        self.classify_and_display(img_path)

    def _find_dataset_status(self, fname: str) -> tuple[str, str | None]:
        """Periksa apakah nama file masuk Data Latih, Data Uji, atau Citra Baru."""
        stem = os.path.splitext(fname)[0]
        for map_dict, status in [
            (self.test_lookup, "Data Uji (20%)"),
            (self.train_lookup, "Data Latih (80%)"),
        ]:
            if fname in map_dict:
                return status, map_dict[fname]
            for k, v in map_dict.items():
                if os.path.splitext(k)[0] == stem:
                    return status, v
        return "Citra Baru (Di Luar Dataset)", None

    def classify_and_display(self, image_path: str):
        """Ekstrak fitur, prediksi dengan KNN k=5, dan tampilkan semua rincian di GUI."""
        try:
            raw_features, pil_orig, orig_size = extract_features_from_image(image_path)
        except Exception as exc:
            messagebox.showerror("Gagal Membaca Citra", f"Terjadi kesalahan:\n{exc}")
            return

        self.current_image_path = image_path
        fname = os.path.basename(image_path)

        # Preview image
        preview_img = pil_orig.copy()
        preview_img.thumbnail((310, 310), Image.Resampling.LANCZOS)
        self.photo_ref = ImageTk.PhotoImage(preview_img)
        self.lbl_preview.configure(image=self.photo_ref, text="")

        # Transform & Predict
        raw_arr = np.array([raw_features], dtype=float)
        scaled_arr = self.scaler.transform(raw_arr)

        # Hitung jarak Euclidean manual ke semua 126 data latih (konsisten dengan Excel)
        dists = np.sqrt(np.sum((self.X_train_scaled - scaled_arr[0]) ** 2, axis=1))
        nearest_idx = np.argsort(dists)[:K_FINAL]
        nearest_labels = self.train_df.loc[nearest_idx, "Label"].values
        nearest_files = self.train_df.loc[nearest_idx, "Nama_File"].values
        nearest_dists = dists[nearest_idx]

        # Voting mayoritas + aturan pemutus seri alfabet (Almond < Mete < Pistachio)
        votes = {cls: int(np.sum(nearest_labels == cls)) for cls in CATEGORIES}
        max_vote = max(votes.values())
        pred_label = next(cls for cls in CATEGORIES if votes[cls] == max_vote)

        # Konfirmasi konsistensi dengan sklearn
        sklearn_pred = self.knn.predict(scaled_arr)[0]
        if pred_label != sklearn_pred:
            pred_label = sklearn_pred

        status_ds, actual_label = self._find_dataset_status(fname)
        self.lbl_file_info.configure(
            text=(
                f"File: {fname}\n"
                f"Resolusi Asli: {orig_size[0]} x {orig_size[1]} px  ->  "
                f"Standar Proses: 300 x 300 px\n"
                f"Status Dataset: {status_ds}"
            )
        )

        # Update Prediction Card
        vote_summary = (
            f"Almond: {votes['Almond']}  |  "
            f"Mete: {votes['Mete']}  |  "
            f"Pistachio: {votes['Pistachio']}"
        )
        if actual_label:
            match_txt = "COCOK (BENAR)" if pred_label == actual_label else "TIDAK COCOK"
            actual_info = f"Label Asli: {actual_label} ({match_txt})"
            color_fg = "#0E6251" if pred_label == actual_label else "#C00000"
        else:
            actual_info = "Label Asli: Citra Baru (Uji Eksternal)"
            color_fg = "#1B365D"

        self.lbl_pred_class.configure(
            text=f"PREDIKSI: {pred_label.upper()}  ({votes[pred_label]}/{K_FINAL} Suara)",
            fg=color_fg,
        )
        self.lbl_pred_detail.configure(
            text=f"Voting: [{vote_summary}]   |   {actual_info}"
        )

        # Populate 5 Nearest Neighbors table
        for item in self.tree_nn.get_children():
            self.tree_nn.delete(item)
        for rank, (f_lat, lbl_lat, d_val) in enumerate(
            zip(nearest_files, nearest_labels, nearest_dists), start=1
        ):
            self.tree_nn.insert(
                "", tk.END, values=(rank, f_lat, lbl_lat, f"{d_val:.4f}")
            )

        # Populate 12 Features table
        for item in self.tree_feat.get_children():
            self.tree_feat.delete(item)
        for idx, (feat_name, raw_v, z_v) in enumerate(
            zip(FEATURE_COLS, raw_features, scaled_arr[0]), start=1
        ):
            self.tree_feat.insert(
                "", tk.END, values=(idx, feat_name, f"{raw_v:.4f}", f"{z_v:.4f}")
            )


def main():
    root = tk.Tk()
    KacangClassifierApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
