import tkinter as tk
from tkinter import ttk, messagebox
import pandas as pd
import numpy as np
import random
from math import sqrt
from sklearn.cluster import KMeans
from scipy.optimize import linear_sum_assignment
import unicodedata
import re
import time
import threading

RANDOM_SEED = 42
random.seed(RANDOM_SEED)
np.random.seed(RANDOM_SEED)
# --- Kompaktlık ağırlıkları (tekte tutuyoruz) ---
# --- Hayalet makineler: GUI'de çizilmeyecek, sadece algoritma konum sözlüğünde yer alacak ---
HAYALET_MAKINELER = {
    "Üst İşletme": {  # Üst grid: satır 0, sütun 8 boşluğu 43-55 arası
        49: (0, 8),
    },
    "Alt İşletme": {  # Alt grid: satır 0, sütun 15 boşluğu 210-198 arası; sütun 23 boşluğu 162-150 arası
        204: (0, 15),
        156: (0, 23),
    },
}



def normalize_name(isim):
    if not isinstance(isim, str):
        isim = str(isim)
    s = isim.strip().lower()
    s = s.replace('ı', 'i').replace('İ', 'i')
    s = unicodedata.normalize('NFKD', s).encode('ASCII', 'ignore').decode('utf-8')
    s = re.sub(r'\s+', ' ', s)
    return s.strip()
def get_normalized_tecrube_dict(tecrube_dict):
    normalized_dict = {}
    for vardiya, plist in tecrube_dict.items():
        normalized_dict[vardiya] = {}
        for isim, tecrube_set in plist.items():
            norm_isim = normalize_name(isim)
            normalized_dict[vardiya][norm_isim] = tecrube_set
    return normalized_dict

VARDIYA_LISTELERI = {
    "AYKUT VARDİYA": [
        "ABDULLAH VERGUL", "ADEM YILMAZ", "AHMET KOYUN", "AHMET OZVATAN", "ATILLA OZCAN", "BEYTULLAH TETIK",
        "CAHFER AGIRMAN", "DENIZ YILDIZ", "EMIR VATANSEVER",  "ENDER DINC", "ERAY ERDIL",
        "ERAY OZLEM", "ERKAN BINGOL", "ERKAN CETIN", "FIRUZE SEN", "GOKHAN CALICI", "HALIL MURATHAN",
        "HALIM ERGUN", "HUSEYIN YILDIRIM", "ILHAMI YILDIZ", "ILYAS OZTURK", "ISMAIL ATAY", "ISMAIL CETINKAYA",
        "ISMAIL SIMSEK", "IZZETTIN ILIK", "KADIR KUNDUZ", "KENAN BARIS", "KENAN KAYA", "KUBRA DURMAZ",
        "MEHMET ALI EREN", "MEHMET ESEN", "MUHAMMED CAGLAR", "MUHAMMET TIRPAN", "MURAT DIKMEN",
        "MUSTAFA YANMAZ", "NACI KAYA", "NAIL AHLAT", "NURULLAH GUMUS", "OZAN RAHIM SEVGI", "OZCAN GOKCE",
        "RECEP DURMUS",  "SEVAL YILDIZ", "SERHAN AKTAN", "SERHAT GUNDUK", "UGUR TEMUR",
        "UFUK YAKUT", "YAKUP DINC", "YILMAZ DURSUN", "YUSUF ISIK", "YUSUF TURAN", "ZEKERIYA SERBEST",
        "ZUBEYDE DEMIRCAN"
    ],
    "AMİL VARDİYA": [
        "AHMET AKSU", "AHMET OZDEMIR", "ATALAY SERBEST", "AYTEKIN AVCI", "BARIS AYDIN", "CANAN DEMIRCAN",
        "CEMAL DENIZ", "CELAL ALTUNER", "CEVDET BOZKURT", "DAVUT MACIT", "EMIRHAN ORNEK", "ENGIN KAYA",
        "ERCAN DURSUN", "ERCAN KARAGUZEL", "ERSIN TASDEMIR", "EYUP COSKUN", "FARUK ULKER", "FATIH BAYRAK",
        "FERHAT GULER",  "HAKAN ABBAS", "HASAN AYAN", "HASAN DEMIRAY", "HASAN GOZTOK",
        "IBRAHIM TASDEMIR", "LOKMAN FILIZ", "MAHMUT NESIMI KONESU", "MAHMUT YADIKAR", "MEHMET ORAL",
        "MEHMET YILDIRIM", "MEHMET YORU", "METIN ASLAN", "MUCAHIT ALTUNER", "MUHARREM KOKCE", 
        "MUSTAFA ALTINISIK", "NECATI MARANGOZ", "NESIH BEYAZIT", "NURULLAH BAY", "OGUZHAN ESEN", "OMER EVNI",
        "ONUR BALOGLU", "OSMAN TOPCU", "RIDVAN ISKENDER", "SABAN TUTU", "SAMI UZUN", "SATILMIS SAHIN",
        "SERKAN PARLAK", "SUKRU CEKER", "TANER GEZICI", "VEDAT ARAZ", "VEYSEL CINAR", "YASEMIN OZER",
        "YASAR EREN", "YUSUF AKSOY"
    ],
    "GÜRHAN VARDİYA": [
         "ABUZER SARSICI",  "BAYRAM UYAR", 
         "CAN SEN", "CELAL BOLLUK", "CIHAT KACAR",  "EMIN OK", "EMIRAY SAVURAN",
        "EMRULLAH ZEYBEL",  "ENES ALIM", "ERCAN AVCI", "EROL SALCI", "FARUK ATALAY", "FATIH ERMIS",
        "FATIH YILMAZ", "GURSEL TUKEL", "GUVEN SOYER", "HAMZA SEYMEN", "HUSEYIN BALCI", "HUSEYIN COBAN",
         "IBRAHIM EMRE TURAN", "IDRIS ALTUNER", 
         "MUHAMMED KALABAS", "MURAT DURAK", 
        "MURAT YAVUZ", "MUSTAFA BALKAN", "MUSTAFA INCI", "MUSTAFA SAHIN", "NURETTIN INAN",
        "OGUZ KAAN KOS", "OLCAY KARA", "ONURCAN YILMAZ", "ORHAN CAKMAK", "OYA DEMIRCAN", "RESAT BAYRAM",
        "SELIM AGIRMAN", "SEYMA NUR YILDIRIM", "SERHAT YILMAZ", "TANER PALABIYIK", "UFUK OZTURK",
        "YAFES CIFTCI", "YASIN DEMIRCI", "YENER ONDER", "YUNUS EMRE BAYIR", "ZULKUF AKTAN"
    ]
}

HARICI_PERSONELLER = [
    "ERCAN KAHRAMAN", "TURGUT OZTURK", "BULENT AKGUL", "EMRAN DOGAN", "NIMET GULMUS"
]

EXCEL_DOSYA_YOLU = "personel_makine_veri_sirali_NEW.xlsx"

class VardiyaApp:
    RENKLER = {
        "Açık": "lightgreen",
        "Kapalı": "deeppink",
        "Bakım": "yellow",
        "Arıza": "lightcoral",
        "Sipariş Yok": "lightskyblue",
        "Eleman Yetersizliği": "mediumorchid"
    }
    DURUMLAR = list(RENKLER.keys())

    def __init__(self, root):
        self.root = root
        self.root.title("Vardiya Atama Sistemi")
        self.root.geometry("1920x1080")
        self.secili_durum = tk.StringVar(value="Açık")
        self.isletme_tipi = tk.StringVar(value="Üst İşletme")
        self.secili_makineler = set()
        self.makine_durumlari = {}
        self.makine_koordinatlari = {}
        self.makine_listesi = {}
        self.label_refs = {}
        self.vardiya_var = tk.StringVar(value="AYKUT VARDİYA")
        self.secili_makine_sayisi_var = tk.StringVar(value="Seçili Makine: 0")
        self.acik_makine_sayisi_var = tk.StringVar(value="Açık Makine: 0")
        self.personel_durumlari = {}
        self.aktif_personel_sayisi_var = tk.StringVar(value="Aktif Personel: 0")
        self.atama_sonuclari = []
        self.ust_personel_sayisi = tk.StringVar()
        self.alt_personel_sayisi = tk.StringVar()
        self.harici_eklenenler = set()
        self.atanmis_personeller = {}
        self.atandi_dict = {}
         
        self.create_top_controls()
        self.create_grid_canvas()     # BUNU EKLE
        self.create_legend()
        self.create_personel_panel()
        self.create_harici_panel()
        self.progress_var = tk.DoubleVar(value=0.0)   # 0..100
        self.progress_text_var = tk.StringVar(value="%0")
        self.create_sag_alt_panel()
        self.root.after(200, self.create_grid)   # Grid'i geç çağırıyoruz

    def update_acik_makine_sayisi(self):
        acik = sum(1 for d in self.makine_durumlari.values() if d == "Açık")
        self.acik_makine_sayisi_var.set(f"Açık Makine: {acik}")
       
    def create_top_controls(self):
        top = ttk.Frame(self.root)
        top.pack(pady=10, anchor="nw")
        ttk.Label(top, text="Durum Seçin:").pack(side="left", padx=5)
        ttk.Combobox(top, textvariable=self.secili_durum, values=self.DURUMLAR, state="readonly").pack(side="left", padx=5)
        ttk.Button(top, text="Seçilenleri Uygula", command=self.uygula).pack(side="left", padx=5)
        ttk.Label(top, text="İşletme Seç:").pack(side="left", padx=5)
        ttk.Combobox(top, textvariable=self.isletme_tipi, values=["Üst İşletme", "Alt İşletme"], state="readonly").pack(side="left", padx=5)
        ttk.Button(top, text="Yükle", command=self.create_grid).pack(side="left", padx=5)
        ttk.Label(top, text="Vardiya Seç:").pack(side="left", padx=5)
        ttk.Combobox(top, textvariable=self.vardiya_var, values=list(VARDIYA_LISTELERI.keys()), state="readonly").pack(side="left", padx=5)
        ttk.Button(top, text="Personel Listesini Göster", command=self.show_personel_listesi).pack(side="left", padx=5)
        ttk.Button(top, text="Vardiya Oluştur", command=self.vardiya_olustur_tarama_tabanli).pack(side="left", padx=5)
        ttk.Button(top, text="Vardiya Raporu", command=self.vardiya_raporu_ac).pack(side="left", padx=5)
        ttk.Button(top, text="Reset", command=self.sifirla).pack(side="left", padx=5)

    def create_grid_canvas(self):
        self.grid_canvas = tk.Canvas(self.root, height=400)
        self.grid_frame = tk.Frame(self.grid_canvas)
        self.canvas_window = self.grid_canvas.create_window((0, 0), window=self.grid_frame, anchor="nw")
        self.grid_canvas.pack(fill="both", expand=False)

    def create_legend(self):
        renk_frame = ttk.LabelFrame(self.root, text="Makine Durumları - Renk Açıklamaları")
        renk_frame.pack(pady=40, padx=10, fill="x")
        for durum, hex_color in self.RENKLER.items():
            frame = ttk.Frame(renk_frame)
            frame.pack(side="left", padx=10)
            renk_box = tk.Canvas(frame, width=20, height=20, bg=hex_color, highlightthickness=1, highlightbackground="black")
            renk_box.pack(side="left")
            ttk.Label(frame, text=f"{durum}").pack(side="left", padx=5)

    def create_grid(self):
        try:    
            for widget in self.grid_frame.winfo_children():
                widget.destroy()
            self.label_refs.clear()
            self.makine_durumlari.clear()
            self.makine_koordinatlari.clear()
            self.makine_listesi.clear()
            self.grid_yapisi_ust = [
                ["1", "7", "13", "19", "25", "31", "37", "43", "", "55", "61", "67", "73", "79", "85", "91", "97", "103", "109"],
                ["2", "8", "14", "20", "26", "32", "38", "44", "50", "56", "62", "68", "74", "80", "86", "92", "98", "104", "110"],
                ["3", "9", "15", "21", "27", "33", "39", "45", "51", "57", "63", "69", "75", "81", "87", "93", "99", "105", "111"],
                ["4", "10", "16", "22", "28", "34", "40", "46", "52", "58", "64", "70", "76", "82", "88", "94", "100", "106", "112"],
                ["5", "11", "17", "23", "29", "35", "41", "47", "53", "59", "65", "71", "77", "83", "89", "95", "101", "107", "113"],
                ["6", "12", "18", "24", "30", "36", "42", "48", "54", "60", "66", "72", "78", "84", "90", "96", "102", "108", "114"]
            ]
            self.grid_yapisi_alt = [
                ["294", "288", "282", "276", "270", "264", "258", "252", "246", "240", "234", "228", "222", "216", "210", "", "198", "192", "186", "180", "174", "168", "162", "", "150", "144", "138", "132", "126", "120"],
                ["293", "287", "281", "275", "269", "263", "257", "251", "245", "239", "233", "227", "221", "215", "209", "203", "197", "191", "185", "179", "173", "167", "161", "155", "149", "143", "137", "131", "125", "119"],
                ["292", "286", "280", "274", "268", "262", "256", "250", "244", "238", "232", "226", "220", "214", "208", "202", "196", "190", "184", "178", "172", "166", "160", "154", "148", "142", "136", "130", "124", "118"],
                ["291", "285", "279", "273", "267", "261", "255", "249", "243", "237", "231", "225", "219", "213", "207", "201", "195", "189", "183", "177", "171", "165", "159", "153", "147", "141", "135", "129", "123", "117"],
                ["290", "284", "278", "272", "266", "260", "254", "248", "242", "236", "230", "224", "218", "212", "206", "200", "194", "188", "182", "176", "170", "164", "158", "152", "146", "140", "134", "128", "122", "116"],
                ["289", "283", "277", "271", "265", "259", "253", "247", "241", "235", "229", "223", "217", "211", "205", "199", "193", "187", "181", "175", "169", "163", "157", "151", "145", "139", "133", "127", "121", "115"]
            ]
            grid = self.grid_yapisi_ust if self.isletme_tipi.get() == "Üst İşletme" else self.grid_yapisi_alt
            for r, row in enumerate(grid):
                for c, makine in enumerate(row):
                    if not makine.strip():
                        continue
                    is_alt = self.isletme_tipi.get() == "Alt İşletme"
                    width = 6 if is_alt else 10
                    height = 4
                    font_size = 8
                    lbl = tk.Label(self.grid_frame, text=makine, width=width, height=height, relief="solid", borderwidth=1,
                                bg=self.RENKLER["Açık"], font=("Arial", font_size), fg="black")
                    lbl.grid(row=r, column=c, padx=2, pady=2)
                    lbl.bind("<Button-1>", lambda e, m=makine: self.sec_label(m))
                    self.label_refs[makine] = lbl
                    self.makine_durumlari[makine] = "Açık"
                    self.makine_koordinatlari[makine] = (r, c)
                    self.makine_listesi[makine] = "Tek Plaka"
            self.update_acik_makine_sayisi() 
            print("✅ Grid oluşturuldu")   # <<< EKLE
        except Exception as e:
            import traceback
            traceback.print_exc()      
    
    def sec_label(self, makine):
        if makine in self.secili_makineler:
            self.secili_makineler.remove(makine)
            self.label_refs[makine].config(bg=self.RENKLER[self.makine_durumlari[makine]], fg="black")
        else:
            self.secili_makineler.add(makine)
            self.label_refs[makine].config(bg="black", fg="white")
        self.secili_makine_sayisi_var.set(f"Seçili Makine: {len(self.secili_makineler)}")

    def uygula(self):
        durum = self.secili_durum.get()
        for m in self.secili_makineler:
            self.makine_durumlari[m] = durum
            self.label_refs[m].config(bg=self.RENKLER[durum], fg="black")
        self.secili_makineler.clear()
        self.secili_makine_sayisi_var.set("Seçili Makine: 0")
        self.update_acik_makine_sayisi()

    def create_personel_panel(self):
        self.personel_panel = ttk.LabelFrame(self.root, text="Seçilen Vardiyanın Personel Listesi")
        self.personel_panel.pack(pady=10, padx=10, fill="x")
        self.personel_listbox = tk.Listbox(self.personel_panel, selectmode="multiple", height=20, width=40, exportselection=False)
        self.personel_listbox.pack(side="left", padx=10, pady=5)
        durum_frame = ttk.Frame(self.personel_panel)
        durum_frame.pack(side="left", padx=15)
        ttk.Label(durum_frame, text="Seçili Personel Durumu:").pack(anchor="w")
        self.op_durum = tk.StringVar(value="İzinli")
        ttk.Combobox(durum_frame, textvariable=self.op_durum, values=["İzinli", "Raporlu", "İşe gelmedi","Rezerve","Kantar","Kesim","Sarım"], state="readonly").pack()
        ttk.Button(durum_frame, text="Durumu Ata", command=self.apply_operator_status).pack(pady=5)

    def create_harici_panel(self):
        harici_frame = ttk.LabelFrame(self.root, text="Anlık Eklenecek Personeller (Vardiya Dışı)")
        harici_frame.place(relx=0.42, rely=0.70, anchor="n")
        self.harici_listbox = tk.Listbox(harici_frame, selectmode="multiple", height=8, width=28, exportselection=False)
        self.harici_listbox.pack(side="left", padx=10, pady=5)
        for isim in HARICI_PERSONELLER:
            self.harici_listbox.insert(tk.END, isim)
        ttk.Button(harici_frame, text="Vardiyaya Ekle", command=self.harici_personel_ekle).pack(side="left", padx=12)

    def create_sag_alt_panel(self):
        sag_alt = ttk.Frame(self.root)
        sag_alt.place(relx=0.8, rely=0.85, anchor="se")
        ttk.Label(sag_alt, textvariable=self.secili_makine_sayisi_var, foreground="blue").grid(row=1, column=1, padx=6)
        ttk.Label(sag_alt, textvariable=self.aktif_personel_sayisi_var, foreground="green").grid(row=1, column=2, padx=6)
        ttk.Label(sag_alt, textvariable=self.acik_makine_sayisi_var, foreground="red").grid(row=1, column=3, padx=6)
        ttk.Label(sag_alt, text="Üst İşletme Personel Sayısı:").grid(row=2, column=1, sticky="e")
        ttk.Entry(sag_alt, textvariable=self.ust_personel_sayisi, width=6).grid(row=2, column=2, sticky="w")
        ttk.Button(sag_alt, text="Üst İşletme Güncelle", command=self.ust_personel_guncelle).grid(row=2, column=3, padx=5)
        ttk.Label(sag_alt, text="Alt İşletme Personel Sayısı:").grid(row=3, column=1, sticky="e")
        ttk.Entry(sag_alt, textvariable=self.alt_personel_sayisi, width=6).grid(row=3, column=2, sticky="w")
        ttk.Button(sag_alt, text="Alt İşletme Güncelle", command=self.alt_personel_guncelle).grid(row=3, column=3, padx=5)
        ttk.Label(sag_alt, text="İlerleme:").grid(row=4, column=1, sticky="e", pady=(8,0))
        self.progress_bar = ttk.Progressbar(
            sag_alt, orient="horizontal", length=250,
            mode="determinate", maximum=100, variable=self.progress_var
        )
        self.progress_bar.grid(row=4, column=2, columnspan=2, sticky="w", pady=(8,0))
        ttk.Label(sag_alt, textvariable=self.progress_text_var).grid(row=5, column=2, sticky="w")

        # --- İlerleme çubuğu yardımcıları (thread-safe) ---
    def _progress_reset(self):
        def _do():
            self.progress_var.set(0.0)
            self.progress_text_var.set("%0")
        self.root.after(0, _do)

    def _progress_update(self, percent: float, text: str = None):
        # percent 0..100 arası, güvenli kırp
        p = max(0.0, min(100.0, float(percent)))
        def _do():
            self.progress_var.set(p)
            if text is not None:
                self.progress_text_var.set(f"%{int(round(p))}  {text}")
            else:
                self.progress_text_var.set(f"%{int(round(p))}")
        self.root.after(0, _do)
    

    def ust_personel_guncelle(self):
        try:
            val = int(self.ust_personel_sayisi.get())
            messagebox.showinfo("Güncellendi", f"Üst İşletme için {val} kişi olarak güncellendi.")
        except Exception:
            messagebox.showerror("Hata", "Lütfen geçerli bir sayı girin!")

    def alt_personel_guncelle(self):
        try:
            val = int(self.alt_personel_sayisi.get())
            messagebox.showinfo("Güncellendi", f"Alt İşletme için {val} kişi olarak güncellendi.")
        except Exception:
            messagebox.showerror("Hata", "Lütfen geçerli bir sayı girin!")

    def harici_personel_ekle(self):
        secimler = self.harici_listbox.curselection()
        atanmis = set()
        vardiya = self.vardiya_var.get()
        if vardiya in self.atandi_dict:
            atanmis.update(self.atandi_dict[vardiya])
        if vardiya in self.atanmis_personeller:
            atanmis.update(self.atanmis_personeller[vardiya])

        mevcut = [normalize_name(self.personel_listbox.get(j)) for j in range(self.personel_listbox.size())]

        for i in secimler:
           isim = self.harici_listbox.get(i)
           isim_norm = normalize_name(isim)
           if isim not in self.harici_eklenenler and isim_norm not in mevcut and isim_norm not in atanmis:
             self.personel_listbox.insert(tk.END, isim)
             self.personel_durumlari[isim_norm] = "Aktif"
             self.harici_eklenenler.add(isim)
        self.update_aktif_sayisi()

    def show_personel_listesi(self):
        vardiya = self.vardiya_var.get()
        atanmis = set()
        if vardiya in self.atandi_dict:
         atanmis.update(self.atandi_dict[vardiya])
        if vardiya in self.atanmis_personeller:
         atanmis.update(self.atanmis_personeller[vardiya])

        personeller = sorted(
            [isim for isim in VARDIYA_LISTELERI[vardiya] if isim not in self.harici_eklenenler] +
            list(self.harici_eklenenler),
            key=lambda x: x.casefold()
        )
        self.personel_listbox.delete(0, tk.END)
        for isim in personeller:
            norm_isim = normalize_name(isim)
            if norm_isim not in self.personel_durumlari:
                self.personel_durumlari[norm_isim] = "Aktif"
            if norm_isim not in atanmis and self.personel_durumlari.get(norm_isim, "Aktif") == "Aktif":
                self.personel_listbox.insert(tk.END, isim)
        self.update_aktif_sayisi()

    def apply_operator_status(self):
        secili_durum = self.op_durum.get()
        secimler = list(self.personel_listbox.curselection())
        if not secimler:
            messagebox.showwarning("Seçim Yok", "Lütfen personel seçin.")
            return

    # Listbox silme için endeksten kişiye git, sona doğru git ki index sapması olmasın
        for i in sorted(secimler, reverse=True):
            isim = self.personel_listbox.get(i)
            norm_isim = normalize_name(isim)
            self.personel_durumlari[norm_isim] = secili_durum
            if secili_durum != "Aktif":
                self.personel_listbox.delete(i)  # Listbox'tan çıkar
            else:
            # Aktif olursa rengini sıfırla
                self.personel_listbox.itemconfig(i, {'fg': self.durum_color(secili_durum)})
        self.update_aktif_sayisi()


    def update_aktif_sayisi(self):
        vardiya = self.vardiya_var.get()
        aktif = 0
        personeller = VARDIYA_LISTELERI[vardiya] + list(self.harici_eklenenler)
        atanmis = set()
        if vardiya in self.atandi_dict:
            atanmis.update(self.atandi_dict[vardiya])
        if vardiya in self.atanmis_personeller:
            atanmis.update(self.atanmis_personeller[vardiya])
        for isim in personeller:
            norm_isim = normalize_name(isim)
            if norm_isim not in atanmis and self.personel_durumlari.get(norm_isim, "Aktif") == "Aktif":
                aktif += 1
        self.aktif_personel_sayisi_var.set(f"Aktif Personel: {aktif}")

    def durum_color(self, durum):
        if durum == "İzinli":
            return "blue"
        if durum == "Raporlu":
            return "purple"
        if durum == "İşe gelmedi":
            return "red"
        if durum == "Rezerve":
            return "green"
        if durum == "Kantar":
            return "yellow"
        if durum == "Kesim":
            return "lightcoral"
        if durum == "Sarım":
            return "deeppink"
        
        
        return "black"
    def vardiya_olustur_tarama_tabanli(self):
        threading.Thread(target=self._vardiya_worker).start()

    def _vardiya_worker(self):
        try:
            baslangic_zamani = time.time()
            print(f"⏱️ Vardiya worker BAŞLADI: {time.strftime('%H:%M:%S')}")
            print("➡️ Vardiya worker başladı")   # <<< LOG EKLE
            self._progress_reset()

            acik_makineler = [int(m) for m, d in self.makine_durumlari.items() if d == "Açık" and m.isdigit()]
            if len(acik_makineler) == 0:
                self.root.after(0, lambda: messagebox.showerror("Makine Yok", "Açık makine yok!"))
                return
            from math import ceil

            M = len(acik_makineler)

            if self.isletme_tipi.get() == "Üst İşletme":
                # repeat_count: 178 makinede ~4, 113 makinede ~8 civarında ölçeklenir
                repeat_count = ceil(4 + 0.02 * (113 - M))
                repeat_count = max(5, min(7, repeat_count))   # güvenli sınırlar

                # steps: 178 makinede ~50k, 113 makinede ~90k civarında ölçeklenir
                steps = int(50000 + 180 * (113 - M))
                steps = max(50000, min(70000, steps))         # güvenli sınırlar
            else:
                repeat_count = 4
                steps = 60000

            print(f"[PARAM] isletme={self.isletme_tipi.get()} M={M} repeat_count={repeat_count} steps={steps}")
            total_steps_overall = max(1, repeat_count * steps)
            def _trial_step_progress_cb(trial_index_zero_based: int, step: int):
                done = (trial_index_zero_based * steps) + min(step, steps)
                percent = (done / total_steps_overall) * 100.0
                self._progress_update(
                    percent,
                    text=f"Deneme {trial_index_zero_based+1}/{repeat_count} – Adım {step}/{steps}"
                )    


            vardiya = self.vardiya_var.get()

            # Daha önce atanmış (normalize) isimleri birleştir
            atanmis = set()
            if vardiya in self.atandi_dict:
                atanmis |= set(self.atandi_dict[vardiya])
            if vardiya in self.atanmis_personeller:
                atanmis |= set(self.atanmis_personeller[vardiya])

            # Listbox'ta görünen isimler (Aktif filtreli)
            gorunen_aktifler = [self.personel_listbox.get(i) for i in range(self.personel_listbox.size())]

            aktif_personeller_raw = []
            for isim in gorunen_aktifler:
                norm = normalize_name(isim)
                if self.personel_durumlari.get(norm, "Aktif") == "Aktif" and norm not in atanmis:
                    aktif_personeller_raw.append((isim, norm))

            # Personel sayısını kutudan al
            ps_str = self.ust_personel_sayisi.get() if self.isletme_tipi.get() == "Üst İşletme" else self.alt_personel_sayisi.get()
            try:
                psay = int(ps_str) if ps_str.strip() else len(aktif_personeller_raw)
            except Exception:
                self.root.after(0, lambda: messagebox.showerror("Hatalı Giriş", "Personel sayısı kutusu yanlış girildi!"))
                return

            if psay < 1 or psay > len(aktif_personeller_raw):
                self.root.after(0, lambda: messagebox.showerror("Personel Yok", f"Seçilen personel sayısı {psay} uygun değil!\nAktif kişi: {len(aktif_personeller_raw)}"))
                return

            personel_sayisi_algoritma = psay

            

            # --- Koordinatlar: grid'den al
            grid_yapisi = self.grid_yapisi_ust if self.isletme_tipi.get() == "Üst İşletme" else self.grid_yapisi_alt
            konumlar = {}
            for r, row in enumerate(grid_yapisi):
                for c, m in enumerate(row):
                    if m.strip() and m.isdigit() and int(m) in acik_makineler:
                        konumlar[int(m)] = (r, c)
            # Hayalet makineleri sadece konum sözlüğüne dahil et (acik_makineler'e ASLA ekleme)
            ghosts = HAYALET_MAKINELER.get(self.isletme_tipi.get(), {})
            konumlar.update(ghosts)
            if ghosts:
                print(f"[HAYALET] {self.isletme_tipi.get()} için eklendi -> {ghosts}")            

            # Çoklu iterasyon, en iyi çözümü seç
            
            best_total_score = None
            best_default_count = None
            best_result_lines = None
            best_total_time = None
            all_run_times = []
            for trial in range(repeat_count):
                print(f"🟡 Trial {trial+1}/{repeat_count} başladı")
                t0 = time.time()
                print(f"   ⏳ Trial {trial+1}/{repeat_count} başladı ({time.strftime('%H:%M:%S')})")
                try:
                    atama_sonuclari, total_score, default_count = self.makine_grup_ve_personel_atama(
                        acik_makineler,
                        aktif_personeller_raw,
                        konumlar,
                        personel_sayisi_algoritma,
                        steps=steps,
                        return_stats=True,
                        progress_cb=lambda step: _trial_step_progress_cb(trial, step)
                    )
                except Exception as e:
                    import traceback
                    print(f"❌ Atama iterasyonu {trial+1}/{repeat_count} sırasında hata:", e)
                    traceback.print_exc()
                    with open("hata_log.txt", "a", encoding="utf-8") as f:
                        f.write(f"Iterasyon {trial+1}/{repeat_count} hata:\n")
                        traceback.print_exc(file=f)
                    self.root.after(0, lambda e=e: messagebox.showerror("Hata", f"Atama sırasında hata oluştu:\n{str(e)}"))    
                    return
                print(f"🔴 Trial {trial+1}/{repeat_count} hata ile bitti")

                t1 = time.time()
                sure = t1 - t0
                all_run_times.append(sure)
                print(f"   ✅ Trial {trial+1}/{repeat_count} bitti, süre={sure:.2f} sn ({sure/60:.2f} dk)")
                if (best_total_score is None) or (default_count < best_default_count) or (default_count == best_default_count and total_score < best_total_score):
                    best_total_score = total_score
                    best_result_lines = atama_sonuclari
                    best_default_count = default_count
                    best_total_time = sure

            self.atama_sonuclari = best_result_lines
            print("✅ Vardiya worker başarıyla tamamlandı")   # <<< LOG EKLE
            print(f"🟢 Trial {trial+1}/{repeat_count} tamamlandı, skor={total_score}")

            # GUI güncellemesi ana thread'te
            def gui_update():
                for op, grup_label, _, _, _, _ in best_result_lines:
                    for m in grup_label.split(", "):
                        mnum = m.replace("Ç", "")
                        lbl = self.label_refs.get(str(mnum))
                        if lbl:
                            parcalar = op.strip().split()
                            if len(parcalar) >= 2:
                                kisa = f"{parcalar[0]} {parcalar[1][0]}."
                            else:
                                kisa = parcalar[0]
                            lbl.config(text=f"{m}\n{kisa}", bg="white", fg="black", borderwidth=3)
                messagebox.showinfo(
                    "Vardiya Ataması Tamamlandı",
                    f"{len(best_result_lines)} personele makine atandı.\n"
                    f"En iyi toplam skor: {best_total_score}\n"
                    f"Default atama: {best_default_count}\n"
                    f"Atama süresi: {best_total_time:.2f} sn\n"
                    f"Ortalama süre: {np.mean(all_run_times) if all_run_times else 0:.2f} sn"
                )

                vardiya = self.vardiya_var.get()
                if vardiya not in self.atanmis_personeller:
                    self.atanmis_personeller[vardiya] = set()
                for op, *_ in best_result_lines:
                    norm_isim = normalize_name(op)
                    self.atanmis_personeller[vardiya].add(norm_isim)

                self.personel_listbox.delete(0, tk.END)
                self.aktif_personel_sayisi_var.set("Aktif Personel: 0")

            self.root.after(0, gui_update)
            print("✅ _vardiya_worker tamamlandı")  # DEBUG
            self._progress_update(100.0, text="Tamamlandı")
            bitis_zamani = time.time()
            sure = (bitis_zamani - baslangic_zamani) / 60  # dakika cinsinden
            print(f"⏱️ Vardiya worker BİTTİ: {time.strftime('%H:%M:%S')}  |  Süre: {sure:.2f} dk")
        except Exception as e:
            import traceback
            traceback.print_exc()
            with open("hata_log.txt", "a", encoding="utf-8") as f:
                traceback.print_exc(file=f)
            self.root.after(0, lambda: messagebox.showerror("Hata", str(e)))    
     

        
       
    def makine_grup_ve_personel_atama(self, acik_makineler, aktif_personeller_raw, konumlar, personel_sayisi_algoritma,steps, return_stats=False,progress_cb=None):
        import random
        from math import sqrt
        from sklearn.cluster import KMeans
       

        def makine_tipi(makine_no):
            return "ÇİFT PLAKA" if int(makine_no) in [
                115,116,119,120,130,135,136,137,138,141,142,143,144,147,150,153,154,155,161,162,164,165,166,167,168,170,171,172,
                177,178,184,195,196,197,198,199,200,201,205,206,207,211,212,213,217,218,219,223,224,225,
                229,230,231,235,236,237,241,242,243,247,248,249,253,254,255,259,260,261,265,266,267,271,272,
                273,274,277,278,279,280,281,283,284,285,287,289,290,293,294
            ] else "TEK PLAKA"

        def makine_grup_boylari(toplam_makine, toplam_personel):
            tam = toplam_makine // toplam_personel
            ekstra = toplam_makine % toplam_personel
            return [tam + 1] * ekstra + [tam] * (toplam_personel - ekstra)

        def dogru_grup_bol(makine_listesi, grup_boylari):
            makine_listesi = list(makine_listesi)
            gruplar = []
            i = 0
            for boy in grup_boylari:
                gruplar.append(makine_listesi[i:i + boy])
                i += boy
            return gruplar
          
        
        def rc(m):  # row, col
            return konumlar[m]
        

        def grup_mesafe(grup, konumlar):
           coords = [konumlar[m] for m in grup]
           toplam = 0
           for i in range(len(coords)):
                for j in range(i + 1, len(coords)):
                    dx = coords[i][0] - coords[j][0]
                    dy = coords[i][1] - coords[j][1]
                    toplam += sqrt(dx ** 2 + dy ** 2)
           return toplam
        
        def kmeans_regroup(acik_makineler, konumlar, grup_boylari):
    # 1) Gerçek makinelerin koordinatları
            coords_real = np.array([konumlar[m] for m in acik_makineler], dtype=float)
            k = len(grup_boylari)

            # 2) Hayalet koordinatları (varsa) sıraya ekle
            #    SİPARİŞ: Hayaletlerin label'larını kullanmayacağız; sadece merkezlere etki etsinler.
            hayalet_ids = list(HAYALET_MAKINELER.get(self.isletme_tipi.get(), {}).keys())
            ghost_coords = [konumlar[g] for g in hayalet_ids if g in konumlar]
            if ghost_coords:
                coords_aug = np.vstack([coords_real, np.array(ghost_coords, dtype=float)])
            else:
                coords_aug = coords_real

            # 3) KMeans'i augmented (gerçek + hayalet) set üzerinde eğit
            kmeans = KMeans(n_clusters=k, n_init=7, algorithm="elkan", random_state=random.randint(0, 9999)).fit(coords_aug)

            # 4) Etiketlerin SADECE gerçek makineler kısmını al
            labels_real = kmeans.labels_[:len(acik_makineler)]

            # 5) Etiket -> makine listesi map'i oluştur
            label2machines = {i: [] for i in range(k)}
            for idx, label in enumerate(labels_real):
                label2machines[label].append(acik_makineler[idx])

            # 6) Etiket sırasını sabitle birleştir, sonra dogru_grup_bol uygula
            all_machines = []
            for l in sorted(label2machines.keys()):
                random.shuffle(label2machines[l])
                all_machines += label2machines[l]

            return dogru_grup_bol(all_machines, grup_boylari)

        def multi_step_local_improvement_aggressive(gruplar, konumlar, acik_makineler, grup_boylari,
                                                    steps=20000, kmeans_every=1000, regroup_every=1000,checkpoint_every=5000, early_stop_window=3):
            baslangic = time.time()
            current = [list(g) for g in gruplar]
            best = [list(g) for g in gruplar]
            best_cost = toplam_mesafe(current, konumlar)
            last_checkpoint_best_costs = []
            early_stopped = False

            for step in range(steps):
                if step % kmeans_every == 0 and step > 0:
                    cand = kmeans_regroup(acik_makineler, konumlar, grup_boylari)
                elif step % regroup_every == 0 and step > 0:
                    cand = worst5_regroup(current, konumlar)
                else:
                    op = random.choice([worst_regroup, nearest_neighbor_swap, swap])
                    cand = op(current, konumlar)
                if step % 5000 == 0:
                    gecen = time.time() - baslangic
                    print(f"   🔄 step {step}/{steps}, best_cost={best_cost:.2f}, geçen={gecen:.2f} sn ({gecen/60:.2f} dk)")
                if progress_cb is not None and (step % 2000 == 0 or step == steps-1):
                    try:
                        progress_cb(step)
                    except Exception:
                        pass  # ilerleme güncellemesi işleyişi asla bozmasın        
                        
                if not check_group_limits(cand):
                    continue
                if not all_machines_accounted_for(cand, acik_makineler):
                    continue
                cand_cost = toplam_mesafe(cand, konumlar)
                if cand_cost < best_cost:
                    best = [list(g) for g in cand]
                    best_cost = cand_cost
                    current = best

                if step > 0 and (step % checkpoint_every == 0):
                    last_checkpoint_best_costs.append(round(best_cost, 8))  # küçük dalgalanmaları bastır
                    if len(last_checkpoint_best_costs) >= early_stop_window:
                        son = last_checkpoint_best_costs[-early_stop_window:]
                        if all(x == son[0] for x in son):
                            print(f"   ⏭️ Early stop tetiklendi: son {early_stop_window} checkpoint'te iyileşme yok "
                                  f"(best_cost={best_cost:.2f}). step={step}/{steps}")
                            early_stopped = True
                            break

            return best

        def toplam_mesafe(gruplar, konumlar):
            return sum(grup_mesafe(g, konumlar) for g in gruplar)

        def check_group_limits(gruplar, minsize=3, maxsize=4):
            return all(minsize <= len(g) <= maxsize for g in gruplar)

        def all_machines_accounted_for(gruplar, acik_makineler):
            flat = [m for g in gruplar for m in g]
            return set(flat) == set(acik_makineler)

        def swap(gruplar, konumlar=None):
            gruplar = [list(g) for g in gruplar]
            idx1, idx2 = random.sample(range(len(gruplar)), 2)
            if not gruplar[idx1] or not gruplar[idx2]: return gruplar
            i = random.randrange(len(gruplar[idx1]))
            j = random.randrange(len(gruplar[idx2]))
            gruplar[idx1][i], gruplar[idx2][j] = gruplar[idx2][j], gruplar[idx1][i]
            return gruplar

        def worst_regroup(gruplar, konumlar, window=3):
            mesafeler = [grup_mesafe(g, konumlar) for g in gruplar]
            idx = mesafeler.index(max(mesafeler))
            start = max(0, idx - window // 2)
            end = min(len(gruplar), start + window)
            birlesik = []
            boylar = []
            for i in range(start, end):
                birlesik.extend(gruplar[i])
                boylar.append(len(gruplar[i]))
            random.shuffle(birlesik)
            yeni = dogru_grup_bol(birlesik, boylar)
            yeni_gruplar = gruplar[:start] + yeni + gruplar[end:]
            return yeni_gruplar

        def worst5_regroup(gruplar, konumlar):
            mesafeler = [grup_mesafe(g, konumlar) for g in gruplar]
            idxs = sorted(range(len(mesafeler)), key=lambda i: -mesafeler[i])[:5]
            birlesik = []
            boylar = []
            for i in idxs:
                birlesik.extend(gruplar[i])
                boylar.append(len(gruplar[i]))
            random.shuffle(birlesik)
            yeni = dogru_grup_bol(birlesik, boylar)
            yeni_gruplar = [gruplar[i] if i not in idxs else yeni[idxs.index(i)] for i in range(len(gruplar))]
            return yeni_gruplar

        def nearest_neighbor_swap(gruplar, konumlar):
            mesafeler = [grup_mesafe(g, konumlar) for g in gruplar]
            idx1 = mesafeler.index(max(mesafeler))
            idx2 = mesafeler.index(min(mesafeler))
            best = gruplar
            best_mesafe = toplam_mesafe(gruplar, konumlar)
            for i in range(len(gruplar[idx1])):
                for j in range(len(gruplar[idx2])):
                    temp = [list(g) for g in gruplar]
                    temp[idx1][i], temp[idx2][j] = temp[idx2][j], temp[idx1][i]
                    if not check_group_limits(temp): continue
                    if not all_machines_accounted_for(temp, acik_makineler): continue
                    mesafe = toplam_mesafe(temp, konumlar)
                    if mesafe < best_mesafe:
                        best = temp
                        best_mesafe = mesafe
            return best
                                                    
        # Şimdi sadece random atama:
        # --- İYİ ALGORİTMA: KMeans + agresif yerel iyileştirme ---
        grup_boylari = makine_grup_boylari(len(acik_makineler), personel_sayisi_algoritma)
        ilk_gruplar = dogru_grup_bol(acik_makineler, grup_boylari)

        iyilestirilmis_gruplar = multi_step_local_improvement_aggressive(
        ilk_gruplar, konumlar, acik_makineler, grup_boylari,
        steps=steps, kmeans_every=1000, regroup_every=1000,checkpoint_every=5000, early_stop_window=3
        )

# Rapor metrikleri (çağıran kod bunları bekliyor)
        toplam_skor = toplam_mesafe(iyilestirilmis_gruplar, konumlar)
        default_count = 0

        aktif_personeller = [norm for orig, norm in aktif_personeller_raw]
        orig_lookup = {}
        for orig, norm in aktif_personeller_raw:
            orig_lookup[norm] = orig
            orig_lookup[orig] = orig
        vardiya = self.vardiya_var.get()
        personel_ciftplaka_tecrube = {
            "AYKUT VARDİYA": {"ABDULLAH VERGUL": {"ÇİFT PLAKA", "TEK PLAKA"},
                "ADEM YILMAZ": {"TEK PLAKA"},
                "AHMET KOYUN": {"ÇİFT PLAKA", "TEK PLAKA"},
                "AHMET OZVATAN": {"ÇİFT PLAKA", "TEK PLAKA"},
                "ATILLA OZCAN": {"ÇİFT PLAKA", "TEK PLAKA"},
                "BEYTULLAH TETIK": {"ÇİFT PLAKA", "TEK PLAKA"},
                "CAHFER AGIRMAN": {"TEK PLAKA"},
                "DENIZ YILDIZ": {"TEK PLAKA"},
                "EMIR VATANSEVER": {"ÇİFT PLAKA", "TEK PLAKA"},
                "EMRE YIGIT": {"ÇİFT PLAKA", "TEK PLAKA"},
                "ENDER DINC": {"ÇİFT PLAKA", "TEK PLAKA"},
                "ERAY ERDIL": {"ÇİFT PLAKA", "TEK PLAKA"},
                "ERAY OZLEM": {"ÇİFT PLAKA", "TEK PLAKA"},
                "ERKAN BINGOL": {"ÇİFT PLAKA", "TEK PLAKA"},
                "ERKAN CETIN": {"ÇİFT PLAKA", "TEK PLAKA"},
                "FIRUZE SEN": {"TEK PLAKA"},
                "GOKHAN CALICI": {"ÇİFT PLAKA", "TEK PLAKA"},
                "HALIL MURATHAN": {"ÇİFT PLAKA", "TEK PLAKA"},
                "HALIM ERGUN": {"ÇİFT PLAKA", "TEK PLAKA"},
                "HUSEYIN YILDIRIM": {"ÇİFT PLAKA", "TEK PLAKA"},
                "ILHAMI YILDIZ": {"ÇİFT PLAKA", "TEK PLAKA"},
                "ILYAS OZTURK": {"TEK PLAKA"},
                "ISMAIL ATAY": {"TEK PLAKA"},
                "ISMAIL CETINKAYA": {"TEK PLAKA"},
                "ISMAIL SIMSEK": {"TEK PLAKA"},
                "IZZETTIN ILIK": {"ÇİFT PLAKA", "TEK PLAKA"},
                "KADIR KUNDUZ": {"ÇİFT PLAKA", "TEK PLAKA"},
                "KENAN BARIS": {"ÇİFT PLAKA", "TEK PLAKA"},
                "KENAN KAYA": {"ÇİFT PLAKA", "TEK PLAKA"},
                "KUBRA DURMAZ": {"TEK PLAKA"},
                "MEHMET ALI EREN": {"ÇİFT PLAKA", "TEK PLAKA"},
                "MEHMET ESEN": {"ÇİFT PLAKA", "TEK PLAKA"},
                "MUHAMMED CAGLAR": {"TEK PLAKA"},
                "MUHAMMET TIRPAN": {"ÇİFT PLAKA", "TEK PLAKA"},
                "MURAT DIKMEN": {"ÇİFT PLAKA", "TEK PLAKA"},
                "MUSTAFA YANMAZ": {"TEK PLAKA"},
                "NACI KAYA": {"TEK PLAKA"},
                "NAIL AHLAT": {"TEK PLAKA"},
                "NURULLAH GUMUS": {"ÇİFT PLAKA", "TEK PLAKA"},
                "OZAN RAHIM SEVGI": {"ÇİFT PLAKA", "TEK PLAKA"},
                "OZCAN GOKCE": {"ÇİFT PLAKA", "TEK PLAKA"},
                "RECEP DURMUS": {"TEK PLAKA"},
                "SAFI KARAKOC": {"TEK PLAKA"},
                "SEVAL YILDIZ": {"ÇİFT PLAKA", "TEK PLAKA"},
                "SERHAN AKTAN": {"TEK PLAKA"},
                "SERHAT GUNDUK": {"ÇİFT PLAKA", "TEK PLAKA"},
                "UGUR TEMUR": {"TEK PLAKA"},
                "UFUK YAKUT": {"ÇİFT PLAKA", "TEK PLAKA"},
                "YAKUP DINC": {"ÇİFT PLAKA", "TEK PLAKA"},
                "YILMAZ DURSUN": {"ÇİFT PLAKA", "TEK PLAKA"},
                "YUSUF ISIK": {"TEK PLAKA"},
                "YUSUF TURAN": {"TEK PLAKA"},
                "ZEKERIYA SERBEST": {"TEK PLAKA"},
                "ZUBEYDE DEMIRCAN": {"TEK PLAKA"}},
            "AMİL VARDİYA": {"AHMET AKSU": {"ÇİFT PLAKA", "TEK PLAKA"},
                "AHMET OZDEMIR": {"ÇİFT PLAKA", "TEK PLAKA"},
                "ATALAY SERBEST": {"ÇİFT PLAKA", "TEK PLAKA"},
                "AYTEKIN AVCI": {"ÇİFT PLAKA", "TEK PLAKA"},
                "BARIS AYDIN": {"ÇİFT PLAKA", "TEK PLAKA"},
                "CANAN DEMIRCAN": {"TEK PLAKA"},
                "CEMAL DENIZ": {"ÇİFT PLAKA", "TEK PLAKA"},
                "CELAL ALTUNER": {"ÇİFT PLAKA", "TEK PLAKA"},
                "CEVDET BOZKURT": {"ÇİFT PLAKA", "TEK PLAKA"},
                "DAVUT MACIT": {"ÇİFT PLAKA", "TEK PLAKA"},
                "EMIRHAN ORNEK": {"TEK PLAKA"},
                "ENGIN KAYA": {"ÇİFT PLAKA", "TEK PLAKA"},
                "ERCAN DURSUN": {"ÇİFT PLAKA", "TEK PLAKA"},
                "ERCAN KARAGUZEL": {"ÇİFT PLAKA", "TEK PLAKA"},
                "ERSIN TASDEMIR": {"ÇİFT PLAKA", "TEK PLAKA"},
                "EYUP COSKUN": {"ÇİFT PLAKA", "TEK PLAKA"},
                "FARUK ULKER": {"ÇİFT PLAKA", "TEK PLAKA"},
                "FATIH BAYRAK": {"TEK PLAKA"},
                "FERHAT GULER": {"ÇİFT PLAKA", "TEK PLAKA"},
                "FURKAN BOZ": {"ÇİFT PLAKA", "TEK PLAKA"},
                "HAKAN ABBAS": {"ÇİFT PLAKA", "TEK PLAKA"},
                "HASAN AYAN": {"ÇİFT PLAKA", "TEK PLAKA"},
                "HASAN DEMIRAY": {"ÇİFT PLAKA", "TEK PLAKA"},
                "HASAN GOZTOK": {"ÇİFT PLAKA", "TEK PLAKA"},
                "IBRAHIM TASDEMIR": {"ÇİFT PLAKA", "TEK PLAKA"},
                "LOKMAN FILIZ": {"ÇİFT PLAKA", "TEK PLAKA"},
                "MAHMUT NESIMI KONESU": {"ÇİFT PLAKA", "TEK PLAKA"},
                "MAHMUT YADIKAR": {"ÇİFT PLAKA", "TEK PLAKA"},
                "MEHMET ORAL": {"ÇİFT PLAKA", "TEK PLAKA"},
                "MEHMET YILDIRIM": {"ÇİFT PLAKA", "TEK PLAKA"},
                "MEHMET YORU": {"TEK PLAKA"},
                "METIN ASLAN": {"ÇİFT PLAKA", "TEK PLAKA"},
                "MUCAHIT ALTUNER": {"ÇİFT PLAKA", "TEK PLAKA"},
                "MUHARREM KOKCE": {"ÇİFT PLAKA", "TEK PLAKA"},
                "MUSTAFA ALTINISIK": {"ÇİFT PLAKA", "TEK PLAKA"},
                "NECATI MARANGOZ": {"ÇİFT PLAKA", "TEK PLAKA"},
                "NESIH BEYAZIT": {"ÇİFT PLAKA", "TEK PLAKA"},
                "NURULLAH BAY": {"ÇİFT PLAKA", "TEK PLAKA"},
                "OGUZHAN ESEN": {"ÇİFT PLAKA", "TEK PLAKA"},
                "OMER EVNI": {"ÇİFT PLAKA", "TEK PLAKA"},
                "ONUR BALOGLU": {"ÇİFT PLAKA", "TEK PLAKA"},
                "OSMAN TOPCU": {"TEK PLAKA"},
                "RIDVAN ISKENDER": {"ÇİFT PLAKA", "TEK PLAKA"},
                "SABAN TUTU": {"ÇİFT PLAKA", "TEK PLAKA"},
                "SAMI UZUN": {"ÇİFT PLAKA", "TEK PLAKA"},
                "SATILMIS SAHIN": {"TEK PLAKA"},
                "SERKAN PARLAK": {"ÇİFT PLAKA", "TEK PLAKA"},
                "SUKRU CEKER": {"ÇİFT PLAKA", "TEK PLAKA"},
                "TANER GEZICI": {"ÇİFT PLAKA", "TEK PLAKA"},
                "VEDAT ARAZ": {"ÇİFT PLAKA", "TEK PLAKA"},
                "VEYSEL CINAR": {"TEK PLAKA"},
                "YASEMIN OZER": {"ÇİFT PLAKA", "TEK PLAKA"},
                "YASAR EREN": {"ÇİFT PLAKA", "TEK PLAKA"},
                "YUSUF AKSOY": {"TEK PLAKA"}},
            "GÜRHAN VARDİYA": {"ABUZER SARSICI": {"ÇİFT PLAKA", "TEK PLAKA"},
                "BARIS ALTUNKAYNAK": {"ÇİFT PLAKA", "TEK PLAKA"},
                "BAYRAM UYAR": {"ÇİFT PLAKA", "TEK PLAKA"},
                "BURAK BAS": {"ÇİFT PLAKA", "TEK PLAKA"},
                "BURAK COBAN": {"ÇİFT PLAKA", "TEK PLAKA"},
                "CAN SEN": {"ÇİFT PLAKA", "TEK PLAKA"},
                "CELAL BOLLUK": {"ÇİFT PLAKA", "TEK PLAKA"},
                "CIHAT KACAR": {"ÇİFT PLAKA", "TEK PLAKA"},
                "EKREM CELIK": {"TEK PLAKA"},
                "EMIN OK": {"ÇİFT PLAKA", "TEK PLAKA"},
                "EMIRAY SAVURAN": {"ÇİFT PLAKA", "TEK PLAKA"},
                "EMRULLAH ZEYBEL": {"ÇİFT PLAKA", "TEK PLAKA"},
                "ENES AKSU": {"ÇİFT PLAKA", "TEK PLAKA"},
                "ENES ALIM": {"ÇİFT PLAKA", "TEK PLAKA"},
                "ERCAN AVCI": {"ÇİFT PLAKA", "TEK PLAKA"},
                "EROL SALCI": {"TEK PLAKA"},
                "FARUK ATALAY": {"ÇİFT PLAKA", "TEK PLAKA"},
                "FATIH ERMIS": {"ÇİFT PLAKA", "TEK PLAKA"},
                "FATIH YILMAZ": {"ÇİFT PLAKA", "TEK PLAKA"},
                "GURSEL TUKEL": {"ÇİFT PLAKA", "TEK PLAKA"},
                "GUVEN SOYER": {"ÇİFT PLAKA", "TEK PLAKA"},
                "HAMZA SEYMEN": {"ÇİFT PLAKA", "TEK PLAKA"},
                "HUSEYIN BALCI": {"ÇİFT PLAKA", "TEK PLAKA"},
                "HUSEYIN COBAN": {"TEK PLAKA"},
                "IBRAHIM EMRE TURAN": {"ÇİFT PLAKA", "TEK PLAKA"},
                "IBRAHIM YILANCI": {"ÇİFT PLAKA", "TEK PLAKA"},
                "IDRIS ALTUNER": {"ÇİFT PLAKA", "TEK PLAKA"},
                "MUHAMMET GENC": {"TEK PLAKA"},
                "MUHAMMED KALABAS": {"ÇİFT PLAKA", "TEK PLAKA"},
                "MURAT DURAK": {"ÇİFT PLAKA", "TEK PLAKA"},
                "MURAT OZTURK": {"ÇİFT PLAKA", "TEK PLAKA"},
                "MURAT UYANIK": {"ÇİFT PLAKA", "TEK PLAKA"},
                "MURAT YAVUZ": {"TEK PLAKA"},
                "MUSTAFA BALKAN": {"ÇİFT PLAKA", "TEK PLAKA"},
                "MUSTAFA INCI": {"ÇİFT PLAKA", "TEK PLAKA"},
                "MUSTAFA SAHIN": {"ÇİFT PLAKA", "TEK PLAKA"},
                "NURETTIN INAN": {"ÇİFT PLAKA", "TEK PLAKA"},
                "OGUZ KAAN KOS": {"ÇİFT PLAKA", "TEK PLAKA"},
                "OLCAY KARA": {"ÇİFT PLAKA", "TEK PLAKA"},
                "ONURCAN YILMAZ": {"ÇİFT PLAKA", "TEK PLAKA"},
                "ORHAN CAKMAK": {"TEK PLAKA"},
                "OYA DEMIRCAN": {"TEK PLAKA"},
                "RESAT BAYRAM": {"TEK PLAKA"},
                "SELIM AGIRMAN": {"TEK PLAKA"},
                "SEYMA NUR YILDIRIM": {"TEK PLAKA"},
                "SERHAT YILMAZ": {"ÇİFT PLAKA", "TEK PLAKA"},
                "TANER PALABIYIK": {"ÇİFT PLAKA", "TEK PLAKA"},
                "UFUK OZTURK": {"ÇİFT PLAKA", "TEK PLAKA"},
                "YAFES CIFTCI": {"ÇİFT PLAKA", "TEK PLAKA"},
                "YASIN DEMIRCI": {"ÇİFT PLAKA", "TEK PLAKA"},
                "YENER ONDER": {"ÇİFT PLAKA", "TEK PLAKA"},
                "YUNUS EMRE BAYIR": {"ÇİFT PLAKA", "TEK PLAKA"},
                "ZULKUF AKTAN": {"TEK PLAKA"}
            }
        } # Kriteri tamamen kaldırmak için boş bırakıyoruz, ama istersen eski sözlüğünü koyabilirsin.
        personel_ciftplaka_tecrube = get_normalized_tecrube_dict(personel_ciftplaka_tecrube)
        random_personeller = aktif_personeller.copy()
        random.shuffle(random_personeller)
        result_lines = []
        atanan_personeller = set()

        for grup in iyilestirilmis_gruplar:
            grup_makine_tipleri = set(makine_tipi(m) for m in grup)
            uygun_personeller = []
            for p in random_personeller:
                if p in atanan_personeller:
                    continue
                tecrube = personel_ciftplaka_tecrube.get(vardiya, {}).get(p, {"TEK PLAKA"})
                if grup_makine_tipleri.issubset(tecrube):
                    uygun_personeller.append(p)
            if not uygun_personeller:
                for p in random_personeller:
                    if p not in atanan_personeller:
                        uygun_personeller.append(p)
            secilen_p = random.choice(uygun_personeller)
            atanan_personeller.add(secilen_p)
            kisi_orig = orig_lookup[secilen_p]
            grup_label = ", ".join(str(m) for m in sorted(grup))
            result_lines.append((kisi_orig, grup_label, len(grup), "-", "-", "RANDOM"))
        
            

        if return_stats:
            return result_lines, toplam_skor, 0
        else:
            return result_lines

    def vardiya_raporu_ac(self):
        if not self.atama_sonuclari:
            messagebox.showwarning("Rapor Yok", "Henüz yapılmış bir vardiya ataması bulunamadı.")
            return
        rapor_pencere = tk.Toplevel(self.root)
        rapor_pencere.title("Vardiya Raporu")
        text_area = tk.Text(rapor_pencere, wrap="word", height=35, width=120)
        text_area.pack(padx=10, pady=10)
        text_area.insert(tk.END, f"{'Personel':<28} {'Makineler':<40} {'Makine sayısı':<12} {'Skor':<8} {'Ag. Verim':<10} {'Tip':<10}\n")
        text_area.insert(tk.END, "-"*110 + "\n")
        for op, grup_label, grup_len, skor, ag_verim_val, atama_tipi in sorted(
            self.atama_sonuclari, 
            key=lambda x: min([int(m.strip()) for m in x[1].split(",") if m.strip().isdigit()])
        ):
            text_area.insert(
                tk.END,
                f"{op:<28} {grup_label:<40} {grup_len:<12} {skor:<8} {str(ag_verim_val):<10} {atama_tipi:<10}\n"    
            )
        text_area.insert(tk.END, "\n" + "="*45 + "\n")
        text_area.insert(tk.END, "Vardiya Dışı (İzinli/Raporlu/İzinsiz işe gelmeyen/Rezerveci/Kantar/Kesim/Sarım) Personeller:\n")
    # Nedenleri ile birlikte yaz
        vardiya = self.vardiya_var.get()
    # İlgili vardiyanın tam personel listesine bak
        tum_personeller = [
            normalize_name(isim)
            for isim in VARDIYA_LISTELERI[vardiya] + list(self.harici_eklenenler)
        ]   
        for norm_isim in tum_personeller:
            durum = self.personel_durumlari.get(norm_isim, "Aktif")
            if durum in ("İzinli", "Raporlu", "İşe gelmedi","Rezerve","Kantar","Kesim","Sarım"):
            # Orijinal isim ile yaz
                for isim in VARDIYA_LISTELERI[vardiya] + list(self.harici_eklenenler):
                    if normalize_name(isim) == norm_isim:
                        text_area.insert(tk.END, f"- {isim} ({durum})\n")
                        break
        text_area.config(state="disabled")

    def sifirla(self):
        self.create_grid()
        self.secili_makineler.clear()
        self.secili_makine_sayisi_var.set("Seçili Makine: 0")
        self.atama_sonuclari = []
        self.atanmis_personeller.clear()
        self.atandi_dict.clear()
        self.harici_eklenenler.clear()                 # <-- BURADA
        self.personel_durumlari.clear()                # <-- BURADA
        self.personel_listbox.delete(0, tk.END)        # <-- BURADA
        self.harici_listbox.selection_clear(0, tk.END) # <-- BURADA
        self.show_personel_listesi()
if __name__ == "__main__":
    print("✅ Uygulama başlatıldı")   # <<< EKLE
    root = tk.Tk()
    app = VardiyaApp(root)
    root.mainloop()    
