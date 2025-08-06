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

RANDOM_SEED = 42
random.seed(RANDOM_SEED)
np.random.seed(RANDOM_SEED)

def normalize_name(isim):
    if not isinstance(isim, str):
        isim = str(isim)
    s = isim.strip().lower()
    s = s.replace('ı', 'i').replace('İ', 'i')
    s = unicodedata.normalize('NFKD', s).encode('ASCII', 'ignore').decode('utf-8')
    s = re.sub(r'\s+', ' ', s)
    return s.strip()

VARDIYA_LISTELERI = {
    "AYKUT VARDİYA": [
        "ABDULLAH VERGUL", "ADEM YILMAZ", "AHMET KOYUN", "AHMET OZVATAN", "ATILLA OZCAN", "BEYTULLAH TETIK",
        "CAHFER AGIRMAN", "DENIZ YILDIZ", "EMIR VATANSEVER", "EMRE YIGIT", "ENDER DINC", "ERAY ERDIL",
        "ERAY OZLEM", "ERKAN BINGOL", "ERKAN CETIN", "FIRUZE SEN", "GOKHAN CALICI", "HALIL MURATHAN",
        "HALIM ERGUN", "HUSEYIN YILDIRIM", "ILHAMI YILDIZ", "ILYAS OZTURK", "ISMAIL ATAY", "ISMAIL CETINKAYA",
        "ISMAIL SIMSEK", "IZZETTIN ILIK", "KADIR KUNDUZ", "KENAN BARIS", "KENAN KAYA", "KUBRA DURMAZ",
        "MEHMET ALI EREN", "MEHMET ESEN", "MUHAMMED CAGLAR", "MUHAMMET TIRPAN", "MURAT DIKMEN",
        "MUSTAFA YANMAZ", "NACI KAYA", "NAIL AHLAT", "NURULLAH GUMUS", "OZAN RAHIM SEVGI", "OZCAN GOKCE",
        "RECEP DURMUS", "SAFI KARAKOC", "SEVAL YILDIZ", "SERHAN AKTAN", "SERHAT GUNDUK", "UGUR TEMUR",
        "UFUK YAKUT", "YAKUP DINC", "YILMAZ DURSUN", "YUSUF ISIK", "YUSUF TURAN", "ZEKERIYA SERBEST",
        "ZUBEYDE DEMIRCAN"
    ],
    "AMİL VARDİYA": [
        "AHMET AKSU", "AHMET OZDEMIR", "ATALAY SERBEST", "AYTEKIN AVCI", "BARIS AYDIN", "CANAN DEMIRCAN",
        "CEMAL DENIZ", "CELAL ALTUNER", "CEVDET BOZKURT", "DAVUT MACIT", "EMIRHAN ORNEK", "ENGIN KAYA",
        "ERCAN DURSUN", "ERCAN KARAGUZEL", "ERSIN TASDEMIR", "EYUP COSKUN", "FARUK ULKER", "FATIH BAYRAK",
        "FERHAT GULER", "FURKAN BOZ", "HAKAN ABBAS", "HASAN AYAN", "HASAN DEMIRAY", "HASAN GOZTOK",
        "IBRAHIM TASDEMIR", "LOKMAN FILIZ", "MAHMUT NESIMI KONESU", "MAHMUT YADIKAR", "MEHMET ORAL",
        "MEHMET YILDIRIM", "MEHMET YORU", "METIN ASLAN", "MUCAHIT ALTUNER", "MUHARREM KOKCE", "MURAT VURAL",
        "MUSTAFA ALTINISIK", "NECATI MARANGOZ", "NESIH BEYAZIT", "NURULLAH BAY", "OGUZHAN ESEN", "OMER EVNI",
        "ONUR BALOGLU", "OSMAN TOPCU", "RIDVAN ISKENDER", "SABAN TUTU", "SAMI UZUN", "SATILMIS SAHIN",
        "SERKAN PARLAK", "SUKRU CEKER", "TANER GEZICI", "VEDAT ARAZ", "VEYSEL CINAR", "YASEMIN OZER",
        "YASAR EREN", "YUSUF AKSOY"
    ],
    "GÜRHAN VARDİYA": [
         "ABUZER SARSICI",  "BARIS ALTUNKAYNAK", "BAYRAM UYAR", "BURAK BAS",
        "BURAK COBAN", "CAN SEN", "CELAL BOLLUK", "CIHAT KACAR", "EKREM CELIK", "EMIN OK", "EMIRAY SAVURAN",
        "EMRULLAH ZEYBEL", "ENES AKSU", "ENES ALIM", "ERCAN AVCI", "EROL SALCI", "FARUK ATALAY", "FATIH ERMIS",
        "FATIH YILMAZ", "GURSEL TUKEL", "GUVEN SOYER", "HAMZA SEYMEN", "HUSEYIN BALCI", "HUSEYIN COBAN",
         "IBRAHIM EMRE TURAN", "IBRAHIM YILANCI", "IDRIS ALTUNER", 
        "MUHAMMET GENC", "MUHAMMED KALABAS", "MURAT DURAK", "MURAT OZTURK",
        "MURAT UYANIK", "MURAT YAVUZ", "MUSTAFA BALKAN", "MUSTAFA INCI", "MUSTAFA SAHIN", "NURETTIN INAN",
        "OGUZ KAAN KOS", "OLCAY KARA", "ONURCAN YILMAZ", "ORHAN CAKMAK", "OYA DEMIRCAN", "RESAT BAYRAM",
        "SELIM AGIRMAN", "SEYMA NUR YILDIRIM", "SERHAT YILMAZ", "TANER PALABIYIK", "UFUK OZTURK",
        "YAFES CIFTCI", "YASIN DEMIRCI", "YENER ONDER", "YUNUS EMRE BAYIR", "ZULKUF AKTAN"
    ]
}

HARICI_PERSONELLER = [
    "ERCAN KAHRAMAN", "TURGUT OZTURK", "BULENT AKGUL", "EMRAN DOGAN", "NIMET GULMUS"
]

EXCEL_DOSYA_YOLU = "personel_makine_veri_sirali_NEW.xlsx"
VERIM_DF = pd.read_excel(r"C:\Users\Bartu\Desktop\verientegrasyonudenemesi/personel_makine_veri_sirali_NEW.xlsx")
VERIM_DF["Personel_Norm"] = VERIM_DF["Personel"].apply(normalize_name)
VERIM_DF["Makine_No"] = VERIM_DF["Makine"].astype(int)

class VardiyaApp:
    RENKLER = {
        "Açık": "lightgreen",
        "Kapalı": "deeppink",
        "Bakım": "yellow",
        "Arıza": "lightcoral",
        "Sipariş Yok": "lightskyblue",
        "Kalite Kontrol": "mediumorchid"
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
        self.personel_durumlari = {}
        self.aktif_personel_sayisi_var = tk.StringVar(value="Aktif Personel: 0")
        self.atama_sonuclari = []
        self.ust_personel_sayisi = tk.StringVar()
        self.alt_personel_sayisi = tk.StringVar()
        self.harici_eklenenler = set()
        self.verim_df = VERIM_DF.copy()

       
        self.create_top_controls()
        self.create_grid_canvas()     # BUNU EKLE
        self.create_legend()
        self.create_personel_panel()
        self.create_harici_panel()
        self.create_sag_alt_panel()
        self.root.after(200, self.create_grid)   # Grid'i geç çağırıyoruz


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

    def create_personel_panel(self):
        self.personel_panel = ttk.LabelFrame(self.root, text="Seçilen Vardiyanın Personel Listesi")
        self.personel_panel.pack(pady=10, padx=10, fill="x")
        self.personel_listbox = tk.Listbox(self.personel_panel, selectmode="multiple", height=20, width=40, exportselection=False)
        self.personel_listbox.pack(side="left", padx=10, pady=5)
        durum_frame = ttk.Frame(self.personel_panel)
        durum_frame.pack(side="left", padx=15)
        ttk.Label(durum_frame, text="Seçili Personel Durumu:").pack(anchor="w")
        self.op_durum = tk.StringVar(value="İzinli")
        ttk.Combobox(durum_frame, textvariable=self.op_durum, values=["İzinli", "Raporlu", "İşe gelmedi"], state="readonly").pack()
        ttk.Button(durum_frame, text="Durumu Ata", command=self.apply_operator_status).pack(pady=5)

    def create_harici_panel(self):
        harici_frame = ttk.LabelFrame(self.root, text="Anlık Eklenecek Personeller (Vardiya Dışı)")
        harici_frame.place(relx=0.45, rely=0.72, anchor="n")
        self.harici_listbox = tk.Listbox(harici_frame, selectmode="multiple", height=8, width=28, exportselection=False)
        self.harici_listbox.pack(side="left", padx=10, pady=5)
        for isim in HARICI_PERSONELLER:
            self.harici_listbox.insert(tk.END, isim)
        ttk.Button(harici_frame, text="Vardiyaya Ekle", command=self.harici_personel_ekle).pack(side="left", padx=12)

    def create_sag_alt_panel(self):
        sag_alt = ttk.Frame(self.root)
        sag_alt.place(relx=0.8, rely=0.8, anchor="se")
        ttk.Label(sag_alt, textvariable=self.secili_makine_sayisi_var, foreground="blue").grid(row=0, column=0, padx=6)
        ttk.Label(sag_alt, textvariable=self.aktif_personel_sayisi_var, foreground="green").grid(row=0, column=1, padx=6)
        ttk.Label(sag_alt, text="Üst İşletme Personel Sayısı:").grid(row=1, column=0, sticky="e")
        ttk.Entry(sag_alt, textvariable=self.ust_personel_sayisi, width=6).grid(row=1, column=1, sticky="w")
        ttk.Button(sag_alt, text="Üst İşletme Güncelle", command=self.ust_personel_guncelle).grid(row=1, column=2, padx=5)
        ttk.Label(sag_alt, text="Alt İşletme Personel Sayısı:").grid(row=2, column=0, sticky="e")
        ttk.Entry(sag_alt, textvariable=self.alt_personel_sayisi, width=6).grid(row=2, column=1, sticky="w")
        ttk.Button(sag_alt, text="Alt İşletme Güncelle", command=self.alt_personel_guncelle).grid(row=2, column=2, padx=5)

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
        for i in secimler:
            isim = self.harici_listbox.get(i)
            isim_norm = normalize_name(isim)
            mevcut = [normalize_name(self.personel_listbox.get(j)) for j in range(self.personel_listbox.size())]
            if isim_norm not in mevcut and isim_norm not in self.harici_eklenenler:
                self.personel_listbox.insert(tk.END, isim)
                self.personel_durumlari[isim_norm] = "Aktif"
                self.harici_eklenenler.add(isim_norm)
        self.update_aktif_sayisi()

    def show_personel_listesi(self):
        vardiya = self.vardiya_var.get()
        personeller = sorted(VARDIYA_LISTELERI[vardiya], key=lambda x: x.casefold())
        self.personel_listbox.delete(0, tk.END)
        self.personel_durumlari.clear()
        self.harici_eklenenler.clear()
        for isim in personeller:
            self.personel_listbox.insert(tk.END, isim)
            self.personel_durumlari[normalize_name(isim)] = "Aktif"
        self.update_aktif_sayisi()

    def apply_operator_status(self):
        secili_durum = self.op_durum.get()
        secimler = self.personel_listbox.curselection()
        if not secimler:
            messagebox.showwarning("Seçim Yok", "Lütfen personel seçin.")
            return
        for i in secimler:
            isim = self.personel_listbox.get(i)
            self.personel_durumlari[normalize_name(isim)] = secili_durum
            self.personel_listbox.itemconfig(i, {'fg': self.durum_color(secili_durum)})
        self.update_aktif_sayisi()

    def update_aktif_sayisi(self):
        aktif = sum(1 for v in self.personel_durumlari.values() if v == "Aktif")
        self.aktif_personel_sayisi_var.set(f"Aktif Personel: {aktif}")

    def durum_color(self, durum):
        if durum == "İzinli":
            return "blue"
        if durum == "Raporlu":
            return "purple"
        if durum == "İşe gelmedi":
            return "red"
        return "black"
    def vardiya_olustur_tarama_tabanli(self):
        acik_makineler = [int(m) for m, d in self.makine_durumlari.items() if d == "Açık" and m.isdigit()]
        if len(acik_makineler) == 0:
            messagebox.showerror("Makine Yok", "Açık makine yok!")
            return
        aktif_personeller_raw = [(isim, normalize_name(isim)) for isim, d in self.personel_durumlari.items() if d == "Aktif"]
        personel_sayisi_algoritma = len(aktif_personeller_raw)
        
        if self.isletme_tipi.get() == "Üst İşletme":
            ps_str = self.ust_personel_sayisi.get()
        else:
            ps_str = self.alt_personel_sayisi.get()
        try:
             psay = int(ps_str) if ps_str.strip() else len(aktif_personeller_raw)
        except Exception:
             messagebox.showerror("Hatalı Giriş", "Personel sayısı kutusu yanlış girildi!")
             return
        personel_sayisi_algoritma = psay
        if psay > len(aktif_personeller_raw) or psay < 1:
            messagebox.showerror("Personel Yok", f"Seçilen personel sayısı {psay} uygun değil!\nAktif kişi: {len(aktif_personeller_raw)}")
            return
        
        # --- Koordinatlar: grid'den al
        grid_yapisi = self.grid_yapisi_ust if self.isletme_tipi.get() == "Üst İşletme" else self.grid_yapisi_alt
        konumlar = {}
        for r, row in enumerate(grid_yapisi):
            for c, m in enumerate(row):
                if m.strip() and m.isdigit() and int(m) in acik_makineler:
                    konumlar[int(m)] = (r, c)
        # Çoklu iterasyon, en iyi çözümü seç:
        repeat_count = 5
        best_total_score = None
        best_default_count = None
        best_result_lines = None
        best_total_time = None
        all_run_times = []
        for trial in range(repeat_count):
            t0 = time.time()
            try:
                atama_sonuclari, total_score, default_count = self.makine_grup_ve_personel_atama(
                acik_makineler,
                aktif_personeller_raw,
                konumlar,
                personel_sayisi_algoritma,    
                return_stats=True
                )
            except Exception as e:
                messagebox.showerror("Hata", f"Atama sırasında hata oluştu:\n{str(e)}")
                return
            t1 = time.time()
            sure = t1 - t0
            all_run_times.append(sure)
            if (best_total_score is None) or (default_count < best_default_count) or (default_count == best_default_count and total_score < best_total_score):
                best_total_score = total_score
                best_result_lines = atama_sonuclari
                best_default_count = default_count
                best_total_time = sure
        self.atama_sonuclari = best_result_lines
        # Ekranda kişilerin kısa adları ile makineler gösterilsin:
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
    def makine_grup_ve_personel_atama(self, acik_makineler, aktif_personeller_raw, konumlar,personel_sayisi_algoritma, return_stats=False):
        aktif_personeller = [norm for orig, norm in aktif_personeller_raw]
        orig_lookup = {norm: orig for orig, norm in aktif_personeller_raw}
        # --- Dosya yolunu gerektiği gibi güncelle ---
        verim_df = pd.read_excel(r"C:\Users\Bartu\Desktop\verientegrasyonudenemesi/personel_makine_veri_sirali_NEW.xlsx")

        def parse_makine_no(row):
            numbers = [int(part) for part in str(row).split() if part.isdigit()]
            return numbers[0] if numbers else None

        verim_df["Makine_No"] = verim_df["Makine"].apply(parse_makine_no)
        verim_df["Personel_Norm"]= verim_df["Personel"].apply(normalize_name)

        verim_dict = {}
        veri_sayisi_dict = {}

        
        for idx, row in verim_df.iterrows():
            key = (row["Personel_Norm"], row["Makine_No"])
            verim_dict[key] = row["Ortalama Verim (%)"]
            veri_sayisi_dict[key] = row["Veri Sayısı"]

        def makine_tipi(makine_no):
            return "ÇİFT PLAKA" if makine_no in [
                115,116,119,120,130,135,136,137,138,141,142,143,144,147,150,153,154,155,161,162,164,165,166,167,168,170,171,172,
                177,178,184,195,196,197,198,199,200,201,205,206,207,211,212,213,217,218,219,223,224,225,
                229,230,231,235,236,237,241,242,243,247,248,249,253,254,255,259,260,261,265,266,267,271,272,
                273,274,277,278,279,280,281,283,284,285,287,289,290,293,294
            ] else "DİĞER"

        personel_ciftplaka_tecrube = {p: set() for p in aktif_personeller}
        for (personel, makine), _ in verim_dict.items():
            if personel in personel_ciftplaka_tecrube:
                personel_ciftplaka_tecrube[personel].add(makine_tipi(makine))

        
        def get_coords(m):
            return konumlar[m]

        def grup_mesafe(grup, konumlar):
            coords = [get_coords(m) for m in grup]
            toplam = 0
            for i in range(len(coords)):
                for j in range(i + 1, len(coords)):
                    dx = coords[i][0] - coords[j][0]
                    dy = coords[i][1] - coords[j][1]
                    toplam += sqrt(dx ** 2 + dy ** 2)
            return toplam

        def toplam_mesafe(gruplar, konumlar):
            return sum(grup_mesafe(g, konumlar) for g in gruplar)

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

        def check_group_limits(gruplar, minsize=3, maxsize=4):
            return all(minsize <= len(g) <= maxsize for g in gruplar)

        def all_machines_accounted_for(gruplar, acik_makineler):
            flat = [m for g in gruplar for m in g]
            return sorted(flat) == sorted(acik_makineler)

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
        def kmeans_regroup(acik_makineler, konumlar, grup_boylari):
            coords = np.array([konumlar[m] for m in acik_makineler])
            k = len(grup_boylari)
            kmeans = KMeans(n_clusters=k, n_init=20, random_state=random.randint(0, 9999)).fit(coords)
            k=k+1;
            
            label2machines = {i: [] for i in range(k)}
            for idx, label in enumerate(kmeans.labels_):
                label2machines[label].append(acik_makineler[idx])
            all_machines = []
            for l in sorted(label2machines.keys()):
                random.shuffle(label2machines[l])
                all_machines += label2machines[l]
            return dogru_grup_bol(all_machines, grup_boylari)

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

        def multi_step_local_improvement_aggressive(gruplar, konumlar, acik_makineler, grup_boylari, steps=600000, kmeans_every=400, regroup_every=200):
            current = [list(g) for g in gruplar]
            best = [list(g) for g in gruplar]
            best_cost = toplam_mesafe(current, konumlar)
            for step in range(steps):
                if step % kmeans_every == 0 and step > 0:
                    cand = kmeans_regroup(acik_makineler, konumlar, grup_boylari)
                elif step % regroup_every == 0 and step > 0:
                    cand = worst5_regroup(current, konumlar)
                else:
                    ops = [worst_regroup, nearest_neighbor_swap, swap]
                    op = random.choice(ops)
                    cand = op(current, konumlar)
                if not check_group_limits(cand): continue
                if not all_machines_accounted_for(cand, acik_makineler): continue
                cand_cost = toplam_mesafe(cand, konumlar)
                if cand_cost < best_cost:
                    best = [list(g) for g in cand]
                    best_cost = cand_cost
                    current = best
            return best

        def grup_makine_label(grup):
            return ", ".join(f"{m}{'Ç' if makine_tipi(m)=='ÇİFT PLAKA' else ''}" for m in sorted(grup))

        def ag_verim(personel, grup):
            vli_s = [
                (verim_dict.get((personel, m), None), veri_sayisi_dict.get((personel, m), 0))
                for m in grup
            ]
            vli_s = [(v, s) for v, s in vli_s if v is not None]
            if vli_s:
                w_sum = sum(v * s for v, s in vli_s)
                w_count = sum(s for _, s in vli_s)
                return round(w_sum / w_count, 2) if w_count > 0 else "-"
            else:
                return "-"
        grup_boylari = makine_grup_boylari(len(acik_makineler), personel_sayisi_algoritma)
        ilk_gruplar = dogru_grup_bol(acik_makineler, grup_boylari)
        iyilestirilmis_gruplar = multi_step_local_improvement_aggressive(
            ilk_gruplar, konumlar, acik_makineler, grup_boylari, steps=40000, kmeans_every=400, regroup_every=400)
        N_grup = len(iyilestirilmis_gruplar)
        N_per = len(aktif_personeller)
        COST = np.full((N_grup, N_per), 1e6)
        alpha, beta, gamma = 0.7, 0.25, 0.05
        for gi, grup in enumerate(iyilestirilmis_gruplar):
            full_data = [
                pi
                for pi, p in enumerate(aktif_personeller)
                if sum((p, m) in verim_dict for m in grup) == len(grup)
            ]
            if full_data:
                for pi in range(len(aktif_personeller)):
                    if pi not in full_data:
                        COST[gi, pi] = 1e6
                    continue
            three = [
                pi
                for pi, p in enumerate(aktif_personeller)
                if sum((p, m) in verim_dict for m in grup) == len(grup) - 1
            ]
            if three:
                for pi in range(len(aktif_personeller)):
                    if pi not in three:
                        COST[gi, pi] = 1e6
                    continue            
            grup_makine_tipleri = set(makine_tipi(m) for m in grup)
            for pi, personel in enumerate(aktif_personeller):
                veriler = []
                veri_sayilari = []
                for m in grup:
                    key = (personel, m)
                    v = verim_dict.get(key, None)
                    s = veri_sayisi_dict.get(key, 0)
                    veriler.append(v)
                    veri_sayilari.append(s)
                vli_s = [(v, s) for v, s in zip(veriler, veri_sayilari) if v is not None]
                if len(vli_s) >= 1:
                     w_sum = sum(v * s for v, s in vli_s)
                     w_cnt = sum(s for _, s in vli_s)
                     ort_verim = round(w_sum / w_cnt, 2) if w_cnt else 0
                else:
                    ort_verim = 65
                if ort_verim < 65:
                    continue
                veri_var_sayisi = sum(1 for v in veriler if v is not None)    
                         
                if "ÇİFT PLAKA" in grup_makine_tipleri:
                    if "ÇİFT PLAKA" not in personel_ciftplaka_tecrube[personel]:
                        continue
                if veri_var_sayisi == len(grup): oncelik = 1
                elif veri_var_sayisi == len(grup) - 1: oncelik = 2
                elif veri_var_sayisi == len(grup) - 2: oncelik = 3
                elif veri_var_sayisi >= 2: oncelik = 4
                elif veri_var_sayisi == 1: oncelik = 5
                else: continue
                sl = [s for v,s in zip(veriler, veri_sayilari) if v is not None]
                ort_veri_sayisi = sum(sl)/len(sl) if sl else 0
                mesafe = grup_mesafe(grup, konumlar)
            
                penalty = 2*(len(grup)-veri_var_sayisi)*(len(grup)-veri_var_sayisi)

                skor = alpha * mesafe  + beta * (100 - ort_verim) - (gamma * ort_veri_sayisi + penalty)
                total_skor = skor + 6*oncelik
                if total_skor >= 36:
                    COST[gi, pi] = 1e6
                else:
                    COST[gi, pi] = total_skor

        row_ind, col_ind = linear_sum_assignment(COST)
        atanan_personeller = set()
        atanan_gruplar = set()
        result_lines = []
        default_count = 0
        total_score = 0
        for gi, pi in zip(row_ind, col_ind):
            kisi_norm = aktif_personeller[pi]
            kisi_orig = orig_lookup[kisi_norm]
            grup = iyilestirilmis_gruplar[gi]
            skor = COST[gi, pi]
            ag_verim_val = ag_verim(kisi_norm, grup)
            grup_label = grup_makine_label(grup)
            if skor < 1e5:
                result_lines.append(
                    (kisi_orig, grup_label, len(grup), round(float(skor),2), ag_verim_val, "NORMAL")
                )
                atanan_personeller.add(kisi_norm)
                atanan_gruplar.add(gi)
                total_score += skor
        for gi, grup in enumerate(iyilestirilmis_gruplar):
            if gi in atanan_gruplar:
                continue
            grup_makine_tipleri = set(makine_tipi(m) for m in grup)
            uygun_personeller = [
                p for p in aktif_personeller
                if p not in atanan_personeller and
                ("ÇİFT PLAKA" not in grup_makine_tipleri or "ÇİFT PLAKA" in personel_ciftplaka_tecrube[p])
            ]
            if not uygun_personeller:
                uygun_personeller = [p for p in aktif_personeller if p not in atanan_personeller]

            def genel_skor(p):
                vli_s = []
                for m in grup:
                    key = (p, m)
                    v = verim_dict.get(key, None)
                    s = veri_sayisi_dict.get(key, 0)
                    if v is not None:
                        vli_s.append((v, s))
                if vli_s:
                    w_sum = sum(v * s for v, s in vli_s)
                    w_count = sum(s for _, s in vli_s)
                    genel_verim = w_sum / w_count if w_count > 0 else 65
                else:
                    allv = [v for (pp, _), v in verim_dict.items() if pp == p]
                    genel_verim = (sum(allv) / len(allv)) if allv else 65
                genel_veri = sum([veri_sayisi_dict.get((p, m), 0) for m in grup])
                return 0.7 * genel_verim + 0.3 * genel_veri

            best_p = max(uygun_personeller, key=genel_skor)
            kisi_orig = orig_lookup[best_p]
            ag_verim_val = ag_verim(best_p, grup)
            grup_label = grup_makine_label(grup)
            result_lines.append(
                (kisi_orig, grup_label, len(grup), 1e6, ag_verim_val, "DEFAULT")
            )
            atanan_personeller.add(best_p)
            default_count += 1
            total_score += 1e6

        if return_stats:
            return result_lines, total_score, default_count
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
        for op, grup_label, grup_len, skor, _, atama_tipi in self.atama_sonuclari:
             makine_nolar = [int(m.rstrip("Ç")) for m in grup_label.split(", ")]
             norm         = normalize_name(op)
             ag           = self.ag_verim(norm, makine_nolar)
             text_area.insert(
                tk.END,
                f"{op:<28} {grup_label:<40} {grup_len:<12} "
                f"{skor:<8} {ag:<10} {atama_tipi:<10}\n"
            )
        text_area.config(state="disabled")

    def sifirla(self):
        self.create_grid()
        self.secili_makineler.clear()
        self.secili_makine_sayisi_var.set("Seçili Makine: 0")
        self.show_personel_listesi()
        self.atama_sonuclari=[]
    def ag_verim(self, personel_norm, grup):
        """
        Her makine için (verim * veri_sayısı) toplamını,
        toplam veri_sayısına bölerek ağırlıklı ortalamayı döner.
        """
        sub = self.verim_df[
            (self.verim_df["Personel_Norm"] == personel_norm) &
            (self.verim_df["Makine_No"].isin(grup))
        ]
        w_sum = (sub["Ortalama Verim (%)"] * sub["Veri Sayısı"]).sum()
        w_cnt = sub["Veri Sayısı"].sum()
        return round(w_sum / w_cnt, 2) if w_cnt > 0 else 0    

        
if __name__ == "__main__":
    root = tk.Tk()
    app = VardiyaApp(root)
    root.mainloop()    
