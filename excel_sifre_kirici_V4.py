import zipfile
import os
import re
import shutil
import tkinter as tk
from tkinter import filedialog, messagebox
import tempfile
import webbrowser
import platform

class ExcelKorumaKaldirici:
    def __init__(self):
        pass
    
    def koruma_kaldir(self, dosya_yolu, cikti_yolu=None):
        """Excel korumasını kaldır - GELİŞTİRİLMİŞ YÖNTEM"""
        try:
            if cikti_yolu is None:
                dosya_adi = os.path.splitext(dosya_yolu)[0]
                cikti_yolu = f"{dosya_adi}_KORUMASIZ.xlsx"
            
            # Geçici klasör - güvenli versiyon
            temp_dir = tempfile.mkdtemp(prefix="excel_temp_")
            
            # Excel'i ZIP olarak aç
            with zipfile.ZipFile(dosya_yolu, 'r') as zip_ref:
                zip_ref.extractall(temp_dir)
            
            # Tüm XML dosyalarını işle
            koruma_bulundu = False
            for root, dirs, files in os.walk(temp_dir):
                for file in files:
                    if file.endswith('.xml'):
                        file_path = os.path.join(root, file)
                        
                        # Dosyayı oku
                        with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
                            content = f.read()
                        
                        # Orijinal içeriği kaydet
                        original_content = content
                        
                        # Korumayı kaldır - daha kapsamlı regex
                        patterns = [
                            r'<sheetProtection[^>]*/>',
                            r'<sheetProtection[^>]*>.*?</sheetProtection>',
                            r'<workbookProtection[^>]*/>', 
                            r'<workbookProtection[^>]*>.*?</workbookProtection>',
                            r'<fileSharing[^>]*/>',
                            r'<fileSharing[^>]*>.*?</fileSharing>'
                        ]
                        
                        for pattern in patterns:
                            content = re.sub(pattern, '', content, flags=re.DOTALL | re.IGNORECASE)
                        
                        # Eğer içerik değiştiyse kaydet
                        if content != original_content:
                            koruma_bulundu = True
                            with open(file_path, 'w', encoding='utf-8') as f:
                                f.write(content)
            
            # Yeni Excel oluştur
            with zipfile.ZipFile(cikti_yolu, 'w', zipfile.ZIP_DEFLATED) as zipf:
                for root, dirs, files in os.walk(temp_dir):
                    for file in files:
                        file_path = os.path.join(root, file)
                        arcname = os.path.relpath(file_path, temp_dir)
                        zipf.write(file_path, arcname)
            
            # Temizlik
            shutil.rmtree(temp_dir)
            
            if koruma_bulundu:
                return True, cikti_yolu
            else:
                return False, "Dosyada koruma bulunamadı"
            
        except Exception as e:
            # Hata durumunda temizlik
            if 'temp_dir' in locals() and os.path.exists(temp_dir):
                shutil.rmtree(temp_dir)
            return False, str(e)

def dosya_ac(dosya_yolu):
    """Dosyayı varsayılan uygulamayla açar"""
    try:
        if platform.system() == "Windows":
            os.startfile(dosya_yolu)
        elif platform.system() == "Darwin":  # macOS
            os.system(f'open "{dosya_yolu}"')
        else:  # Linux
            os.system(f'xdg-open "{dosya_yolu}"')
        return True
    except Exception as e:
        print(f"Dosya açma hatası: {e}")
        return False

# Modern ve Büyük Grafik Arayüz
class ModernArayuz:
    def __init__(self):
        self.kaldirici = ExcelKorumaKaldirici()
        self.son_dosya_yolu = None  # Son oluşturulan dosyanın yolu
        self.pencere = tk.Tk()
        
        # Pencere ayarları - DAHA BÜYÜK
        self.pencere.title("Excel Koruma Kaldırıcı v2.2")
        self.pencere.geometry("650x400")  # DAHA BÜYÜK BOYUT
        self.pencere.resizable(False, False)
        self.pencere.configure(bg='#2c3e50')  # DAHA KONTRASTLI ARKA PLAN
        
        # Pencereyi ekran ortasına al
        self.pencereyi_ortala()
        
        self.setup_ui()
    
    def pencereyi_ortala(self):
        """Pencereyi ekranın ortasına yerleştir"""
        self.pencere.update_idletasks()
        width = self.pencere.winfo_width()
        height = self.pencere.winfo_height()
        x = (self.pencere.winfo_screenwidth() // 2) - (width // 2)
        y = (self.pencere.winfo_screenheight() // 2) - (height // 2)
        self.pencere.geometry(f'{width}x{height}+{x}+{y}')
    
    def setup_ui(self):
        # Ana frame - DAHA BÜYÜK VE ORTALI
        main_frame = tk.Frame(self.pencere, bg='#2c3e50', padx=30, pady=30)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Başlık - DAHA BÜYÜK VE GÖRÜNÜR
        title_label = tk.Label(main_frame, 
                              text="📊 EXCEL KORUMA KALDIRICI", 
                              font=("Arial", 20, "bold"),
                              bg='#2c3e50',
                              fg='#ecf0f1')  # AÇIK RENK
        title_label.pack(pady=(0, 15))
        
        # Alt başlık - DAHA BÜYÜK
        subtitle_label = tk.Label(main_frame,
                                 text="Sayfa ve çalışma kitabı korumasını kaldırır • Şifre gerekmez",
                                 font=("Arial", 12),
                                 bg='#2c3e50',
                                 fg='#bdc3c7')  # AÇIK GRI
        subtitle_label.pack(pady=(0, 30))
        
        # Dosya seç butonu - DAHA BÜYÜK VE DAHA GÖRÜNÜR
        self.select_btn = tk.Button(main_frame, 
                                   text="🔍 EXCEL DOSYASI SEÇ", 
                                   command=self.dosya_sec,
                                   font=("Arial", 14, "bold"),
                                   bg='#e74c3c',  # CANLI KIRMIZI
                                   fg='green',
                                   width=25,
                                   height=2,
                                   cursor='hand2',
                                   relief='raised',
                                   bd=4,
                                   activebackground='#c0392b',  # HOVER RENGI
                                   activeforeground='green')
        self.select_btn.pack(pady=20)
        
        # Durum çerçevesi - DAHA BELİRGİN
        status_frame = tk.Frame(main_frame, bg='#34495e', relief='sunken', bd=2)
        status_frame.pack(fill=tk.X, pady=15, ipady=10)
        
        # Durum başlığı
        status_title = tk.Label(status_frame,
                               text="İşlem Durumu:",
                               font=("Arial", 11, "bold"),
                               bg='#34495e',
                               fg='#ecf0f1')
        status_title.pack(anchor='w', padx=10, pady=(5, 2))
        
        # Durum etiketi - TIKLANABİLİR VE DAHA BÜYÜK
        self.durum_label = tk.Label(status_frame, 
                                   text="Lütfen bir Excel dosyası seçin...",
                                   font=("Arial", 12),
                                   bg='#34495e',
                                   fg='#bdc3c7',
                                   cursor='arrow',
                                   wraplength=550,  # DAHA GENİŞ
                                   justify='left')
        self.durum_label.pack(anchor='w', padx=10, pady=(2, 5), fill=tk.X)
        
        # İlerleme çubuğu - DAHA GÖRÜNÜR
        self.progress = tk.Label(main_frame, 
                                text="",
                                font=("Arial", 11, "italic"),
                                bg='#2c3e50',
                                fg='#f1c40f')  # SARI RENK
        self.progress.pack(pady=10)
        
        # Alt bilgi çerçevesi
        footer_frame = tk.Frame(main_frame, bg='#2c3e50')
        footer_frame.pack(side=tk.BOTTOM, fill=tk.X, pady=10)
        
        # Alt bilgi
        info_label = tk.Label(footer_frame,
                             text="v2.2 • Tıklanabilir link • Otomatik açma • Daha büyük arayüz",
                             font=("Arial", 9),
                             bg='#2c3e50',
                             fg='#7f8c8d')
        info_label.pack(side=tk.LEFT)
        
        # Çıkış butonu
        exit_btn = tk.Button(footer_frame,
                            text="Çıkış",
                            command=self.pencere.quit,
                            font=("Arial", 9),
                            bg='#95a5a6',
                            fg='white',
                            width=8,
                            cursor='hand2')
        exit_btn.pack(side=tk.RIGHT)
        
        # Buton hover efektleri
        self.select_btn.bind("<Enter>", lambda e: self.select_btn.config(bg='#c0392b'))
        self.select_btn.bind("<Leave>", lambda e: self.select_btn.config(bg='#e74c3c'))
        exit_btn.bind("<Enter>", lambda e: exit_btn.config(bg='#7f8c8d'))
        exit_btn.bind("<Leave>", lambda e: exit_btn.config(bg='#95a5a6'))
    
    def durum_label_tikla(self, event):
        """Durum label'ına tıklandığında dosyayı açar"""
        if self.son_dosya_yolu and os.path.exists(self.son_dosya_yolu):
            self.progress.config(text="Dosya açılıyor...", fg='#f1c40f')
            self.pencere.update()
            
            if dosya_ac(self.son_dosya_yolu):
                self.progress.config(text="Dosya başarıyla açıldı!", fg='#2ecc71')
            else:
                self.progress.config(text="Dosya açılamadı, lütfen manuel açın", fg='#e74c3c')
                messagebox.showwarning("Uyarı", 
                                     f"Dosya otomatik olarak açılamadı:\n{self.son_dosya_yolu}\n\n"
                                     f"Dosyayı manuel olarak açabilirsiniz.")
    
    def durum_label_enter(self, event):
        """Fare label üzerine geldiğinde"""
        if self.son_dosya_yolu and os.path.exists(self.son_dosya_yolu):
            self.durum_label.config(cursor="hand2", fg='#3498db')
            # Alt çizgi efekti için fontu değiştir
            self.durum_label.config(font=("Arial", 12, "underline"))
    
    def durum_label_leave(self, event):
        """Fare label üzerinden ayrıldığında"""
        if self.son_dosya_yolu and os.path.exists(self.son_dosya_yolu):
            self.durum_label.config(cursor="arrow", fg='#2ecc71')
            # Alt çizgiyi kaldır
            self.durum_label.config(font=("Arial", 12))
    
    def dosya_sec(self):
        dosya = filedialog.askopenfilename(
            title="Excel dosyası seçin",
            filetypes=[
                ("Excel files", "*.xlsx"),
                ("Excel Macro files", "*.xlsm"), 
                ("All files", "*.*")
            ]
        )
        
        if dosya:
            self.durum_label.config(
                text=f"✓ Seçilen dosya: {os.path.basename(dosya)}", 
                fg='#f39c12'  # TURUNCU
            )
            self.progress.config(text="Dosya işleniyor, lütfen bekleyin...", fg='#f1c40f')
            
            # Önceki tıklama event'larını temizle
            self.durum_label.unbind("<Button-1>")
            self.durum_label.unbind("<Enter>")
            self.durum_label.unbind("<Leave>")
            
            self.pencere.update()
            
            # Butonu geçici olarak devre dışı bırak
            self.select_btn.config(state='disabled', bg='#7f8c8d')
            
            # İşlemi başlat
            self.pencere.after(100, lambda: self.islemi_baslat(dosya))
    
    def islemi_baslat(self, dosya):
        """İşlemi ayrı bir zaman diliminde başlat"""
        try:
            basarili, sonuc = self.kaldirici.koruma_kaldir(dosya)
            
            if basarili:
                # Dosya yolunu kaydet
                self.son_dosya_yolu = sonuc
                
                # Durum label'ını tıklanabilir yap
                dosya_adi = os.path.basename(sonuc)
                self.durum_label.config(
                    text=f"✓ İşlem tamamlandı: {dosya_adi}\n↳ Dosyayı açmak için tıklayın!",
                    fg='#2ecc71',  # YEŞİL
                    cursor='hand2'
                )
                
                # Tıklama event'larını bağla
                self.durum_label.bind("<Button-1>", self.durum_label_tikla)
                self.durum_label.bind("<Enter>", self.durum_label_enter)
                self.durum_label.bind("<Leave>", self.durum_label_leave)
                
                self.progress.config(
                    text="✓ Koruma başarıyla kaldırıldı! Üstteki dosya adına tıklayarak açabilirsiniz.", 
                    fg='#2ecc71'
                )
                
                # Başarı mesajı
                messagebox.showinfo(
                    "🎉 Başarılı!", 
                    f"Excel koruması başarıyla kaldırıldı!\n\n"
                    f"📂 Kaydedildi: {sonuc}\n\n"
                    f"Üstteki dosya adına tıklayarak hemen açabilirsiniz."
                )
                
                # Butonu yeniden aktif et ve metnini değiştir
                self.select_btn.config(
                    state='normal', 
                    bg='#27ae60',  # YEŞİL
                    text="✅ YENİ DOSYA SEÇ"
                )
                self.select_btn.bind("<Enter>", lambda e: self.select_btn.config(bg='#229954'))
                self.select_btn.bind("<Leave>", lambda e: self.select_btn.config(bg='#27ae60'))
                
            else:
                self.durum_label.config(
                    text=f"❌ İşlem başarısız: {sonuc}", 
                    fg='#e74c3c'  # KIRMIZI
                )
                self.progress.config(text="❌ Lütfen başka bir dosya deneyin", fg='#e74c3c')
                
                # Butonu tekrar aktif et
                self.select_btn.config(state='normal', bg='#e74c3c')
                
                messagebox.showerror(
                    "Hata", 
                    f"İşlem başarısız:\n{sonuc}\n\n"
                    f"Dosya zaten korumasız olabilir veya desteklenmeyen bir koruma türü kullanılıyor.\n"
                    f"Lütfen başka bir dosya deneyin."
                )
        
        except Exception as e:
            self.durum_label.config(text=f"❌ Beklenmeyen hata oluştu!", fg='#e74c3c')
            self.progress.config(text=str(e), fg='#e74c3c')
            
            # Butonu tekrar aktif et
            self.select_btn.config(state='normal', bg='#e74c3c')
            
            messagebox.showerror("Sistem Hatası", 
                               f"Beklenmeyen bir hata oluştu:\n{e}\n\n"
                               f"Lütfen programı yeniden başlatmayı deneyin.")

# Konsol için basit fonksiyon
def konsol_versiyonu():
    """Konsoldan kullanım için basit fonksiyon"""
    if len(sys.argv) > 1:
        kaldirici = ExcelKorumaKaldirici()
        basarili, sonuc = kaldirici.koruma_kaldir(sys.argv[1])
        
        if basarili:
            print(f"✅ BAŞARILI: {sonuc}")
            # Konsoldan da dosyayı açmak isteyebilir
            acilsin_mi = input("Dosyayı açmak istiyor musunuz? (e/h): ").lower()
            if acilsin_mi == 'e':
                dosya_ac(sonuc)
        else:
            print(f"❌ HATA: {sonuc}")
    else:
        print("Kullanım: python excel_ac.py dosya.xlsx")
        print("Veya GUI için: python excel_ac.py")

# Çalıştır
if __name__ == "__main__":
    import sys
    
    if len(sys.argv) > 1:
        # Konsol modu
        konsol_versiyonu()
    else:
        # GUI modu
        app = ModernArayuz()
        app.pencere.mainloop()