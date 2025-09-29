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

# Modern Grafik Arayüz
class ModernArayuz:
    def __init__(self):
        self.kaldirici = ExcelKorumaKaldirici()
        self.son_dosya_yolu = None  # Son oluşturulan dosyanın yolu
        self.pencere = tk.Tk()
        
        # Pencere ayarları
        self.pencere.title("Excel Koruma Kaldırıcı v2.1")
        self.pencere.geometry("500x250")
        self.pencere.resizable(False, False)
        self.pencere.configure(bg='#f0f0f0')
        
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
        # Ana frame
        main_frame = tk.Frame(self.pencere, bg='#f0f0f0', padx=20, pady=20)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Başlık
        title_label = tk.Label(main_frame, 
                              text="📊 Excel Koruma Kaldırıcı", 
                              font=("Arial", 16, "bold"),
                              bg='#f0f0f0',
                              fg='#2c3e50')
        title_label.pack(pady=(0, 10))
        
        # Alt başlık
        subtitle_label = tk.Label(main_frame,
                                 text="Sayfa ve çalışma kitabı korumasını kaldırır",
                                 font=("Arial", 10),
                                 bg='#f0f0f0',
                                 fg='#7f8c8d')
        subtitle_label.pack(pady=(0, 20))
        
        # Dosya seç butonu - daha büyük ve belirgin
        self.select_btn = tk.Button(main_frame, 
                                   text="🔍 Excel Dosyası Seç", 
                                   command=self.dosya_sec,
                                   font=("Arial", 12, "bold"),
                                   bg='#3498db',
                                   fg='white',
                                   width=25,
                                   height=2,
                                   cursor='hand2',
                                   relief='raised',
                                   bd=3)
        self.select_btn.pack(pady=10)
        
        # Durum etiketi - TIKLANABİLİR OLACAK
        self.durum_label = tk.Label(main_frame, 
                                   text="Bir Excel dosyası seçin...",
                                   font=("Arial", 10),
                                   bg='#f0f0f0',
                                   fg='#7f8c8d',
                                   cursor='arrow',
                                   wraplength=400)
        self.durum_label.pack(pady=10)
        
        # İlerleme çubuğu
        self.progress = tk.Label(main_frame, 
                                text="",
                                font=("Arial", 9),
                                bg='#f0f0f0',
                                fg='#27ae60')
        self.progress.pack()
        
        # Alt bilgi
        info_label = tk.Label(main_frame,
                             text="v2.1 - Tıklanabilir link özelliği eklendi",
                             font=("Arial", 8),
                             bg='#f0f0f0',
                             fg='#95a5a6')
        info_label.pack(side=tk.BOTTOM, pady=5)
        
        # Buton hover efektleri
        self.select_btn.bind("<Enter>", lambda e: self.select_btn.config(bg='#2980b9'))
        self.select_btn.bind("<Leave>", lambda e: self.select_btn.config(bg='#3498db'))
    
    def durum_label_tikla(self, event):
        """Durum label'ına tıklandığında dosyayı açar"""
        if self.son_dosya_yolu and os.path.exists(self.son_dosya_yolu):
            if dosya_ac(self.son_dosya_yolu):
                self.progress.config(text="Dosya açılıyor...")
            else:
                messagebox.showwarning("Uyarı", 
                                     f"Dosya açılamadı:\n{self.son_dosya_yolu}\n\n"
                                     f"Dosyayı manuel olarak açabilirsiniz.")
    
    def durum_label_enter(self, event):
        """Fare label üzerine geldiğinde"""
        if self.son_dosya_yolu and os.path.exists(self.son_dosya_yolu):
            self.durum_label.config(cursor="hand2", fg='#3498db')
            # Alt çizgi efekti için fontu değiştir
            self.durum_label.config(font=("Arial", 10, "underline"))
    
    def durum_label_leave(self, event):
        """Fare label üzerinden ayrıldığında"""
        if self.son_dosya_yolu and os.path.exists(self.son_dosya_yolu):
            self.durum_label.config(cursor="arrow", fg='#27ae60')
            # Alt çizgiyi kaldır
            self.durum_label.config(font=("Arial", 10))
    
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
            self.durum_label.config(text=f"Seçilen: {os.path.basename(dosya)}", fg='#e67e22')
            self.progress.config(text="İşleniyor...")
            
            # Önceki tıklama event'larını temizle
            self.durum_label.unbind("<Button-1>")
            self.durum_label.unbind("<Enter>")
            self.durum_label.unbind("<Leave>")
            
            self.pencere.update()
            
            # Butonu geçici olarak devre dışı bırak
            self.select_btn.config(state='disabled', bg='#95a5a6')
            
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
                    text=f"✓ Tamamlandı: {dosya_adi}\n(tıklayarak aç)",
                    fg='#27ae60',
                    cursor='hand2'
                )
                
                # Tıklama event'larını bağla
                self.durum_label.bind("<Button-1>", self.durum_label_tikla)
                self.durum_label.bind("<Enter>", self.durum_label_enter)
                self.durum_label.bind("<Leave>", self.durum_label_leave)
                
                self.progress.config(text="Koruma başarıyla kaldırıldı! Dosyaya tıklayın.")
                
                # Başarı mesajı da tıklanabilir link göstersin
                messagebox.showinfo(
                    "Başarılı", 
                    f"Excel koruması kaldırıldı!\n\n"
                    f"Kaydedildi: {sonuc}\n\n"
                    f"Penceredeki dosya adına tıklayarak açabilirsiniz."
                )
            else:
                self.durum_label.config(text=f"❌ Hata: {sonuc}", fg='#e74c3c')
                self.progress.config(text="İşlem başarısız!")
                messagebox.showerror(
                    "Hata", 
                    f"İşlem başarısız:\n{sonuc}\n\n"
                    f"Dosya zaten korumasız olabilir veya desteklenmeyen bir koruma türü kullanılıyor."
                )
        
        except Exception as e:
            self.durum_label.config(text=f"❌ Beklenmeyen hata!", fg='#e74c3c')
            self.progress.config(text=str(e))
            messagebox.showerror("Sistem Hatası", f"Beklenmeyen bir hata oluştu:\n{e}")
        
        finally:
            # Butonu tekrar aktif et
            self.select_btn.config(state='normal', bg='#3498db')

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