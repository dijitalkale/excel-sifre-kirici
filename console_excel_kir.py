import zipfile
import os
import re
import shutil
import sys

def excel_ac(dosya_adi):
    """Tek fonksiyon, tek işlem - EN BASİT"""
    
    if not os.path.exists(dosya_adi):
        print("❌ Dosya bulunamadı!")
        return
    
    cikti_adi = dosya_adi.replace('.xlsx', '_ACIK.xlsx')
    temp_klasor = 'temp_excel'
    
    try:
        # 1. ZIP'i aç
        with zipfile.ZipFile(dosya_adi, 'r') as z:
            z.extractall(temp_klasor)
        
        # 2. Tüm XML'leri düzelt
        for kok, klasorler, dosyalar in os.walk(temp_klasor):
            for dosya in dosyalar:
                if dosya.endswith('.xml'):
                    yol = os.path.join(kok, dosya)
                    
                    with open(yol, 'r', encoding='utf-8', errors='ignore') as f:
                        icerik = f.read()
                    
                    # Korumayı sil
                    yeni_icerik = re.sub(r'<(sheet|workbook)Protection[^>]*/>', '', icerik)
                    
                    with open(yol, 'w', encoding='utf-8') as f:
                        f.write(yeni_icerik)
        
        # 3. Yeni Excel oluştur
        with zipfile.ZipFile(cikti_adi, 'w') as z:
            for kok, klasorler, dosyalar in os.walk(temp_klasor):
                for dosya in dosyalar:
                    dosya_yolu = os.path.join(kok, dosya)
                    z.write(dosya_yolu, os.path.relpath(dosya_yolu, temp_klasor))
        
        # 4. Temizlik
        shutil.rmtree(temp_klasor)
        
        print(f"✅ Başarılı: {cikti_adi}")
        
    except Exception as e:
        print(f"❌ Hata: {e}")
        if os.path.exists(temp_klasor):
            shutil.rmtree(temp_klasor)

# Kullanım
if __name__ == "__main__":
    if len(sys.argv) > 1:
        excel_ac(sys.argv[1])
    else:
        print("Kullanım: python excel_ac.py dosya.xlsx")