# TED Konferans Salonu (TR)

- Türkçe arayüz, mobil uyumlu tasarım
- Çoklu saat seçimiyle tek tıkla talep
- Resmî tatiller (TR) + en yakın tatile geri sayım
- Bloklama onayı (etkilenen talepleri gösterir) + bildirim
- Blok kaldırma
- Raporlar: Excel (kapak + logo + otomatik sütun genişliği) ve PDF (logo + başlık)
- Admin: kayıt onayı, rol değiştirme, şifre sıfırlama

## Kurulum (Windows - CMD)
```bat
cd ted_conference_hall
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
set FLASK_APP=app.py
flask run
```

### Hesaplar
- admin / admin123
- staff / staff123

> PDF’te Türkçe karakterlerin %100 doğru görünmesi için `static/fonts/DejaVuSans.ttf` ekleyebilirsiniz. Dosya mevcutsa otomatik kullanılır.
