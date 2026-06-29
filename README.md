# X (Twitter) Scraper Analizi: `snscrape`

`snscrape`, sosyal medya platformlarından (Twitter, Instagram, Reddit vb.) veri çekmek için geliştirilmiş eski bir Python kütüphanesidir.

---

## 📊 Kütüphane Bilgileri ve Durum Değerlendirmesi

| Parametre | Detay / Durum |
| :--- | :--- |
| **Bakım Durumu (Maintenance)** | **ÖLÜ (Tamamen Atıl)** |
| **Son Güncelleme** | ~Mayıs 2023 |
| **Geliştirici / Kaynak** | [JustAnotherArchivist/snscrape](https://github.com/JustAnotherArchivist/snscrape) |
| **Çalışma Yöntemi** | X Platformu Misafir Token (Guest Token) Kullanımı (Girişsiz) |
| **Maliyet** | **Ücretsiz (Açık Kaynak)** |

---

## ⚠️ Kritik Tespit ve Güncel Durum (Haziran 2026)

`snscrape`, X platformuna giriş yapmadan (unauthenticated) misafir token'ları üzerinden veri çekiyordu. Ancak X platformu:
1. **Misafir token uç noktalarını tamamen kapattı.**
2. **Platformu sadece oturum açmış (authenticated) kullanıcılara özel hale getirdi.**
3. **snscrape kimlik doğrulamalı (çerezli/login) oturumları desteklememektedir.**

Bu nedenlerden dolayı **snscrape şu an hiçbir veri çekemez (0 sonuç döndürür veya hata verir)** ve projenin bakımı tamamen durmuştur.

---

## 🚀 Yetenekler ve Kapsam (Tarihsel)

*   **Tweet Arama (`TwitterSearchScraper`):** Sorguya uyan tweetleri listeleme (Çalışmıyor).
*   **Kullanıcı Tweetleri (`TwitterUserScraper`):** Profil zaman tünellerini listeleme (Çalışmıyor).
*   **Excel Çıktısı (Raporlama):** Çalışma durumunu ve hata/boş rapor durumunu `snscrape/snscrape_results.xlsx` dosyasına yazar.

---

## 💻 Kurulum ve Test Rehberi

### 1. Bağımlılıkları Yükleme
```bash
pip install -r snscrape/requirements.txt
```

### 2. Test Scriptini Çalıştırma
```bash
python snscrape/example.py
```

* Program çalıştırıldığında veri çekilemediği tespit edilecek ve `snscrape/snscrape_results.xlsx` içerisine sistemin devre dışı olduğuna dair rapor yazılacaktır.
