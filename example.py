"""
snscrape - Legacy X (Twitter) Scraper Example & Excel Exporter
This script demonstrates how to programmatically use snscrape to search tweets and profiles.

Known Issue (June 2026):
snscrape has been completely non-functional since May 2023 when X platform disabled
all unauthenticated guest token endpoints and restricted access to logged-in sessions.
"""
from __future__ import annotations

import sys
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

# Imports will be loaded dynamically inside scrape_data to handle Python 3.12+ import incompatibility.
TwitterSearchScraper = None
TwitterUserScraper = None


def create_excel_report(
    file_path: str | Path,
    tweets: list[Any],
    user_tweets: list[Any],
    error_message: str | None = None
) -> None:
    """
    Exports collected snscrape data to a single Excel file with multiple sheets.
    If an error occurs (or 0 results are returned), writes a status report.
    """
    wb = openpyxl.Workbook()
    default_sheet = wb.active
    wb.remove(default_sheet)

    # Styles
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
    title_font = Font(name="Calibri", size=14, bold=True, color="1F497D")
    data_font = Font(name="Calibri", size=11)

    # ------------------------------------------------------------------
    # Sheet 1: Sistem Durumu
    # ------------------------------------------------------------------
    ws_profile = wb.create_sheet(title="Sistem Durumu")
    ws_profile.append(["X Profil Analiz Raporu (snscrape)"])
    ws_profile.cell(row=1, column=1).font = title_font
    ws_profile.append([])

    if error_message:
        ws_profile.append(["❌ HATA RAPORU"])
        ws_profile.append([error_message])
        ws_profile.cell(row=3, column=1).font = Font(name="Calibri", size=12, bold=True, color="FF0000")
    else:
        ws_profile.append(["Durum", "Detay"])
        ws_profile.append(["Çalışma Durumu", "Kütüphane Ölü (Misafir Tokenleri Engellendi)"])

    # ------------------------------------------------------------------
    # Sheet 2: Tweet Arama Sonuçları
    # ------------------------------------------------------------------
    ws_search = wb.create_sheet(title="Tweet Arama Sonuçları")
    ws_search.append(["Tweet ID", "Yazar", "Tarih", "Tweet İçeriği", "Beğeni S.", "Retweet S.", "Bağlantı"])
    for col_idx in range(1, 8):
        cell = ws_search.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill

    for t in tweets:
        ws_search.append([
            str(getattr(t, "id", "")),
            f"@{getattr(t.user, 'username', '')}" if getattr(t, "user", None) else "",
            str(getattr(t, "date", "")),
            getattr(t, "rawContent", getattr(t, "content", "")),
            getattr(t, "likeCount", 0),
            getattr(t, "retweetCount", 0),
            getattr(t, "url", "")
        ])

    # ------------------------------------------------------------------
    # Sheet 3: Zaman Tüneli Tweetleri
    # ------------------------------------------------------------------
    ws_tweets = wb.create_sheet(title="Zaman Tüneli Tweetleri")
    ws_tweets.append(["Tweet ID", "Tarih", "Tweet İçeriği", "Beğeni S.", "Retweet S.", "Bağlantı"])
    for col_idx in range(1, 7):
        cell = ws_tweets.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill

    for t in user_tweets:
        ws_tweets.append([
            str(getattr(t, "id", "")),
            str(getattr(t, "date", "")),
            getattr(t, "rawContent", getattr(t, "content", "")),
            getattr(t, "likeCount", 0),
            getattr(t, "retweetCount", 0),
            getattr(t, "url", "")
        ])

    # Column width optimization
    for ws in wb.worksheets:
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                cell.font = data_font
                if cell.value is not None:
                    max_len = max(max_len, len(str(cell.value)))
            ws.column_dimensions[col_letter].width = min(max(max_len + 3, 10), 60)

    # Save to disk
    file_path = Path(file_path)
    file_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(file_path)
    wb.close()
    print(f"\n[+] Excel raporu kaydedildi: {file_path}")


def scrape_data():
    """
    Orchestrates the scraping with snscrape.
    """
    print("\n" + "="*50)
    print("🔑 SNSCRAPE INITIALIZATION")
    print("="*50)

    tweets_list = []
    user_tweets_list = []
    error_msg = None

    import importlib.util
    if importlib.util.find_spec("snscrape") is None:
        error_msg = "Hata: 'snscrape' kütüphanesi yüklü değil."
        print(f"[-] {error_msg}")
    else:
        target_user = "XDevelopers"
        query = "ChatGPT lang:tr"

        try:
            # Dynamically import to catch python 3.12 import compatibility issue
            print("[*] Dynamically importing snscrape modules...")
            from snscrape.modules.twitter import TwitterSearchScraper as DynTwitterSearchScraper
            from snscrape.modules.twitter import TwitterUserScraper as DynTwitterUserScraper
            
            # 1. Search tweets
            print(f"[*] '{query}' araması yapılıyor...")
            scraper = DynTwitterSearchScraper(query)
            for i, tweet in enumerate(scraper.get_items()):
                if i >= 10:
                    break
                tweets_list.append(tweet)
            print(f"  - {len(tweets_list)} tweet bulundu.")

            # 2. Scrape user timeline
            print(f"\n[*] @{target_user} zaman tüneli tweetleri çekiliyor...")
            user_scraper = DynTwitterUserScraper(target_user)
            for i, tweet in enumerate(user_scraper.get_items()):
                if i >= 10:
                    break
                user_tweets_list.append(tweet)
            print(f"  - {len(user_tweets_list)} tweet çekildi.")

            if len(tweets_list) == 0 and len(user_tweets_list) == 0:
                error_msg = "snscrape 0 sonuç döndürdü. Misafir tokenları X tarafından engellendiği için kütüphane artık çalışmamaktadır."

        except Exception as e:
            error_msg = f"Hata Sınıfı: {e.__class__.__name__} | Detay: {str(e)}"
            print(f"\n[-] SNSCRAPE ÇALIŞMA ZAMANI HATASI: {error_msg}")
            print("[!] Not: snscrape kimlik doğrulaması desteklemediğinden veya Python 3.12+ uyumsuzluğundan dolayı hata verdi.")

    # Save to Excel
    create_excel_report(
        file_path="snscrape/snscrape_results.xlsx",
        tweets=tweets_list,
        user_tweets=user_tweets_list,
        error_message=error_msg
    )


if __name__ == "__main__":
    scrape_data()
