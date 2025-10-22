import requests
from bs4 import BeautifulSoup
import openpyxl
import time
import datetime

base_url = "https://iblindonesia.com"
teams_page = f"{base_url}/profile/team"

session = requests.Session()
session.headers.update({
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"
})

print(f"Mengambil daftar tim dari {teams_page} ...")

resp = session.get(teams_page, timeout=10)
resp.raise_for_status()
soup = BeautifulSoup(resp.text, "html.parser")

stat_links = soup.find_all("a", string=lambda text: text and "statistic" in text.lower())

print(f"Ditemukan {len(stat_links)} link Profile tim.\n")


wb = openpyxl.Workbook()
ws = wb.active
ws.title = "IBL Team Statistics"


def full_url(href):
    if href.startswith("http"):
        return href
    return f"{base_url}/{href.lstrip('/')}"


for i, a in enumerate(stat_links, 1):
    href = a.get("href", "")
    if not href:
        continue
    team_url = full_url(href)
    print(f"[{i}/{len(stat_links)}] Membuka halaman Profile: {team_url}")

    try:
        res_team = session.get(team_url, timeout=10)
        res_team.raise_for_status()
    except requests.RequestException as e:
        print(f"Gagal membuka {team_url}: {e}")
        ws.append([f"Gagal membuka halaman {team_url}"])
        ws.append([])
        continue

    team_soup = BeautifulSoup(res_team.text, "html.parser")


    title = team_soup.find("team-list")
    team_name = title.get_text(strip=True) if title else f"Team {i}"
    ws.append([team_name])
    print(f"Tim: {team_name}")


    stat_section = team_soup.find("div", {"id": "statistic"})
    if not stat_section:
        ws.append(["Tidak ada tab Statistic"])
        ws.append([])
        print("Tidak menemukan tab Statistic.")
        time.sleep(1)
        continue


    tables = stat_section.find_all("table")
    if not tables:
        ws.append(["Tidak ada tabel di tab Statistic"])
        ws.append([])
        print("Tidak ada tabel di tab Statistic.")
        time.sleep(1)
        continue


    for table in tables:
        rows = table.find_all("tr")
        for row in rows:
            cols = [col.get_text(strip=True) for col in row.find_all(["th", "td"])]
            if cols:
                ws.append(cols)
        ws.append([])  

    ws.append([])  
    print(f"Data {team_name} selesai diambil.\n")
    time.sleep(2)  


timestamp = datetime.datetime.now().strftime("%Y-%m-%d_%H-%M")
filename = f"ibl_team_statistics_{timestamp}.xlsx"
wb.save(filename)
print(f"Semua data selesai diambil dan disimpan ke {filename}")
