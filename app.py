from flask import Flask, render_template, request, send_file
import requests
from bs4 import BeautifulSoup
import pandas as pd
import os

app = Flask(__name__)
data = []

def scrape_detik(keyword, max_results=20):
    global data
    url = f"https://www.detik.com/search/searchall?query={keyword}"
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"
    }
    resp = requests.get(url, headers=headers)
    soup = BeautifulSoup(resp.text, "html.parser")

    articles = soup.select("article")
    data = []

    img_folder = "images"
    os.makedirs(img_folder, exist_ok=True)

    for idx, art in enumerate(articles[:max_results]):
        a_tag = art.select_one("h2 a, h3 a")
        if not a_tag:
            continue
        title = a_tag.get_text(strip=True)
        link = a_tag.get("href")

        img_tag = art.select_one("img")
        img_url = ""
        img_file = ""
        if img_tag:
            for attr in ["data-src", "src"]:
                tmp = img_tag.get(attr)
                if tmp and tmp.startswith("http"):
                    img_url = tmp
                    ext = tmp.split(".")[-1].split("?")[0]
                    filename = f"img_{idx}.{ext}"
                    img_file = os.path.join(img_folder, filename)
                    try:
                        r = requests.get(img_url)
                        with open(img_file, "wb") as f:
                            f.write(r.content)
                    except:
                        img_file = ""
                    break

        data.append({
            "Judul Berita": title,
            "Link": link,
            "Foto_URL": img_url,
            "Foto_File": img_file
        })

@app.route("/", methods=["GET", "POST"])
def index():
    message = ""
    keyword = ""
    if request.method == "POST":
        keyword = request.form.get("keyword", "").strip()
        scrape_detik(keyword)
        message = f"{len(data)} berita berhasil diambil!"
    return render_template("index.html", news=data, message=message, keyword=keyword)

@app.route("/export")
def export():
    if not data:
        return "Tidak ada data untuk disimpan!"
    df = pd.DataFrame(data)
    df = df[['Judul Berita', 'Link', 'Foto_URL', 'Foto_File']]

    # Simpan ke Excel agar kolom rapi
    file_path = "detik_search.xlsx"
    with pd.ExcelWriter(file_path, engine='xlsxwriter') as writer:
        df.to_excel(writer, index=False, sheet_name="Berita")
        worksheet = writer.sheets["Berita"]
        for i, width in enumerate([50, 50, 50, 50]):  # atur lebar kolom
            worksheet.set_column(i, i, width)

    return send_file(file_path, as_attachment=True)

if __name__ == "__main__":
    app.run(debug=True)
