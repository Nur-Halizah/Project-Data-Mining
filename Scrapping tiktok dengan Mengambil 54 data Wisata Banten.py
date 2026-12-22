## Scrapping ktok dengan Mengambil 54 nama wisata di Banten dengan 3 vidio berbeda di setiap Nama Wisata

# =====================================================================
# INTERPRETASI SINGKAT (apa yang dilakukan skrip ini)
# ---------------------------------------------------------------------
# 1. Membaca daftar nama tempat wisata dari file Excel.
# 2. Mencari video TikTok untuk tiap tempat lewat layanan Apify.
# 3. Memilih 3 video per tempat, masing-masing dari akun yang berbeda.
# 4. Mengambil komentar dari video yang terpilih.
# 5. Menyimpan semuanya ke file Excel (4 sheet).
# Hasil dari Apify disimpan di file cache (.json), jadi kalau skrip
# dijalankan ulang, bagian yang sudah selesai tidak dijalankan lagi
# (dan tidak ditagih lagi).
# =====================================================================


# ====================== BAGIAN 1: KONFIGURASI ======================
# Bagian ini berisi pengaturan. Bentuknya NAMA = nilai, artinya
# "simpan nilai ke dalam variabel". Ubah di sini tanpa menyentuh kode lain.

# Kunci akses Apify. Dikosongkan supaya tidak bocor di GitHub;
# token akan diambil dari variabel lingkungan APIFY_TOKEN (lihat bagian 4).
APIFY_TOKEN = ""
INPUT_FILE = "Data_Nama_Wisata.xlsx"   # nama file Excel berisi daftar tempat wisata
KOLOM_NAMA = "Nama Wisata"    # spasi di ujung nama kolom diabaikan otomatis
FOLDER_HASIL = "hasil_tiktok_4"        # folder tempat hasil Excel dan cache disimpan

PLAN_GRATIS = True            # True = akun Apify gratis (batas 100 hasil/run & 20 run/bulan per aktor)
                              # False = akun berbayar (tanpa batas itu)
MODE_UJI = False              # True = hanya JUMLAH_UJI tempat pertama. Ubah ke False untuk semua tempat.
JUMLAH_UJI = 2                # jumlah tempat yang diproses saat MODE_UJI = True

VIDEO_PER_TEMPAT = 3          # video per tempat (dari akun berbeda)
KANDIDAT_PER_TEMPAT = 20      # jumlah hasil pencarian yang diambil per tempat untuk dipilih
KOMENTAR_PER_VIDEO = 1000     # batas komentar per video; angka besar = ambil (hampir) semua komentar
BALASAN_PER_KOMENTAR = 0      # 0 = tanpa balasan; mis. 10 = ambil sampai 10 balasan per komentar
VIDEO_PER_RUN_KOMENTAR = 10   # jumlah video per run Apify untuk komentar (akun berbayar)
AKUN_UNIK_GLOBAL = False      # True = tidak ada akun kembar di seluruh hasil
TAMBAHAN_KEYWORD = " Banten"  # memperjelas pencarian (mis. "Cidaon" -> "Cidaon Banten")

# "Aktor" adalah program siap pakai di Apify: satu untuk mencari video, satu untuk komentar.
AKTOR_PENCARIAN = "xmolodtsov/tiktok-search-scraper"
AKTOR_KOMENTAR = "xmolodtsov/tiktok-comments-scraper"
BATAS_GRATIS_PER_RUN = 100       # batas hasil per sekali jalan pada akun gratis
BATAS_GRATIS_RUN_BULANAN = 20    # batas jumlah run per bulan pada akun gratis


# ====================== BAGIAN 2: PASANG PACKAGE ======================
import importlib.util   # untuk mengecek apakah sebuah package sudah terpasang
import subprocess       # untuk menjalankan perintah (di sini: pip install)
import sys              # untuk akses informasi sistem Python


def setup():
    # Dictionary: nama modul di kode -> nama package di pip (kadang berbeda)
    kebutuhan = {"apify_client": "apify-client", "pandas": "pandas", "openpyxl": "openpyxl"}
    # Daftar package yang BELUM terpasang (find_spec bernilai None = tidak ditemukan)
    kurang = [pkg for mod, pkg in kebutuhan.items() if importlib.util.find_spec(mod) is None]
    if kurang:   # hanya jalan jika ada package yang kurang
        print("Menginstal package:", ", ".join(kurang))
        # Menjalankan "python -m pip install <package yang kurang>"
        subprocess.check_call([sys.executable, "-m", "pip", "install", *kurang])


# Memanggil fungsi di atas. Harus sebelum "import pandas" di bawah,
# supaya package sudah terpasang saat diimpor.
setup()


# ====================== BAGIAN 3: IMPORT DAN VARIABEL GLOBAL ======================
import json   # membaca/menulis file JSON (dipakai untuk cache)
import math   # fungsi matematika (dipakai untuk pembulatan ke atas)
import os     # urusan file, folder, dan variabel lingkungan
import re     # regex: mencari/mengganti pola teks

import pandas as pd                   # pengolah tabel, diberi nama pendek "pd"
from apify_client import ApifyClient  # kelas untuk berkomunikasi dengan Apify

# Token: pakai APIFY_TOKEN di atas; kalau kosong, ambil dari variabel lingkungan.
# ".strip()" membuang spasi di ujung; "or" memakai nilai kedua jika yang pertama kosong.
TOKEN = APIFY_TOKEN.strip() or os.environ.get("APIFY_TOKEN", "")
# Folder tempat file skrip ini berada
FOLDER_SKRIP = os.path.dirname(os.path.abspath(__file__))
# Jika path belum absolut, gabungkan dengan folder skrip, jadi file selalu
# dicari di folder yang sama dengan skrip, dari mana pun skrip dijalankan.
INPUT_FILE = INPUT_FILE if os.path.isabs(INPUT_FILE) else os.path.join(FOLDER_SKRIP, INPUT_FILE)
FOLDER_HASIL = FOLDER_HASIL if os.path.isabs(FOLDER_HASIL) else os.path.join(FOLDER_SKRIP, FOLDER_HASIL)
# Pola regex untuk karakter kontrol tak terlihat yang membuat Excel error
ILLEGAL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


# ====================== BAGIAN 4: FUNGSI-FUNGSI BANTU ======================
def siapkan_path():
    """Buat folder hasil dan tentukan path output/cache."""
    os.makedirs(FOLDER_HASIL, exist_ok=True)   # buat folder; tidak error jika sudah ada
    # Nama file Excel: berbeda untuk mode uji dan mode normal
    output = os.path.join(FOLDER_HASIL, "hasil_uji.xlsx" if MODE_UJI else "hasil_tiktok_wisata.xlsx")
    cache_cari = os.path.join(FOLDER_HASIL, "cache_pencarian.json")   # simpanan hasil pencarian
    cache_kom = os.path.join(FOLDER_HASIL, "cache_komentar.json")     # simpanan hasil komentar
    return output, cache_cari, cache_kom       # mengembalikan 3 nilai sekaligus


def bersih_teks(x):
    # Jika x berupa teks, hapus karakter ilegal; jika bukan (mis. angka), biarkan
    return ILLEGAL.sub("", x) if isinstance(x, str) else x


def bersihkan_df(df):
    # pandas baru memakai DataFrame.map, pandas lama memakai applymap; pilih yang tersedia
    fungsi = getattr(df, "map", None) or df.applymap
    return fungsi(bersih_teks)   # terapkan bersih_teks ke setiap sel tabel


def rata(rows):
    """Ratakan semua field dari Apify menjadi kolom Excel (list/dict diubah jadi teks)."""
    if not rows:                    # jika data kosong, kembalikan tabel kosong
        return pd.DataFrame()
    df = pd.json_normalize(rows)    # ratakan data bersarang menjadi kolom-kolom
    for kol in df.columns:          # untuk setiap kolom...
        df[kol] = df[kol].map(
            # ...nilai berupa list/dict diubah jadi teks JSON, karena Excel tidak bisa menyimpannya
            lambda v: json.dumps(v, ensure_ascii=False, default=str) if isinstance(v, (list, dict)) else v
        )
    return df


def norm(s):
    # Huruf kecil, buang semua selain huruf a-z dan angka. Dipakai untuk membandingkan teks.
    return re.sub(r"[^a-z0-9]", "", (s or "").lower())


def daftar_hashtag(it, pemisah):
    """Gabungkan hashtag; abaikan nilai kosong (None) yang kadang ada di data."""
    return pemisah.join(str(h) for h in (it.get("hashtags") or []) if h)


def rapikan(s):
    # Ganti tanda kurung dengan spasi, lalu rapikan spasi ganda
    return " ".join(str(s).replace("(", " ").replace(")", " ").split())


def kunci_kw(s):
    # Huruf kecil + spasi dirapikan, supaya dua keyword dianggap sama walau beda kapital/spasi
    return " ".join((s or "").lower().split())


def baca_nilai(obj, *nama):
    """Baca field dari dict ATAU objek (beda versi apify-client mengembalikan tipe berbeda)."""
    for n in nama:                              # coba satu per satu nama field
        if isinstance(obj, dict) and n in obj:  # jika obj berupa dictionary
            return obj[n]
        if hasattr(obj, n):                     # jika obj berupa objek biasa
            return getattr(obj, n)
    return None                                 # tidak ada yang cocok


def muat_cache(path):
    # Baca file cache jika ada; kalau tidak ada atau rusak, kembalikan cache kosong
    if os.path.exists(path):
        try:
            with open(path, encoding="utf-8") as f:   # "with" menutup file otomatis
                d = json.load(f)                      # baca JSON jadi dictionary
            return {"items": d.get("items", []), "selesai": d.get("selesai", [])}
        except Exception:
            pass   # jika gagal dibaca, abaikan dan lanjut ke cache kosong
    return {"items": [], "selesai": []}   # "items" = hasil, "selesai" = yang sudah diproses


def simpan_cache(path, cache):
    # Tulis cache ke file JSON; default=str mengubah tipe tak dikenal jadi teks
    with open(path, "w", encoding="utf-8") as f:
        json.dump(cache, f, ensure_ascii=False, default=str)


def jalankan_aktor(client, aktor, run_input, label):
    """Jalankan aktor Apify. Return (berhasil, daftar_item)."""
    try:
        # Jalankan aktor dengan parameter run_input, lalu tunggu sampai selesai
        run = client.actor(aktor).call(run_input=run_input)
    except Exception as e:   # jika gagal, cetak pesan dan jangan hentikan program
        print(f"    ! {label} gagal dijalankan: {e!r}")
        return False, []
    if run is None:          # run tidak menghasilkan apa-apa
        print(f"    ! {label}: tidak ada hasil run")
        return False, []
    status = baca_nilai(run, "status")                              # status run (mis. SUCCEEDED)
    pesan = baca_nilai(run, "statusMessage", "status_message")      # pesan status dari Apify
    print(f"    status: {status} | {pesan}")
    ds = baca_nilai(run, "defaultDatasetId", "default_dataset_id")  # ID dataset tempat hasil disimpan
    if not ds:
        return False, []
    items = list(client.dataset(ds).iterate_items())   # baca semua baris hasil dari dataset
    return True, items


def waktu(iso):
    # Ubah "2025-01-31T10:20:30Z" menjadi "2025-01-31 10:20" (16 karakter pertama, T diganti spasi)
    return str(iso)[:16].replace("T", " ") if iso else None


# ====================== BAGIAN 5: LANGKAH 1 - PENCARIAN VIDEO ======================
# Langkah 1: pencarian 
def cari_video(client, peta_keyword, cache_path):
    cache = muat_cache(cache_path)                                # hasil pencarian sebelumnya
    selesai = {kunci_kw(k) for k in cache["selesai"]}             # keyword yang sudah pernah dicari
    sisa = [kw for kw in peta_keyword if kunci_kw(kw) not in selesai]   # keyword yang BELUM dicari

    if not sisa:   # semua sudah ada di cache -> tidak perlu menjalankan Apify (tidak ada biaya)
        print("Pencarian: semua keyword sudah ada di cache, tidak menjalankan aktor.\n")
        return cache["items"]

    # Jumlah keyword per run. Akun gratis: 100 // 20 = 5 (// = pembagian bulat).
    # max(1, ...) memastikan minimal 1. Akun berbayar: semua keyword dalam satu run.
    per_run = max(1, BATAS_GRATIS_PER_RUN // KANDIDAT_PER_TEMPAT) if PLAN_GRATIS else len(sisa)
    n_run = math.ceil(len(sisa) / per_run)   # jumlah run yang dibutuhkan (dibulatkan ke atas)
    print(f"Pencarian: {len(sisa)} keyword, {n_run} run Apify ({per_run} keyword per run).")
    if PLAN_GRATIS and n_run > BATAS_GRATIS_RUN_BULANAN:   # peringatan jika melebihi batas bulanan
        print(f"  ! Peringatan: {n_run} run melebihi batas {BATAS_GRATIS_RUN_BULANAN} run/bulan akun gratis.")

    # Loop per kelompok: b = 0, per_run, 2*per_run, ...
    for b in range(0, len(sisa), per_run):
        grup = sisa[b:b + per_run]                       # potongan daftar = satu kelompok keyword
        max_items = len(grup) * KANDIDAT_PER_TEMPAT      # total hasil yang diminta untuk run ini
        if PLAN_GRATIS:
            max_items = min(max_items, BATAS_GRATIS_PER_RUN)   # akun gratis dibatasi 100
        print(f"  Run {b // per_run + 1}/{n_run}: {len(grup)} keyword")
        # Jalankan aktor pencarian dengan parameter berikut
        ok, items = jalankan_aktor(client, AKTOR_PENCARIAN, {
            "keywords": grup,                            # daftar keyword yang dicari
            "maxItems": max_items,                       # batas total hasil
            "maxItemsPerKeyword": KANDIDAT_PER_TEMPAT,   # batas hasil per keyword
            "sortType": "RELEVANCE",                     # urut dari yang paling sesuai
            "includeSearchKeywords": True,               # catat keyword asal tiap video
        }, "pencarian")
        if ok:   # jika berhasil, tambahkan ke cache dan LANGSUNG simpan
            cache["items"].extend(items)     # extend = tambah banyak elemen sekaligus
            cache["selesai"].extend(grup)
            simpan_cache(cache_path, cache)  # disimpan tiap run, jadi aman kalau skrip terhenti
            print(f"    +{len(items)} video (total cache {len(cache['items'])})")
    print()
    return cache["items"]   # semua video hasil pencarian (lama + baru)


# ====================== BAGIAN 6: LANGKAH 2 - PILIH 3 AKUN BERBEDA ======================
# Langkah 2: pilih 3 akun berbeda 
def pilih_video(items, daftar, peta_keyword):
    # Peta keyword (sudah dirapikan) -> nama tempat, untuk mengelompokkan video per tempat
    peta_norm = {kunci_kw(k): v for k, v in peta_keyword.items()}
    per_tempat = {}                                   # nanti berisi: nama tempat -> daftar videonya
    for it in items:                                  # periksa setiap video hasil pencarian
        kw = it.get("keyword") or it.get("inputSource")   # keyword asal video
        tempat = peta_norm.get(kunci_kw(kw))              # cari nama tempat dari keyword itu
        if tempat and it.get("postPage"):                 # simpan hanya jika tempat dikenali & ada link video
            # setdefault: buat daftar kosong jika belum ada, lalu tambahkan video
            per_tempat.setdefault(tempat, []).append(it)

    terpilih, kurang, kandidat_rows = [], [], []   # video terpilih, tempat kekurangan video, semua kandidat
    akun_global = set()                            # akun yang sudah dipakai di tempat lain
    for tempat in daftar:                          # proses satu per satu tempat wisata
        kandidat = per_tempat.get(tempat, [])      # semua video kandidat untuk tempat ini
        inti = norm(re.sub(r"\(.*?\)", "", tempat))   # nama tempat tanpa teks dalam kurung, dinormalkan

        def memuat_nama(it, inti=inti):
            # True jika caption atau hashtag video memuat nama tempat.
            # "inti=inti" mengunci nilai inti saat ini agar tidak tertukar antar putaran loop.
            teks = norm(str(it.get("title") or "") + " " + daftar_hashtag(it, " "))
            return bool(inti) and inti in teks

        # Video yang caption/hashtag-nya memuat nama tempat didahulukan (sort stabil)
        # (nilai 0 = ditaruh di depan, nilai 1 = di belakang)
        kandidat = sorted(kandidat, key=lambda it: 0 if memuat_nama(it) else 1)

        dipilih, akun = [], set()   # video terpilih untuk tempat ini, dan akun yang sudah dipakai
        for it in kandidat:
            ch = it.get("channel") or {}                          # data akun pembuat video
            akun_id = ch.get("id") or ch.get("username")          # pengenal akun
            if not akun_id or akun_id in akun:                    # lewati jika akun kosong / sudah terpilih
                continue
            if AKUN_UNIK_GLOBAL and akun_id in akun_global:       # lewati jika akun sudah dipakai di tempat lain
                continue
            akun.add(akun_id)                                     # tandai akun ini sudah dipakai
            dipilih.append((it, memuat_nama(it)))                 # simpan video + penanda relevansi
            if len(dipilih) >= VIDEO_PER_TEMPAT:                  # berhenti jika sudah 3 video
                break
        akun_global |= akun   # gabungkan akun tempat ini ke himpunan global

        for it, rel in dipilih:
            terpilih.append((tempat, it, rel))    # catat video terpilih beserta nama tempatnya
        if len(dipilih) < VIDEO_PER_TEMPAT:       # jika kurang dari 3, catat untuk laporan akhir
            kurang.append((tempat, len(dipilih), len(kandidat)))

        # Catat SEMUA kandidat (bukan hanya yang terpilih) untuk sheet "Semua Kandidat"
        for it in kandidat:
            ch = it.get("channel") or {}
            kandidat_rows.append({
                "Tempat Wisata": tempat,
                "Username": ch.get("username"),
                "Followers": ch.get("followers"),
                "Like": it.get("likes"),
                "Komentar": it.get("comments"),
                "Views": it.get("views"),
                "Caption": it.get("title"),
                "Link Video": it.get("postPage"),
                "Caption Memuat Nama Tempat": "Ya" if memuat_nama(it) else "Tidak",
            })
    return terpilih, kurang, kandidat_rows   # mengembalikan 3 hasil ke program utama


# ====================== BAGIAN 7: LANGKAH 3 - AMBIL KOMENTAR ======================
# Langkah 3: komentar 
def ambil_komentar(client, urls, cache_path):
    cache = muat_cache(cache_path)                 # hasil komentar sebelumnya
    selesai = set(cache["selesai"])                # link video yang komentarnya sudah diambil
    sisa = [u for u in urls if u not in selesai]   # link video yang BELUM diambil

    if not sisa:   # semua sudah ada di cache -> tidak menjalankan Apify
        print("Komentar: semua video sudah ada di cache, tidak menjalankan aktor.\n")
        return cache["items"]

    # Jumlah video per run: akun gratis dihitung dari batas hasil, akun berbayar pakai pengaturan sendiri
    if PLAN_GRATIS:
        per_run = max(1, BATAS_GRATIS_PER_RUN // max(1, KOMENTAR_PER_VIDEO))
    else:
        per_run = max(1, VIDEO_PER_RUN_KOMENTAR)
    n_run = math.ceil(len(sisa) / per_run)   # jumlah run yang dibutuhkan
    print(f"Komentar: {len(sisa)} video, {n_run} run Apify ({per_run} video per run, "
          f"{KOMENTAR_PER_VIDEO} komentar per video).")
    if PLAN_GRATIS and n_run > BATAS_GRATIS_RUN_BULANAN:
        print(f"  ! Peringatan: {n_run} run melebihi batas {BATAS_GRATIS_RUN_BULANAN} run/bulan akun gratis. "
              f"Kecilkan KOMENTAR_PER_VIDEO atau pakai akun berbayar.")

    # Pola loop sama dengan cari_video(): bagi per kelompok, jalankan aktor, simpan ke cache
    for b in range(0, len(sisa), per_run):
        grup = sisa[b:b + per_run]
        print(f"  Run {b // per_run + 1}/{n_run}: {len(grup)} video")
        ok, items = jalankan_aktor(client, AKTOR_KOMENTAR, {
            "postURLs": grup,                             # daftar link video
            "commentsPerPost": KOMENTAR_PER_VIDEO,        # jumlah komentar per video
            "maxRepliesPerComment": BALASAN_PER_KOMENTAR, # jumlah balasan per komentar
        }, "komentar")
        if ok:
            cache["items"].extend(items)
            cache["selesai"].extend(grup)
            simpan_cache(cache_path, cache)
            print(f"    +{len(items)} baris (total cache {len(cache['items'])})")
    print()
    return cache["items"]


# ====================== BAGIAN 8: PROGRAM UTAMA ======================
#  Program utama 
def main():
    # --- Pengecekan awal: hentikan program dengan pesan jika ada yang kurang ---
    if not TOKEN:
        sys.exit('APIFY_TOKEN kosong. Tempel token di baris APIFY_TOKEN = "" pada bagian KONFIGURASI.')
    if not os.path.exists(INPUT_FILE):
        sys.exit(f"File input tidak ditemukan: {INPUT_FILE}\nPeriksa path INPUT_FILE.")

    try:
        output_file, cache_cari, cache_kom = siapkan_path()   # buat folder & tentukan path file
    except OSError as e:   # misalnya path salah atau tidak ada izin menulis
        sys.exit(f"Folder hasil tidak bisa dibuat: {FOLDER_HASIL}\n{e}\nPeriksa path FOLDER_HASIL.")

    # --- Baca daftar tempat wisata dari Excel ---
    df = pd.read_excel(INPUT_FILE)                         # baca Excel menjadi tabel
    df.columns = [str(c).strip() for c in df.columns]      # buang spasi di ujung nama kolom
    if KOLOM_NAMA not in df.columns:
        sys.exit(f"Kolom '{KOLOM_NAMA}' tidak ada. Kolom yang terbaca: {list(df.columns)}")

    # Ambil kolom nama wisata: buang sel kosong, jadikan teks, rapikan spasi
    daftar = [" ".join(x.split()) for x in df[KOLOM_NAMA].dropna().astype(str)]
    daftar = list(dict.fromkeys(x for x in daftar if x))   # buang duplikat, urutan tetap
    if MODE_UJI:
        daftar = daftar[:JUMLAH_UJI]   # mode uji: hanya sejumlah tempat pertama
        print(f"*** MODE UJI: hanya {len(daftar)} tempat pertama ***")
    print(f"{len(daftar)} tempat wisata, target {len(daftar) * VIDEO_PER_TEMPAT} video.")
    print(f"Hasil Excel: {output_file}\n")

    # keyword -> nama tempat
    peta_keyword = {}
    for tempat in daftar:
        kw = rapikan(tempat) + TAMBAHAN_KEYWORD   # mis. "Cidaon" menjadi "Cidaon Banten"
        peta_keyword[kw] = tempat                 # ingat keyword ini milik tempat yang mana

    client = ApifyClient(TOKEN)   # buat koneksi ke Apify memakai token

    # --- Tiga langkah utama, dijalankan berurutan ---
    items = cari_video(client, peta_keyword, cache_cari)                          # 1. cari video
    terpilih, kurang, kandidat_rows = pilih_video(items, daftar, peta_keyword)    # 2. pilih 3 akun berbeda
    print(f"Terpilih {len(terpilih)} video dari {len(daftar)} tempat.\n")

    urls = [it["postPage"] for _, it, _ in terpilih]   # ambil link video (tanda _ = nilai yang tidak dipakai)
    komentar_items = ambil_komentar(client, urls, cache_kom)   # 3. ambil komentar

    # Susun sheet Video 
    # Satu baris per video terpilih; kunci dictionary menjadi judul kolom Excel
    baris_video = []
    for tempat, it, rel in terpilih:
        ch = it.get("channel") or {}   # data akun; {} jika kosong agar tidak error
        baris_video.append({
            "Tempat Wisata": tempat,
            "Video ID": str(it.get("id")),        # dijadikan teks supaya angka panjang tidak rusak di Excel
            "Link Video": it.get("postPage"),
            "Deskripsi": it.get("title"),
            "Username": ch.get("username"),
            "Nama Akun": ch.get("name"),
            "Jumlah Followers": ch.get("followers"),
            "Jumlah Like": it.get("likes"),
            "Jumlah Komentar": it.get("comments"),
            "Jumlah Share": it.get("shares"),
            "Jumlah Bookmark": it.get("bookmarks"),
            "Jumlah Views": it.get("views"),
            "Hashtag": daftar_hashtag(it, ", "),
            "Tanggal Upload": waktu(it.get("uploadedAtFormatted")),
            "Caption Memuat Nama Tempat": "Ya" if rel else "Tidak",
        })

    #  Susun sheet Komentar 
    # Peta: link video -> (nama tempat, id video), untuk mencocokkan komentar ke videonya
    peta_url = {it["postPage"]: (tempat, str(it.get("id"))) for tempat, it, _ in terpilih}
    baris_komentar, baris_mentah, gagal = [], [], []   # baris ringkas, baris lengkap, video gagal
    for c in komentar_items:
        # Link video asal komentar; nama field bisa berbeda, jadi dicoba berurutan
        url = c.get("input") or c.get("submittedVideoUrl") or c.get("videoWebUrl")
        if url not in peta_url:   # abaikan komentar dari video yang tidak dipilih
            continue
        tempat, vid = peta_url[url]
        if c.get("error"):        # video dihapus/privat/dibatasi -> catat sebagai gagal
            gagal.append((tempat, url, c.get("errorCode")))
            continue
        # "**c" membuka seluruh isi dictionary c, jadi baris lengkap memuat semua field asli
        baris_mentah.append({"Tempat Wisata": tempat, "Video ID": vid, **c})
        baris_komentar.append({
            "Tempat Wisata": tempat,
            "Video ID": vid,
            "Link Video": url,
            "Username Komentar": c.get("uniqueId"),
            "Nama Tampilan": c.get("nickName"),
            "Isi Komentar": c.get("text"),
            "Like Komentar": c.get("diggCount"),
            "Jumlah Balasan": c.get("replyCommentTotal"),
            "Waktu Komentar": waktu(c.get("createTimeISO")),
            "Bahasa": c.get("commentLanguage"),
        })

    #  Simpan Excel 
    try:
        # Tulis 4 sheet ke satu file Excel. index=False = tanpa kolom nomor baris.
        with pd.ExcelWriter(output_file, engine="openpyxl") as w:
            bersihkan_df(pd.DataFrame(baris_video)).to_excel(w, sheet_name="Video", index=False)
            bersihkan_df(pd.DataFrame(baris_komentar)).to_excel(w, sheet_name="Komentar", index=False)
            bersihkan_df(pd.DataFrame(kandidat_rows)).to_excel(w, sheet_name="Semua Kandidat", index=False)
            bersihkan_df(rata(baris_mentah)).to_excel(w, sheet_name="Komentar Lengkap", index=False)
    except PermissionError:   # biasanya karena file Excel sedang terbuka
        sys.exit(f"Tutup dulu file Excel {output_file}, lalu jalankan lagi "
                 f"(hasil Apify aman di cache, tidak akan ditagih ulang).")

    print(f"Selesai. {len(baris_video)} video & {len(baris_komentar)} komentar disimpan di:\n  {output_file}")

    # --- Laporan masalah di akhir ---
    if kurang:   # tempat yang videonya kurang dari target
        print("\nTempat dengan video kurang dari target (akun berbeda tidak cukup):")
        for tempat, n, total in kurang:
            print(f"  - {tempat}: {n}/{VIDEO_PER_TEMPAT} (kandidat tersedia: {total})")
        print("  Saran: naikkan KANDIDAT_PER_TEMPAT, atau isi TAMBAHAN_KEYWORD agar pencarian lebih tepat.")
    if gagal:    # video yang komentarnya gagal diambil
        print(f"\n{len(gagal)} video gagal diambil komentarnya (dihapus/privat/dibatasi):")
        for tempat, url, kode in gagal:
            print(f"  - {tempat}: {url} ({kode})")
    if MODE_UJI:   # pengingat jika masih dalam mode uji
        print("\nMODE UJI aktif. Jika hasilnya sudah benar, ubah MODE_UJI = False lalu jalankan lagi "
              "(hasil uji di cache dipakai ulang, tidak ditagih lagi).")


# Bagian ini hanya menjalankan main() jika file dijalankan langsung
# (python scrap_tiktok.py), bukan saat di-import dari file lain.
if __name__ == "__main__":
    main()