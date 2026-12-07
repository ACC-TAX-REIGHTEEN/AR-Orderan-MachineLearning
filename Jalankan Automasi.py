import subprocess
import sys
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
DIR_DAPUR = BASE_DIR / "Dapur"
DIR_ML = BASE_DIR / "ML"

FILE_WAJIB = {
    DIR_DAPUR: [
        "__init__.py",
        "0_DownloaderData.py",
        "0_HDownloaderData.py",
        "1_CopyData.py",
        "2_AdjDateFormat.py",
        "3_InjectDataToSS.py",
        "config.conf",
        "credentials.json",
    ],
    DIR_ML: [
        "Hasil_Latihan_temp.xlsx",
        "LookupData.py",
        "TrainingModel.py",
        "TheTrainningData.xlsx",
    ],
}

ALUR_EKSEKUSI = [
    {"script": "0_DownloaderData.py", "cwd": DIR_DAPUR, "check": True},
    {"script": "0_HDownloaderData.py", "cwd": DIR_DAPUR, "check": True},
    {"script": "1_CopyData.py", "cwd": DIR_DAPUR, "check": True},
    {"script": "2_AdjDateFormat.py", "cwd": DIR_DAPUR, "check": True},
    {
        "script": "3_InjectDataToSS.py",
        "cwd": DIR_DAPUR,
        "check": False,
        "catatan": "Jika script ini berjalan terus dalam loop, tekan Ctrl+C untuk menghentikan.",
    },
]

def verifikasi_struktur() -> bool:
    print("--> Memeriksa kelengkapan struktur direktori dan file...")
    lengkap = True

    for folder, daftar_file in FILE_WAJIB.items():
        if not folder.is_dir():
            print(f"--> Folder '{folder.name}' tidak ditemukan di: {folder}")
            lengkap = False
            continue

        for file_name in daftar_file:
            path_file = folder / file_name
            if not path_file.is_file():
                print(f"--> File '{file_name}' TIDAK ditemukan di dalam folder '{folder.name}'.")
                lengkap = False

    return lengkap

def jalankan_tahap(tahap: dict) -> None:
    script = tahap["script"]
    cwd = tahap["cwd"]
    check = tahap.get("check", True)
    catatan = tahap.get("catatan")

    print(f"--> Memulai eksekusi '{script}' di folder '{cwd.name}'...")
    if catatan:
        print(f"--> Catatan: {catatan}")

    subprocess.run([sys.executable, script], cwd=cwd, check=check)
    print(f"--> Eksekusi '{script}' selesai dijalankan.")

def jalankan_otomatisasi() -> None:
    print("--> Memulai proses automasi...")

    if not verifikasi_struktur():
        print("--> Persyaratan file/folder belum terpenuhi.")
        print("--> Harap lengkapi file yang kurang sebelum melanjutkan.")
        input("--> Tekan Enter untuk keluar...")
        return

    print("--> Semua folder dan file terverifikasi lengkap.")

    try:
        for tahap in ALUR_EKSEKUSI:
            jalankan_tahap(tahap)

        print("--> Seluruh proses automasi selesai dijalankan dengan sukses.")

    except subprocess.CalledProcessError as err:
        print(f"--> Terjadi kesalahan saat menjalankan script: {err}")
    except KeyboardInterrupt:
        print("--> Eksekusi dihentikan oleh pengguna (Ctrl+C).")
    except Exception as e:
        print(f"--> Terjadi kesalahan sistem: {e}")
    finally:
        input("--> Tekan Enter untuk keluar...")

if __name__ == "__main__":
    jalankan_otomatisasi()