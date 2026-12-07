from __future__ import annotations

import argparse
import calendar
import base64
import datetime as dt
from datetime import datetime
import json
import logging
import os
from pathlib import Path
import platform
import shutil
import subprocess
import sys
import threading
import traceback
from typing import Any, Callable, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import requests

# ==============================================================================
# SABİTLER VE VARSAYILAN AYARLAR
# ==============================================================================
UYGULAMA_ADI = "TCMB Çoklu Excel Döviz Kuru Güncelleme Sistemi"
UYGULAMA_SURUMU = "3.2.0"
GOREV_ADI = "TCMB_Coklu_Excel_Doviz_Guncelleyici"
SAYFA_ADI = "DÖVİZ KURLARI"
VARSAYILAN_BASLANGIC_TARIHI = "01-07-2025"
KUR_ESLESME_TOLERANSI = 0.0001

EVDS_SERILER = "TP.DK.USD.A-TP.DK.USD.S-TP.DK.EUR.A-TP.DK.EUR.S"
EVDS_URL_SABLONU = (
    "https://evds3.tcmb.gov.tr/igmevdsms-dis/"
    "series={seriler}&startDate={baslangic_tarihi}&endDate={bitis_tarihi}&type=json"
)

TABLO_BASLIKLARI = [
    "Tarih",
    "USD Alış (TL)",
    "USD Satış (TL)",
    "EUR Alış (TL)",
    "EUR Satış (TL)",
]

KUR_SUTUNLARI = [
    "USD Alış (TL)",
    "USD Satış (TL)",
    "EUR Alış (TL)",
    "EUR Satış (TL)",
]

API_KUR_ALANLARI = {
    "TP_DK_USD_A": "USD Alış (TL)",
    "TP_DK_USD_S": "USD Satış (TL)",
    "TP_DK_EUR_A": "EUR Alış (TL)",
    "TP_DK_EUR_S": "EUR Satış (TL)",
}



def uygulama_dizini_getir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


UYGULAMA_DIZINI = uygulama_dizini_getir()
CONFIG_DOSYASI = UYGULAMA_DIZINI / "config.json"
LOG_DOSYASI = UYGULAMA_DIZINI / "islem_raporu.log"
GECMIS_DOSYASI = UYGULAMA_DIZINI / "islem_gecmisi.json"
KILIT_DOSYASI = UYGULAMA_DIZINI / ".doviz_guncelleme.lock"
GOREV_XML_DOSYASI = UYGULAMA_DIZINI / "gorev_zamanlayici.xml"


# ==============================================================================
# 1. GÜVENLİ API ANAHTARI VE YAPILANDIRMA YÖNETİCİSİ
# ==============================================================================
class GuvenliAnahtarYoneticisi:
    _MASK_SALT = b"TCMB_EVDS_KUR_SISTEMI_2026_KEY_GUARD"

    @classmethod
    def sifrele(cls, acik_anahtar: str) -> str:
        if not acik_anahtar:
            return ""
        veri = acik_anahtar.strip().encode("utf-8")
        karisik = bytes(b ^ cls._MASK_SALT[i % len(cls._MASK_SALT)] for i, b in enumerate(veri))
        return "ENC1:" + base64.urlsafe_b64encode(karisik).decode("ascii")

    @classmethod
    def coz(cls, kodlanmis_deger: str) -> str:
        if not kodlanmis_deger:
            return ""
        kodlanmis_deger = kodlanmis_deger.strip()
        if not kodlanmis_deger.startswith("ENC1:"):
            return kodlanmis_deger
        try:
            ham = base64.urlsafe_b64decode(kodlanmis_deger[5:].encode("ascii"))
            cozulmus = bytes(b ^ cls._MASK_SALT[i % len(cls._MASK_SALT)] for i, b in enumerate(ham))
            return cozulmus.decode("utf-8")
        except Exception:
            return ""

    @classmethod
    def env_dosyasindan_oku(cls, env_yolu: Optional[Path] = None) -> str:
        ortam_anahtari = os.environ.get("TCMB_EVDS_API_KEY", "").strip()
        if ortam_anahtari:
            return ortam_anahtari
        hedef_env = env_yolu or (UYGULAMA_DIZINI / ".env")
        if hedef_env.exists():
            try:
                for satir in hedef_env.read_text(encoding="utf-8").splitlines():
                    satir = satir.strip()
                    if not satir or satir.startswith("#") or "=" not in satir:
                        continue
                    anahtar, deger = satir.split("=", 1)
                    if anahtar.strip() in ("TCMB_EVDS_API_KEY", "API_KEY", "EVDS_API_KEY"):
                        return deger.strip().strip('"').strip("'")
            except Exception:
                pass
        return ""


class YapilandirmaYoneticisi:
    _VARSAYILAN_KODLU_ANAHTAR = "ENC1:NS0fKG00DzI4KQ=="

    def __init__(self, config_yolu: Path = CONFIG_DOSYASI):
        self.config_yolu = Path(config_yolu)
        self.veri: Dict[str, Any] = self._varsayilan_yapilandirma()
        self.yukle()

    def _varsayilan_yapilandirma(self) -> Dict[str, Any]:
        return {
            "uygulama_surumu": UYGULAMA_SURUMU,
            "api_key_encrypted": self._VARSAYILAN_KODLU_ANAHTAR,
            "baslangic_tarihi": VARSAYILAN_BASLANGIC_TARIHI,
            "ilk_calistirma_kur_kontrolu_yapildi": False,
            "excel_dosyalari": [],
            "otomasyon": {
                "aktif": False,
                "calisma_saati": "16:00",
                "kacirilan_gorevi_calistir": True,
                "son_otomatik_calisma": None,
            },
            "son_islem": {
                "tarih_saat": None,
                "guncellenen_dosya_sayisi": 0,
                "basarisiz_dosya_sayisi": 0,
                "toplam_eklenen_tarih": 0,
                "toplam_guncellenen_tarih": 0,
                "toplam_uyusmazlik_sayisi": 0,
                "durum_ozeti": "Henüz güncelleme çalıştırılmadı.",
            },
        }

    def yukle(self) -> Dict[str, Any]:
        if self.config_yolu.exists():
            try:
                okunan = json.loads(self.config_yolu.read_text(encoding="utf-8"))
                varsayilan = self._varsayilan_yapilandirma()
                varsayilan.update(okunan)
                if "otomasyon" in okunan and isinstance(okunan["otomasyon"], dict):
                    varsayilan["otomasyon"] = {**self._varsayilan_yapilandirma()["otomasyon"], **okunan["otomasyon"]}
                if "son_islem" in okunan and isinstance(okunan["son_islem"], dict):
                    varsayilan["son_islem"] = {**self._varsayilan_yapilandirma()["son_islem"], **okunan["son_islem"]}
                if "api_key" in varsayilan and varsayilan["api_key"]:
                    varsayilan["api_key_encrypted"] = GuvenliAnahtarYoneticisi.sifrele(str(varsayilan.pop("api_key")))
                self.veri = varsayilan
                self.kaydet()
                return self.veri
            except Exception:
                pass
        self.veri = self._varsayilan_yapilandirma()
        self.kaydet()
        return self.veri

    def kaydet(self) -> None:
        self.config_yolu.parent.mkdir(parents=True, exist_ok=True)
        gecici_yol = self.config_yolu.with_suffix(".tmp")
        gecici_yol.write_text(json.dumps(self.veri, ensure_ascii=False, indent=4), encoding="utf-8")
        gecici_yol.replace(self.config_yolu)

    def sifirla(self) -> None:
        mevcut_kodlu_key = self.veri.get("api_key_encrypted", self._VARSAYILAN_KODLU_ANAHTAR)
        self.veri = self._varsayilan_yapilandirma()
        self.veri["api_key_encrypted"] = mevcut_kodlu_key
        self.kaydet()

    def api_anahtari_getir(self) -> str:
        env_key = GuvenliAnahtarYoneticisi.env_dosyasindan_oku()
        if env_key:
            return env_key
        kodlu = self.veri.get("api_key_encrypted", self._VARSAYILAN_KODLU_ANAHTAR)
        return GuvenliAnahtarYoneticisi.coz(kodlu)

    def api_anahtari_ayarla(self, yeni_anahtar: str) -> None:
        self.veri["api_key_encrypted"] = GuvenliAnahtarYoneticisi.sifrele(yeni_anahtar)
        self.kaydet()

    def excel_dosyalari_getir(self) -> List[Dict[str, Any]]:
        ham_liste = self.veri.get("excel_dosyalari", [])
        normalize_liste: List[Dict[str, Any]] = []
        degisiklik_var = False
        for oge in ham_liste:
            if isinstance(oge, str):
                normalize_liste.append({
                    "isim": os.path.basename(oge),
                    "yol": oge,
                    "eklenme_tarihi": datetime.now().strftime("%d.%m.%Y %H:%M:%S"),
                    "son_durum": "Bekliyor",
                })
                degisiklik_var = True
            elif isinstance(oge, dict) and "yol" in oge:
                normalize_liste.append({
                    "isim": oge.get("isim") or os.path.basename(oge["yol"]),
                    "yol": oge["yol"],
                    "eklenme_tarihi": oge.get("eklenme_tarihi", ""),
                    "son_durum": oge.get("son_durum", "Bekliyor"),
                })
        if degisiklik_var:
            self.veri["excel_dosyalari"] = normalize_liste
            self.kaydet()
        return normalize_liste

    def excel_dosyasi_ekle(self, dosya_yolu: str) -> Tuple[bool, str]:
        tam_yol = str(Path(dosya_yolu).resolve()) if os.path.exists(dosya_yolu) else str(dosya_yolu)
        mevcutlar = self.excel_dosyalari_getir()
        norm_hedef = os.path.normcase(os.path.normpath(tam_yol))
        for oge in mevcutlar:
            if os.path.normcase(os.path.normpath(oge["yol"])) == norm_hedef:
                return False, f"'{os.path.basename(tam_yol)}' zaten listede mevcut."
        mevcutlar.append({
            "isim": os.path.basename(tam_yol),
            "yol": tam_yol,
            "eklenme_tarihi": datetime.now().strftime("%d.%m.%Y %H:%M:%S"),
            "son_durum": "Eklendi",
        })
        self.veri["excel_dosyalari"] = mevcutlar
        self.kaydet()
        return True, f"'{os.path.basename(tam_yol)}' listeye eklendi."

    def excel_dosyasi_kaldir(self, dosya_yolu: str) -> bool:
        mevcutlar = self.excel_dosyalari_getir()
        norm_hedef = os.path.normcase(os.path.normpath(dosya_yolu))
        yeni_liste = [oge for oge in mevcutlar if os.path.normcase(os.path.normpath(oge["yol"])) != norm_hedef]
        if len(yeni_liste) != len(mevcutlar):
            self.veri["excel_dosyalari"] = yeni_liste
            self.kaydet()
            return True
        return False

    def excel_dosya_yolu_guncelle(self, eski_yol: str, yeni_yol: str) -> bool:
        mevcutlar = self.excel_dosyalari_getir()
        norm_eski = os.path.normcase(os.path.normpath(eski_yol))
        for oge in mevcutlar:
            if os.path.normcase(os.path.normpath(oge["yol"])) == norm_eski:
                oge["yol"] = str(Path(yeni_yol).resolve())
                oge["isim"] = os.path.basename(oge["yol"])
                oge["son_durum"] = "Konumu Güncellendi"
                self.veri["excel_dosyalari"] = mevcutlar
                self.kaydet()
                return True
        return False

    def konumu_degisen_dosyalari_bul(self) -> List[Dict[str, Any]]:
        return [oge for oge in self.excel_dosyalari_getir() if not os.path.isfile(oge["yol"])]


# ==============================================================================
# 2. TEKİL ÇALIŞMA KİLİDİ VE LOG YÖNETİCİSİ
# ==============================================================================
class TekilCalismaKilidi:
    def __init__(self, kilit_dosyasi: Path = KILIT_DOSYASI):
        self.kilit_dosyasi = Path(kilit_dosyasi)
        self.kilit_alindi = False

    @staticmethod
    def _pid_aktif_mi(pid: int) -> bool:
        if pid <= 0:
            return False
        if platform.system() == "Windows":
            try:
                cikti = subprocess.check_output(
                    ["tasklist", "/FI", f"PID eq {pid}", "/NH"],
                    stderr=subprocess.DEVNULL,
                    creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                ).decode("utf-8", errors="ignore")
                return str(pid) in cikti
            except Exception:
                return False
        try:
            os.kill(pid, 0)
            return True
        except OSError:
            return False

    def __enter__(self) -> "TekilCalismaKilidi":
        if self.kilit_dosyasi.exists():
            try:
                icerik = json.loads(self.kilit_dosyasi.read_text(encoding="utf-8"))
                eski_pid = int(icerik.get("pid", -1))
                if eski_pid != os.getpid() and self._pid_aktif_mi(eski_pid):
                    self.kilit_alindi = False
                    return self
            except Exception:
                pass
        try:
            self.kilit_dosyasi.write_text(
                json.dumps({"pid": os.getpid(), "baslangic": datetime.now().strftime("%d.%m.%Y %H:%M:%S")}),
                encoding="utf-8",
            )
            self.kilit_alindi = True
        except Exception:
            self.kilit_alindi = False
        return self

    def __exit__(self, exc_type, exc_val, exc_tb) -> None:
        if self.kilit_alindi:
            try:
                if self.kilit_dosyasi.exists():
                    self.kilit_dosyasi.unlink()
            except Exception:
                pass
            self.kilit_alindi = False


class IslemRaporlayici:
    def __init__(self, log_dosyasi: Path = LOG_DOSYASI, gecmis_dosyasi: Path = GECMIS_DOSYASI):
        self.log_dosyasi = Path(log_dosyasi)
        self.gecmis_dosyasi = Path(gecmis_dosyasi)
        self.log_dosyasi.parent.mkdir(parents=True, exist_ok=True)
        self.logger = logging.getLogger("DovizGuncelleyici")
        self.logger.setLevel(logging.INFO)
        if not self.logger.handlers:
            fh = logging.FileHandler(self.log_dosyasi, encoding="utf-8")
            fh.setFormatter(logging.Formatter("[%(asctime)s] [%(levelname)s] %(message)s", datefmt="%d.%m.%Y %H:%M:%S"))
            self.logger.addHandler(fh)

    def bilgi(self, mesaj: str) -> None:
        self.logger.info(mesaj)

    def uyari(self, mesaj: str) -> None:
        self.logger.warning(mesaj)

    def hata(self, mesaj: str) -> None:
        self.logger.error(mesaj)

    def dosya_raporu_kaydet(self, rapor: Dict[str, Any]) -> None:
        log_satiri = (
            f"DOSYA: {rapor.get('dosya_yolu')} | SONUÇ: {rapor.get('sonuc')} | "
            f"YENİ TARİH: {rapor.get('eklenen_tarih_sayisi', 0)} | "
            f"DÜZELTİLEN SATIR: {rapor.get('guncellenen_yayinlanmadi_sayisi', 0)} | "
            f"DOĞRULANAN API GÖZLEMİ: {rapor.get('dogrulanan_api_tarih_sayisi', 0)} | "
            f"DETAY: {rapor.get('hata_aciklamasi', '-')} | ZAMAN: {rapor.get('tarih_saat')}"
        )
        if rapor.get("sonuc") == "BAŞARILI":
            self.logger.info(log_satiri)
        else:
            self.logger.error(log_satiri)
        try:
            gecmis = json.loads(self.gecmis_dosyasi.read_text(encoding="utf-8")) if self.gecmis_dosyasi.exists() else []
            gecmis.append(rapor)
            self.gecmis_dosyasi.write_text(json.dumps(gecmis[-500:], ensure_ascii=False, indent=2), encoding="utf-8")
        except Exception:
            pass


# ==============================================================================
# 3. TARİH AYRIŞTIRMA VE DOĞRULAMA YARDIMCISI
# ==============================================================================
class TarihYardimcisi:
    @staticmethod
    def api_tarihini_ayristir(ham_tarih_str: str) -> dt.date:
        temiz = str(ham_tarih_str).strip()
        parcalar = temiz.replace(".", "-").replace("/", "-").split("-")
        if len(parcalar) != 3:
            raise ValueError(f"Geçersiz API tarih formatı: '{ham_tarih_str}'")
        if len(parcalar[0]) == 4:
            yil, ay, gun = int(parcalar[0]), int(parcalar[1]), int(parcalar[2])
        else:
            gun, ay, yil = int(parcalar[0]), int(parcalar[1]), int(parcalar[2])
        tarih_obj = dt.date(yil, ay, gun)
        if len(parcalar[0]) != 4:
            beklenen_ham = f"{gun:02d}-{ay:02d}-{yil:04d}"
            gelen_norm = f"{int(parcalar[0]):02d}-{int(parcalar[1]):02d}-{int(parcalar[2]):04d}"
            if beklenen_ham != gelen_norm:
                raise ValueError(f"Tarih dönüşümünde gün/ay uyuşmazlığı: {ham_tarih_str} != {beklenen_ham}")
        return tarih_obj

    @staticmethod
    def excel_tarihini_ayristir(hucre_degeri: Any) -> Optional[dt.date]:
        if hucre_degeri is None:
            return None
        if isinstance(hucre_degeri, datetime):
            return hucre_degeri.date()
        if isinstance(hucre_degeri, dt.date):
            return hucre_degeri
        metin = str(hucre_degeri).strip()
        if not metin:
            return None
        metin_tarih = metin.split(" ")[0].strip()
        parcalar = metin_tarih.replace(".", "-").replace("/", "-").split("-")
        if len(parcalar) == 3:
            try:
                if len(parcalar[0]) == 4:
                    yil, ay, gun = int(parcalar[0]), int(parcalar[1]), int(parcalar[2])
                else:
                    gun, ay, yil = int(parcalar[0]), int(parcalar[1]), int(parcalar[2])
                return dt.date(yil, ay, gun)
            except ValueError:
                return None
        return None

    @staticmethod
    def excel_formatina_cevir(tarih_obj: dt.date) -> str:
        return f"{tarih_obj.day:02d}.{tarih_obj.month:02d}.{tarih_obj.year:04d}"

    @staticmethod
    def evds_formatina_cevir(tarih_str: str) -> str:
        tarih_obj = TarihYardimcisi.api_tarihini_ayristir(tarih_str)
        return f"{tarih_obj.day:02d}-{tarih_obj.month:02d}-{tarih_obj.year:04d}"


# ==============================================================================
# 4. TCMB EVDS API SERVİSİ (Gerçek Gözlem Tarihi & Doğrulama Katmanı)
# ==============================================================================
class EVDSServisi:
    def __init__(self, api_key: str, baslangic_tarihi: str = VARSAYILAN_BASLANGIC_TARIHI):
        self.api_key = api_key
        self.baslangic_tarihi = baslangic_tarihi
        self.son_ham_api_gozlemleri: Dict[str, Dict[str, Any]] = {}

    @staticmethod
    def _kur_degeri_ayristir(ham_deger: Any) -> Optional[float]:
        if ham_deger is None:
            return None
        metin = str(ham_deger).strip()
        if not metin or metin.lower() in ("null", "none", "nan", "nd", "-"):
            return None
        try:
            val = float(metin.replace(",", "."))
            return val if val > 0 else None
        except (ValueError, TypeError):
            return None

    def kurlari_cek(
        self,
        bitis_tarihi: Optional[str] = None,
        calisma_zamani: Optional[datetime] = None,
        ham_veri_override: Optional[List[Dict[str, Any]]] = None,
    ) -> pd.DataFrame:
        simdi = calisma_zamani or datetime.now()
        if bitis_tarihi is None:
            bitis_tarihi = simdi.strftime("%d-%m-%Y")

        if ham_veri_override is not None:
            items = ham_veri_override
        else:
            if not self.api_key:
                raise ValueError("TCMB EVDS API anahtarı tanımlı değil.")
            headers = {"key": self.api_key}
            url = EVDS_URL_SABLONU.format(
                seriler=EVDS_SERILER,
                baslangic_tarihi=self.baslangic_tarihi,
                bitis_tarihi=bitis_tarihi,
            )
            response = requests.get(url, headers=headers, timeout=30)
            if response.status_code != 200:
                raise RuntimeError(f"TCMB EVDS API Hatası. HTTP Kodu: {response.status_code}")
            veri = response.json()
            if "items" not in veri:
                raise RuntimeError("TCMB EVDS API yanıtında 'items' verisi bulunamadı.")
            items = veri["items"]

        ham_gozlemler_by_date: Dict[dt.date, Dict[str, Optional[float]]] = {}
        ham_gecerli_gozlemler_by_str: Dict[str, Dict[str, Any]] = {}

        for item in items:
            if not isinstance(item, dict) or "Tarih" not in item:
                continue
            ham_tarih_str = str(item["Tarih"]).strip()
            if not ham_tarih_str:
                continue

            tarih_obj = TarihYardimcisi.api_tarihini_ayristir(ham_tarih_str)
            excel_tarih_str = TarihYardimcisi.excel_formatina_cevir(tarih_obj)

            satir_kurlari: Dict[str, Optional[float]] = {}
            for api_kodu, excel_basligi in API_KUR_ALANLARI.items():
                satir_kurlari[excel_basligi] = self._kur_degeri_ayristir(item.get(api_kodu))

            ham_gozlemler_by_date[tarih_obj] = satir_kurlari

            if all(satir_kurlari[k] is not None for k in KUR_SUTUNLARI):
                ham_gecerli_gozlemler_by_str[excel_tarih_str] = {
                    "ham_api_tarihi": ham_tarih_str,
                    "excel_tarihi": excel_tarih_str,
                    "tarih_obj": tarih_obj,
                    "USD Alış (TL)": float(satir_kurlari["USD Alış (TL)"]),  # type: ignore[arg-type]
                    "USD Satış (TL)": float(satir_kurlari["USD Satış (TL)"]),  # type: ignore[arg-type]
                    "EUR Alış (TL)": float(satir_kurlari["EUR Alış (TL)"]),  # type: ignore[arg-type]
                    "EUR Satış (TL)": float(satir_kurlari["EUR Satış (TL)"]),  # type: ignore[arg-type]
                }

        self.son_ham_api_gozlemleri = ham_gecerli_gozlemler_by_str
        if not ham_gecerli_gozlemler_by_str:
            raise RuntimeError("TCMB EVDS API'den geçerli hiçbir döviz kuru gözlemi dönmedi.")

        baslangic_dt = TarihYardimcisi.api_tarihini_ayristir(self.baslangic_tarihi)
        istenen_bitis_dt = TarihYardimcisi.api_tarihini_ayristir(bitis_tarihi)
        son_yayinlanan_dt = max(b["tarih_obj"] for b in ham_gecerli_gozlemler_by_str.values())

        if son_yayinlanan_dt.weekday() == 4:
            cuma_bitis_dt = son_yayinlanan_dt + dt.timedelta(days=2)
            takvim_bitis_dt = max(istenen_bitis_dt, cuma_bitis_dt)
        else:
            takvim_bitis_dt = max(istenen_bitis_dt, son_yayinlanan_dt)

        satir_listesi: List[Dict[str, Any]] = []
        gun_sayaci = baslangic_dt
        while gun_sayaci <= takvim_bitis_dt:
            gozlem = ham_gozlemler_by_date.get(gun_sayaci, {})
            satir_listesi.append({
                "Tarih_DT": gun_sayaci,
                "Tarih": TarihYardimcisi.excel_formatina_cevir(gun_sayaci),
                "USD Alış (TL)": gozlem.get("USD Alış (TL)"),
                "USD Satış (TL)": gozlem.get("USD Satış (TL)"),
                "EUR Alış (TL)": gozlem.get("EUR Alış (TL)"),
                "EUR Satış (TL)": gozlem.get("EUR Satış (TL)"),
            })
            gun_sayaci += dt.timedelta(days=1)

        df_tam_kurlar = pd.DataFrame(satir_listesi)
        for col in KUR_SUTUNLARI:
            df_tam_kurlar[col] = pd.to_numeric(df_tam_kurlar[col], errors="coerce")

        # Hafta sonu ve resmi tatillerde önceki geçerli kurun kullanılması (ffill)
        df_tam_kurlar[KUR_SUTUNLARI] = df_tam_kurlar[KUR_SUTUNLARI].ffill().bfill()

        # Ham API gözlemleri ile tablo satırlarını birebir doğrula
        self._ham_api_ve_tablo_eslesmesini_dogrula(df_tam_kurlar)

        # Büyükten küçüğe (en güncel tarih en üstte) sırala
        df_tam_kurlar.sort_values(by="Tarih_DT", ascending=True, inplace=True)
        df_tam_kurlar.reset_index(drop=True, inplace=True)
        return df_tam_kurlar[TABLO_BASLIKLARI].copy()

    def _ham_api_ve_tablo_eslesmesini_dogrula(self, df_tablo: pd.DataFrame) -> None:
        tablo_haritasi = {row["Tarih"]: row for _, row in df_tablo.iterrows()}
        for excel_tarih_str, api_kaydi in self.son_ham_api_gozlemleri.items():
            if excel_tarih_str not in tablo_haritasi:
                raise AssertionError(f"API tarihi ({excel_tarih_str}) tabloda bulunamadı!")
            tablo_satiri = tablo_haritasi[excel_tarih_str]
            for sutun in KUR_SUTUNLARI:
                if abs(float(api_kaydi[sutun]) - float(tablo_satiri[sutun])) > 1e-6:
                    raise AssertionError(f"Tarih-Kur uyuşmazlığı: {excel_tarih_str} {sutun}")


# ==============================================================================
# 5. ÇOKLU EXCEL GÜNCELLEYİCİ (MergedCell Korumalı & Büyükten Küçüğe Sıralamalı)
# ==============================================================================
class ExcelGuncelleyici:
    @staticmethod
    def _tablo_alanindaki_birlesik_hucreleri_coz(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
        """
        DÖVİZ KURLARI sayfasında tablo sütunları (A..F / 1..6) içinde yer alan
        birleştirilmiş hücreleri (MergedCell) çözer. Böylece openpyxl
        "AttributeError: 'MergedCell' object attribute 'value' is read-only"
        hatası kesin olarak önlenir.
        """
        toplam_sutun = len(TABLO_BASLIKLARI)
        cozulecekler = [
            str(rng.coord)
            for rng in list(ws.merged_cells.ranges)
            if rng.min_col <= toplam_sutun
        ]
        for coord_str in cozulecekler:
            try:
                ws.unmerge_cells(coord_str)
            except Exception:
                pass

    @classmethod
    def _guvenli_hucre_yaz(
        cls,
        ws: openpyxl.worksheet.worksheet.Worksheet,
        row: int,
        col: int,
        value: Any,
    ) -> openpyxl.cell.cell.Cell:
        """
        Hücrenin MergedCell olup olmadığını kontrol eder; eğer MergedCell ise
        ilgili birleşik aralığı çözüp değeri güvenli şekilde yazar.
        """
        hucre = ws.cell(row=row, column=col)
        if isinstance(hucre, MergedCell):
            for rng in list(ws.merged_cells.ranges):
                if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
                    ws.unmerge_cells(str(rng.coord))
            hucre = ws.cell(row=row, column=col)
        hucre.value = value
        return hucre

    @classmethod
    def _bicimlendirme_uygula(cls, ws: openpyxl.worksheet.worksheet.Worksheet, veri_satir_sayisi: int) -> None:
        cls._tablo_alanindaki_birlesik_hucreleri_coz(ws)

        ince_siyah = Border(
            left=Side(style="thin", color="000000"),
            right=Side(style="thin", color="000000"),
            top=Side(style="thin", color="000000"),
            bottom=Side(style="thin", color="000000"),
        )
        baslik_dolgu = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        genel_font = Font(name="Times New Roman", size=12)
        baslik_font = Font(name="Times New Roman", size=12, color="FFFFFF", bold=True)
        orta_hiza = Alignment(horizontal="center", vertical="center")

        son_tablo_satiri = max(1, veri_satir_sayisi + 1)
        toplam_sutun = len(TABLO_BASLIKLARI)

        for c, baslik in enumerate(TABLO_BASLIKLARI, start=1):
            hucre = cls._guvenli_hucre_yaz(ws, 1, c, baslik)
            hucre.border = ince_siyah
            hucre.fill = baslik_dolgu
            hucre.font = baslik_font
            hucre.alignment = orta_hiza

        for r in range(2, son_tablo_satiri + 1):
            for c in range(1, toplam_sutun + 1):
                hucre = ws.cell(row=r, column=c)
                if isinstance(hucre, MergedCell):
                    hucre = cls._guvenli_hucre_yaz(ws, r, c, None)
                hucre.border = ince_siyah
                hucre.font = genel_font
                hucre.alignment = orta_hiza
                if c == 1:
                    hucre.number_format = "dd.mm.yyyy"
                elif 2 <= c <= 5 and hucre.value not in (None, ""):
                    try:
                        hucre.value = float(hucre.value)
                        hucre.number_format = "#,##0.0000"
                    except (ValueError, TypeError):
                        pass

        for c in range(1, toplam_sutun + 1):
            harf = get_column_letter(c)
            mevcut_genislik = ws.column_dimensions[harf].width
            if not mevcut_genislik or mevcut_genislik < 15:
                ws.column_dimensions[harf].width = 16

        ws.auto_filter.ref = f"A1:{get_column_letter(toplam_sutun)}{son_tablo_satiri}"
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    @classmethod
    def _excel_yazim_sonrasi_dogrula(
        cls,
        ws: openpyxl.worksheet.worksheet.Worksheet,
        veri_satir_sayisi: int,
        ham_api_gozlemleri: Dict[str, Dict[str, Any]],
    ) -> int:
        assert ws.cell(row=1, column=1).value == "Tarih", "Başlık satırı 1. satırda değil!"
        excel_haritasi: Dict[str, Dict[str, float]] = {}
        onceki_tarih_dt: Optional[dt.date] = None
        son_satir = veri_satir_sayisi + 1

        for r in range(2, son_satir + 1):
            hucre_tarih = ws.cell(row=r, column=1).value
            if hucre_tarih is None or str(hucre_tarih).strip() == "":
                continue
            t_dt = TarihYardimcisi.excel_tarihini_ayristir(hucre_tarih)
            if t_dt is None:
                raise AssertionError(f"Excel satır {r}'de geçersiz tarih: {hucre_tarih}")
            t_str = TarihYardimcisi.excel_formatina_cevir(t_dt)
            if not isinstance(hucre_tarih, (dt.date, datetime)):
                raise AssertionError(f"Satır {r} gerçek Excel tarihi (date) değil: {type(hucre_tarih)}")
            if t_str in excel_haritasi:
                raise AssertionError(f"Mükerrer tarih tespit edildi: {t_str}")
            if onceki_tarih_dt is not None and t_dt <= onceki_tarih_dt:
                raise AssertionError(f"Sıralama hatası: Satır {r} ({t_str}) büyükten küçüğe sıralı değil!")
            onceki_tarih_dt = t_dt

            excel_haritasi[t_str] = {
                sutun: float(ws.cell(row=r, column=idx).value)
                for idx, sutun in enumerate(KUR_SUTUNLARI, start=2)
                if ws.cell(row=r, column=idx).value not in (None, "")
            }

        dogrulanan_sayisi = 0
        for api_tarih_str, api_kaydi in ham_api_gozlemleri.items():
            if api_tarih_str not in excel_haritasi:
                raise AssertionError(f"API tarihi ({api_tarih_str}) Excel'de bulunamadı!")
            excel_kurlari = excel_haritasi[api_tarih_str]
            for sutun in KUR_SUTUNLARI:
                api_val = float(api_kaydi[sutun])
                xls_val = float(excel_kurlari.get(sutun, -1.0))
                if abs(api_val - xls_val) > KUR_ESLESME_TOLERANSI:
                    raise AssertionError(
                        f"Excel-API Kur Uyuşmazlığı! {api_tarih_str} {sutun}: API={api_val:.4f} != Excel={xls_val:.4f}"
                    )
            dogrulanan_sayisi += 1
        return dogrulanan_sayisi

    @classmethod
    def tek_dosya_guncelle(
        cls,
        dosya_yolu: str,
        df_kurlar: pd.DataFrame,
        ham_api_gozlemleri: Optional[Dict[str, Dict[str, Any]]] = None,
    ) -> Dict[str, Any]:
        islem_zamani = datetime.now().strftime("%d.%m.%Y %H:%M:%S")
        rapor: Dict[str, Any] = {
            "dosya_adi": os.path.basename(dosya_yolu),
            "dosya_yolu": dosya_yolu,
            "eklenen_tarih_sayisi": 0,
            "guncellenen_yayinlanmadi_sayisi": 0,
            "dogrulanan_api_tarih_sayisi": 0,
            "uyusmazlik_sayisi": 0,
            "uyusmazliklar": [],
            "sonuc": "BAŞARISIZ",
            "hata_aciklamasi": "",
            "tarih_saat": islem_zamani,
        }

        if not os.path.isfile(dosya_yolu):
            rapor["sonuc"] = "DOSYA BULUNAMADI"
            rapor["hata_aciklamasi"] = f"Dosya bulunamadı: {dosya_yolu}"
            return rapor

        try:
            uzanti = os.path.splitext(dosya_yolu)[1].lower()
            wb = openpyxl.load_workbook(dosya_yolu, keep_vba=(uzanti == ".xlsm"))
            mevcut_kayitlar_haritasi: Dict[dt.date, Dict[str, Any]] = {}

            if SAYFA_ADI in wb.sheetnames:
                ws = wb[SAYFA_ADI]
                # Önce A..F tablo alanındaki birleşik hücreleri (MergedCell) çöz
                cls._tablo_alanindaki_birlesik_hucreleri_coz(ws)

                for r in range(1, ws.max_row + 1):
                    t_dt = TarihYardimcisi.excel_tarihini_ayristir(ws.cell(row=r, column=1).value)
                    if t_dt is None:
                        continue
                    u_a = ws.cell(row=r, column=2).value
                    if t_dt in mevcut_kayitlar_haritasi and u_a in (None, ""):
                        continue
                    mevcut_kayitlar_haritasi[t_dt] = {
                        "Tarih_DT": t_dt,
                        "Tarih": TarihYardimcisi.excel_formatina_cevir(t_dt),
                        "USD Alış (TL)": u_a,
                        "USD Satış (TL)": ws.cell(row=r, column=3).value,
                        "EUR Alış (TL)": ws.cell(row=r, column=4).value,
                        "EUR Satış (TL)": ws.cell(row=r, column=5).value,
                    }
            else:
                ws = wb.create_sheet(SAYFA_ADI)

            eklenen_sayisi = 0
            guncellenen_sayisi = 0
            uyusmazliklar: List[Dict[str, Any]] = []
            api_tarih_seti = set()

            for _, row in df_kurlar.iterrows():
                t_dt = TarihYardimcisi.excel_tarihini_ayristir(row["Tarih"])
                if t_dt is None:
                    continue
                t_str = TarihYardimcisi.excel_formatina_cevir(t_dt)
                api_tarih_seti.add(t_dt)

                yeni_kayit = {
                    "Tarih_DT": t_dt,
                    "Tarih": t_str,
                    "USD Alış (TL)": float(row["USD Alış (TL)"]) if row["USD Alış (TL)"] not in (None, "") else "",
                    "USD Satış (TL)": float(row["USD Satış (TL)"]) if row["USD Satış (TL)"] not in (None, "") else "",
                    "EUR Alış (TL)": float(row["EUR Alış (TL)"]) if row["EUR Alış (TL)"] not in (None, "") else "",
                    "EUR Satış (TL)": float(row["EUR Satış (TL)"]) if row["EUR Satış (TL)"] not in (None, "") else "",
                }

                if t_dt not in mevcut_kayitlar_haritasi:
                    mevcut_kayitlar_haritasi[t_dt] = yeni_kayit
                    eklenen_sayisi += 1
                else:
                    eski_kayit = mevcut_kayitlar_haritasi[t_dt]
                    eski_bos_mu = eski_kayit["USD Alış (TL)"] in (None, "")
                    if eski_bos_mu and yeni_kayit["USD Alış (TL)"] != "":
                        mevcut_kayitlar_haritasi[t_dt] = yeni_kayit
                        guncellenen_sayisi += 1
                    elif yeni_kayit["USD Alış (TL)"] != "":
                        farklar = []
                        for sutun in KUR_SUTUNLARI:
                            try:
                                if abs(float(eski_kayit[sutun]) - float(yeni_kayit[sutun])) > KUR_ESLESME_TOLERANSI:
                                    farklar.append(f"{sutun}: {eski_kayit[sutun]} -> {yeni_kayit[sutun]}")
                            except (ValueError, TypeError):
                                farklar.append(f"{sutun}: {eski_kayit[sutun]} -> {yeni_kayit[sutun]}")
                        if farklar:
                            uyusmazliklar.append({"tarih": t_str, "farkli_sutunlar": farklar})
                            mevcut_kayitlar_haritasi[t_dt] = yeni_kayit
                            guncellenen_sayisi += 1

            for t_dt in [k for k, v in mevcut_kayitlar_haritasi.items() if k not in api_tarih_seti and v["USD Alış (TL)"] in (None, "")]:
                del mevcut_kayitlar_haritasi[t_dt]

            # Gerçek tarih değerleri üzerinden büyükten küçüğe (en güncel en üstte) sırala
            sirali_kayitlar = sorted(mevcut_kayitlar_haritasi.values(), key=lambda k: k["Tarih_DT"], reverse=False)

            eski_max_row = ws.max_row
            for idx, kayit in enumerate(sirali_kayitlar, start=2):
                cls._guvenli_hucre_yaz(ws, idx, 1, kayit["Tarih_DT"])
                cls._guvenli_hucre_yaz(ws, idx, 2, kayit["USD Alış (TL)"])
                cls._guvenli_hucre_yaz(ws, idx, 3, kayit["USD Satış (TL)"])
                cls._guvenli_hucre_yaz(ws, idx, 4, kayit["EUR Alış (TL)"])
                cls._guvenli_hucre_yaz(ws, idx, 5, kayit["EUR Satış (TL)"])

            yeni_max_row = len(sirali_kayitlar) + 1
            if eski_max_row > yeni_max_row:
                # Fazla satırlardaki A..F hücrelerini temizle ve mümkünse satırları sil
                for r_temiz in range(yeni_max_row + 1, eski_max_row + 1):
                    for c_temiz in range(1, len(TABLO_BASLIKLARI) + 1):
                        cls._guvenli_hucre_yaz(ws, r_temiz, c_temiz, None)
                try:
                    ws.delete_rows(yeni_max_row + 1, eski_max_row - yeni_max_row)
                except Exception:
                    pass

            if str(ws.cell(row=1, column=6).value or "").strip() == "Durum":
                for r_d in range(1, max(ws.max_row, len(sirali_kayitlar) + 1) + 1):
                    cls._guvenli_hucre_yaz(ws, r_d, 6, None)
            cls._bicimlendirme_uygula(ws, veri_satir_sayisi=len(sirali_kayitlar))
            dogrulanan_api_sayisi = cls._excel_yazim_sonrasi_dogrula(
                ws=ws,
                veri_satir_sayisi=len(sirali_kayitlar),
                ham_api_gozlemleri=ham_api_gozlemleri or {},
            )
            wb.save(dosya_yolu)

            rapor["eklenen_tarih_sayisi"] = int(eklenen_sayisi)
            rapor["guncellenen_yayinlanmadi_sayisi"] = int(guncellenen_sayisi)
            rapor["dogrulanan_api_tarih_sayisi"] = int(dogrulanan_api_sayisi)
            rapor["uyusmazlik_sayisi"] = len(uyusmazliklar)
            rapor["uyusmazliklar"] = uyusmazliklar
            rapor["sonuc"] = "BAŞARILI"
            rapor["hata_aciklamasi"] = (
                f"Büyükten küçüğe sıralandı ve {dogrulanan_api_sayisi} API gözlemi doğrulandı."
            )
            return rapor
        except PermissionError:
            rapor["sonuc"] = "HATA"
            rapor["hata_aciklamasi"] = "Dosya Excel'de açık olduğu için yazılamadı. Kapatıp tekrar deneyin."
            return rapor
        except Exception as exc:
            rapor["sonuc"] = "HATA"
            rapor["hata_aciklamasi"] = f"{type(exc).__name__}: {exc}"
            return rapor

    @classmethod
    def tum_dosyalari_guncelle(
        cls,
        yapilandirma: YapilandirmaYoneticisi,
        raporlayici: IslemRaporlayici,
        ilerleme_callback: Optional[Callable[[int, int, str], None]] = None,
        calisma_zamani: Optional[datetime] = None,
        ham_veri_override: Optional[List[Dict[str, Any]]] = None,
        baslangic_tarihi: Optional[str] = None,
        bitis_tarihi: Optional[str] = None,
    ) -> Dict[str, Any]:
        with TekilCalismaKilidi() as kilit:
            if not kilit.kilit_alindi:
                mesaj = "Şu anda devam eden başka bir güncelleme işlemi var."
                raporlayici.hata(mesaj)
                return {"basarili": False, "kilit_nedeniyle_iptal": True, "mesaj": mesaj, "dosya_raporlari": []}

            dosyalar = yapilandirma.excel_dosyalari_getir()
            if not dosyalar:
                mesaj = "Güncellenecek Excel dosyası bulunamadı. Lütfen önce listeye Excel dosyası ekleyin."
                raporlayici.bilgi(mesaj)
                return {"basarili": False, "mesaj": mesaj, "dosya_raporlari": []}

            if ilerleme_callback:
                ilerleme_callback(0, len(dosyalar), "TCMB EVDS API üzerinden döviz verileri çekiliyor...")

            try:
                secilen_baslangic = TarihYardimcisi.evds_formatina_cevir(
                    baslangic_tarihi or yapilandirma.veri.get("baslangic_tarihi", VARSAYILAN_BASLANGIC_TARIHI)
                )
                secilen_bitis = (
                    TarihYardimcisi.evds_formatina_cevir(bitis_tarihi)
                    if bitis_tarihi
                    else (calisma_zamani or datetime.now()).strftime("%d-%m-%Y")
                )
                yapilandirma.veri["baslangic_tarihi"] = secilen_baslangic
                yapilandirma.veri["son_secilen_bitis_tarihi"] = secilen_bitis
                yapilandirma.kaydet()

                servis = EVDSServisi(
                    api_key=yapilandirma.api_anahtari_getir(),
                    baslangic_tarihi=secilen_baslangic,
                )
                df_kurlar = servis.kurlari_cek(
                    bitis_tarihi=secilen_bitis,
                    calisma_zamani=calisma_zamani,
                    ham_veri_override=ham_veri_override,
                )
                ham_api_gozlemleri = servis.son_ham_api_gozlemleri
            except Exception as api_exc:
                hata_mesaji = f"TCMB EVDS API Hatası: {api_exc}"
                raporlayici.hata(hata_mesaji)
                return {"basarili": False, "mesaj": hata_mesaji, "dosya_raporlari": []}

            dosya_raporlari: List[Dict[str, Any]] = []
            basarili_sayisi, basarisiz_sayisi, toplam_eklenen, toplam_guncellenen, toplam_uyusmazlik = 0, 0, 0, 0, 0

            for idx, dosya_bilgisi in enumerate(dosyalar, start=1):
                yol, isim = dosya_bilgisi["yol"], dosya_bilgisi["isim"]
                if ilerleme_callback:
                    ilerleme_callback(idx - 1, len(dosyalar), f"İşleniyor ({idx}/{len(dosyalar)}): {isim}")

                rapor = cls.tek_dosya_guncelle(yol, df_kurlar, ham_api_gozlemleri=ham_api_gozlemleri)
                dosya_raporlari.append(rapor)
                raporlayici.dosya_raporu_kaydet(rapor)

                if rapor["sonuc"] == "BAŞARILI":
                    basarili_sayisi += 1
                    toplam_eklenen += rapor["eklenen_tarih_sayisi"]
                    toplam_guncellenen += rapor["guncellenen_yayinlanmadi_sayisi"]
                    toplam_uyusmazlik += rapor["uyusmazlik_sayisi"]
                    dosya_bilgisi["son_durum"] = f"Güncel (+{rapor['eklenen_tarih_sayisi']} yeni, {rapor['guncellenen_yayinlanmadi_sayisi']} düzeltildi)"
                else:
                    basarisiz_sayisi += 1
                    dosya_bilgisi["son_durum"] = f"Hata: {rapor['sonuc']}"

                if ilerleme_callback:
                    ilerleme_callback(idx, len(dosyalar), f"Tamamlandı ({idx}/{len(dosyalar)}): {isim}")

            bitis_zamani = (calisma_zamani or datetime.now()).strftime("%d.%m.%Y %H:%M:%S")
            ozet_mesaj = (
                f"Güncellenen: {basarili_sayisi} | Başarısız: {basarisiz_sayisi} | "
                f"Yeni Tarih: {toplam_eklenen} | Düzeltilen/Güncellenen: {toplam_guncellenen}"
            )
            yapilandirma.veri["ilk_calistirma_kur_kontrolu_yapildi"] = True
            yapilandirma.veri["excel_dosyalari"] = dosyalar
            yapilandirma.veri["son_islem"] = {
                "tarih_saat": bitis_zamani,
                "guncellenen_dosya_sayisi": basarili_sayisi,
                "basarisiz_dosya_sayisi": basarisiz_sayisi,
                "toplam_eklenen_tarih": toplam_eklenen,
                "toplam_guncellenen_tarih": toplam_guncellenen,
                "toplam_uyusmazlik_sayisi": toplam_uyusmazlik,
                "durum_ozeti": ozet_mesaj,
            }
            yapilandirma.kaydet()
            return {
                "basarili": True,
                "tarih_saat": bitis_zamani,
                "guncellenen_dosya_sayisi": basarili_sayisi,
                "basarisiz_dosya_sayisi": basarisiz_sayisi,
                "toplam_eklenen_tarih": toplam_eklenen,
                "toplam_guncellenen_tarih": toplam_guncellenen,
                "toplam_uyusmazlik_sayisi": toplam_uyusmazlik,
                "df_kurlar": df_kurlar,
                "mesaj": ozet_mesaj,
                "dosya_raporlari": dosya_raporlari,
            }


# ==============================================================================
# 6. GÜNLÜK OTOMASYON VE EXE PAKETLEME YÖNETİCİSİ
# ==============================================================================
class GorevZamanlayiciYoneticisi:
    @staticmethod
    def saat_gecerli_mi(saat_str: str) -> bool:
        try:
            parcalar = saat_str.strip().split(":")
            return len(parcalar) == 2 and 0 <= int(parcalar[0]) <= 23 and 0 <= int(parcalar[1]) <= 59
        except Exception:
            return False

    @staticmethod
    def sonraki_calisma_zamanini_hesapla(saat_str: str, aktif: bool = True) -> str:
        if not aktif:
            return "Devre Dışı"
        if not GorevZamanlayiciYoneticisi.saat_gecerli_mi(saat_str):
            return "Geçersiz Saat"
        saat, dakika = map(int, saat_str.strip().split(":"))
        simdi = datetime.now()
        hedef = simdi.replace(hour=saat, minute=dakika, second=0, microsecond=0)
        if hedef <= simdi:
            hedef += dt.timedelta(days=1)
        return hedef.strftime("%d.%m.%Y %H:%M")

    @classmethod
    def calistirilacak_komut_bilgisi(cls) -> Tuple[str, str]:
        if getattr(sys, "frozen", False):
            return str(Path(sys.executable).resolve()), "--auto"
        exe_dosyasi = UYGULAMA_DIZINI / "Doviz_Kur_Sistemi.exe"
        if exe_dosyasi.exists():
            return str(exe_dosyasi.resolve()), "--auto"
        python_exe = Path(sys.executable).resolve()
        pythonw_exe = python_exe.with_name("pythonw.exe")
        secilen_python = str(pythonw_exe if pythonw_exe.exists() else python_exe)
        return secilen_python, f'"{Path(__file__).resolve()}" --auto'

    @classmethod
    def gorev_xml_olustur(cls, saat_str: str, xml_yolu: Path = GOREV_XML_DOSYASI) -> Path:
        saat, dakika = map(int, saat_str.strip().split(":"))
        baslangic_iso = datetime.now().replace(hour=saat, minute=dakika, second=0, microsecond=0).strftime("%Y-%m-%dT%H:%M:%S")
        komut, argumanlar = cls.calistirilacak_komut_bilgisi()
        calisma_dizini = str(UYGULAMA_DIZINI)

        def _esc(m: str) -> str:
            return m.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")

        xml_icerik = f"""<?xml version="1.0" encoding="UTF-16"?>
<Task version="1.2" xmlns="http://schemas.microsoft.com/windows/2004/02/mit/task">
  <RegistrationInfo>
    <Description>TCMB EVDS Çoklu Excel Döviz Kuru Günlük Otomatik Güncelleme Görevi</Description>
    <URI>\\{GOREV_ADI}</URI>
  </RegistrationInfo>
  <Triggers>
    <CalendarTrigger>
      <StartBoundary>{baslangic_iso}</StartBoundary>
      <Enabled>true</Enabled>
      <ScheduleByDay><DaysInterval>1</DaysInterval></ScheduleByDay>
    </CalendarTrigger>
  </Triggers>
  <Principals>
    <Principal id="Author">
      <LogonType>InteractiveToken</LogonType>
      <RunLevel>LeastPrivilege</RunLevel>
    </Principal>
  </Principals>
  <Settings>
    <MultipleInstancesPolicy>IgnoreNew</MultipleInstancesPolicy>
    <DisallowStartIfOnBatteries>false</DisallowStartIfOnBatteries>
    <StopIfGoingOnBatteries>false</StopIfGoingOnBatteries>
    <AllowHardTerminate>true</AllowHardTerminate>
    <StartWhenAvailable>true</StartWhenAvailable>
    <RunOnlyIfNetworkAvailable>true</RunOnlyIfNetworkAvailable>
    <IdleSettings><StopOnIdleEnd>false</StopOnIdleEnd><RestartOnIdle>false</RestartOnIdle></IdleSettings>
    <AllowStartOnDemand>true</AllowStartOnDemand>
    <Enabled>true</Enabled>
    <Hidden>false</Hidden>
    <RunOnlyIfIdle>false</RunOnlyIfIdle>
    <WakeToRun>false</WakeToRun>
    <ExecutionTimeLimit>PT1H</ExecutionTimeLimit>
    <Priority>7</Priority>
  </Settings>
  <Actions Context="Author">
    <Exec>
      <Command>{_esc(komut)}</Command>
      <Arguments>{_esc(argumanlar)}</Arguments>
      <WorkingDirectory>{_esc(calisma_dizini)}</WorkingDirectory>
    </Exec>
  </Actions>
</Task>
"""
        xml_yolu.write_bytes(xml_icerik.encode("utf-16"))
        return xml_yolu

    @classmethod
    def otomasyonu_uygula(
        cls,
        aktif: bool,
        saat_str: str,
        yapilandirma: YapilandirmaYoneticisi,
        raporlayici: IslemRaporlayici,
    ) -> Tuple[bool, str]:
        if not cls.saat_gecerli_mi(saat_str):
            return False, "Lütfen geçerli bir saat girin (Örn: 16:00)."
        yapilandirma.veri["otomasyon"]["aktif"] = bool(aktif)
        yapilandirma.veri["otomasyon"]["calisma_saati"] = saat_str.strip()
        yapilandirma.kaydet()

        if aktif:
            xml_yolu = cls.gorev_xml_olustur(saat_str)
            if platform.system() == "Windows":
                try:
                    sonuc = subprocess.run(
                        ["schtasks", "/Create", "/TN", GOREV_ADI, "/XML", str(xml_yolu), "/F"],
                        capture_output=True,
                        text=True,
                        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                    )
                    if sonuc.returncode == 0:
                        mesaj = f"Günlük otomatik çalışma etkinleştirildi (Her gün saat {saat_str})."
                        raporlayici.bilgi(mesaj)
                        return True, mesaj
                    hata_metni = (sonuc.stderr or sonuc.stdout).strip()
                    return False, f"Görev Zamanlayıcı hatası: {hata_metni}"
                except Exception as exc:
                    return False, f"Görev Zamanlayıcı hatası: {exc}"
            return True, f"Günlük otomatik çalışma ({saat_str}) yapılandırıldı."
        else:
            if platform.system() == "Windows":
                try:
                    subprocess.run(
                        ["schtasks", "/Delete", "/TN", GOREV_ADI, "/F"],
                        capture_output=True,
                        text=True,
                        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                    )
                except Exception:
                    pass
            return True, "Günlük otomatik çalışma devre dışı bırakıldı."


def exe_paketi_olustur(raporlayici: Optional[IslemRaporlayici] = None) -> Tuple[bool, str]:
    try:
        betik_yolu = str(Path(__file__).resolve())
        hedef_exe = UYGULAMA_DIZINI / "Doviz_Kur_Sistemi.exe"
        print("[EXE OLUŞTURUCU] PyInstaller kontrol ediliyor...")
        kontrol = subprocess.run([sys.executable, "-m", "PyInstaller", "--version"], capture_output=True, text=True)
        if kontrol.returncode != 0:
            print("[EXE OLUŞTURUCU] PyInstaller kuruluyor...")
            kurulum = subprocess.run([sys.executable, "-m", "pip", "install", "pyinstaller"], capture_output=True, text=True)
            if kurulum.returncode != 0:
                return False, f"PyInstaller kurulamadı:\n{kurulum.stderr or kurulum.stdout}"

        print("[EXE OLUŞTURUCU] Doviz_Kur_Sistemi.exe derleniyor (bu işlem 30-60 saniye sürebilir)...")
        derleme = subprocess.run(
            [
                sys.executable,
                "-m",
                "PyInstaller",
                "--noconfirm",
                "--onefile",
                "--windowed",
                "--name",
                "Doviz_Kur_Sistemi",
                "--distpath",
                str(UYGULAMA_DIZINI),
                "--workpath",
                str(UYGULAMA_DIZINI / "build_tmp"),
                "--specpath",
                str(UYGULAMA_DIZINI / "build_tmp"),
                betik_yolu,
            ],
            capture_output=True,
            text=True,
        )
        shutil.rmtree(UYGULAMA_DIZINI / "build_tmp", ignore_errors=True)
        if derleme.returncode == 0 and hedef_exe.exists():
            mesaj = f"BAŞARILI! EXE dosyası oluşturuldu:\n{hedef_exe}"
            print(mesaj)
            if raporlayici:
                raporlayici.bilgi(mesaj)
            return True, mesaj
        return False, f"EXE derleme hatası:\n{derleme.stderr or derleme.stdout}"
    except Exception as exc:
        return False, f"EXE oluşturma istisnası: {exc}"


# ==============================================================================
# 7. MODERN MASAÜSTÜ KULLANICI ARAYÜZÜ (Tkinter / ttk)
# ==============================================================================
def masaustu_arayuzunu_baslat(
    yapilandirma: YapilandirmaYoneticisi,
    raporlayici: IslemRaporlayici,
) -> None:
    print("=" * 72)
    print(f"[BAŞLATILIYOR] {UYGULAMA_ADI} v{UYGULAMA_SURUMU}")
    print(f"[DİZİN] {UYGULAMA_DIZINI}")
    print("[DURUM] Masaüstü arayüzü (Tkinter penceresi) açılıyor...")
    print("=" * 72)

    import tkinter as tk
    from tkinter import filedialog, messagebox, simpledialog, ttk

    renk_arkaplan = "#F4F6F9"
    renk_kart = "#FFFFFF"
    renk_birincil = "#1F4E78"
    renk_birincil_koyu = "#163A59"
    renk_basari = "#1E7E34"
    renk_tehlike = "#C82333"
    renk_metin = "#1E293B"
    renk_ikincil_metin = "#64748B"

    root = tk.Tk()
    root.title(f"{UYGULAMA_ADI} v{UYGULAMA_SURUMU}")
    root.geometry("1040x760")
    root.minsize(920, 680)
    root.configure(bg=renk_arkaplan)

    root.deiconify()
    root.lift()
    root.attributes("-topmost", True)
    root.after(500, lambda: root.attributes("-topmost", False))
    root.focus_force()

    stil = ttk.Style()
    try:
        stil.theme_use("clam")
    except Exception:
        pass

    stil.configure("TFrame", background=renk_arkaplan)
    stil.configure("Card.TFrame", background=renk_kart, relief="flat")
    stil.configure("Card.TLabelframe", background=renk_kart, foreground=renk_birincil, font=("Segoe UI", 11, "bold"), padding=12)
    stil.configure("Card.TLabelframe.Label", background=renk_kart, foreground=renk_birincil, font=("Segoe UI", 11, "bold"))
    stil.configure("TLabel", background=renk_kart, foreground=renk_metin, font=("Segoe UI", 10))
    stil.configure("Muted.TLabel", background=renk_kart, foreground=renk_ikincil_metin, font=("Segoe UI", 9))
    stil.configure("Stat.TLabel", background=renk_kart, foreground=renk_birincil, font=("Segoe UI", 10, "bold"))
    stil.configure("Primary.TButton", background=renk_birincil, foreground="#FFFFFF", font=("Segoe UI", 10, "bold"), padding=(14, 7))
    stil.map("Primary.TButton", background=[("active", renk_birincil_koyu), ("disabled", "#94A3B8")])
    stil.configure("Success.TButton", background=renk_basari, foreground="#FFFFFF", font=("Segoe UI", 11, "bold"), padding=(18, 9))
    stil.map("Success.TButton", background=[("active", "#155724"), ("disabled", "#94A3B8")])
    stil.configure("Danger.TButton", background=renk_tehlike, foreground="#FFFFFF", font=("Segoe UI", 10, "bold"), padding=(12, 7))
    stil.map("Danger.TButton", background=[("active", "#A71D2A"), ("disabled", "#94A3B8")])
    stil.configure("Secondary.TButton", background="#E2E8F0", foreground=renk_metin, font=("Segoe UI", 9, "bold"), padding=(10, 6))
    stil.configure("Treeview", font=("Segoe UI", 9), rowheight=26, background="#FFFFFF", fieldbackground="#FFFFFF")
    stil.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"), background=renk_birincil, foreground="#FFFFFF")
    stil.map("Treeview.Heading", background=[("active", renk_birincil_koyu)])

    ust_banner = tk.Frame(root, bg=renk_birincil, height=64)
    ust_banner.pack(fill="x", side="top")

    baslik_sol = tk.Frame(ust_banner, bg=renk_birincil)
    baslik_sol.pack(side="left", padx=20, pady=10)
    tk.Label(
        baslik_sol,
        text="TCMB EVDS Çoklu Excel Döviz Kuru Güncelleme Sistemi",
        bg=renk_birincil,
        fg="#FFFFFF",
        font=("Segoe UI", 14, "bold"),
    ).pack(anchor="w")
    tk.Label(
        baslik_sol,
        text="Döviz (Forex) USD & EUR Alış/Satış | En Güncel Tarih En Üstte | Birleşik Hücre (MergedCell) Korumalı",
        bg=renk_birincil,
        fg="#CBD5E1",
        font=("Segoe UI", 9),
    ).pack(anchor="w")

    baslik_sag = tk.Frame(ust_banner, bg=renk_birincil)
    baslik_sag.pack(side="right", padx=20, pady=12)

    def exe_olustur_komutu() -> None:
        onay = messagebox.askyesno(
            "EXE Uygulaması Oluştur",
            "Bu Python ortamı kullanılarak klasörünüzde tek dosyalık 'Doviz_Kur_Sistemi.exe' oluşturulsun mu?\n\n"
            "(İşlem arka planda 30-60 saniye sürebilir.)",
            parent=root,
        )
        if not onay:
            return
        ilerleme_durum_var.set("Doviz_Kur_Sistemi.exe oluşturuluyor, lütfen bekleyin...")

        def arka_plan_exe() -> None:
            basarili, mesaj = exe_paketi_olustur(raporlayici)
            root.after(0, lambda: ilerleme_durum_var.set("EXE oluşturma tamamlandı." if basarili else "EXE oluşturma hatası."))
            root.after(
                0,
                lambda: (
                    messagebox.showinfo("EXE Oluşturuldu", mesaj, parent=root)
                    if basarili
                    else messagebox.showerror("EXE Hatası", mesaj, parent=root)
                ),
            )

        threading.Thread(target=arka_plan_exe, daemon=True).start()

    def api_anahtari_diyalog() -> None:
        mevcut = yapilandirma.api_anahtari_getir()
        maskeli = (mevcut[:3] + "***" + mevcut[-2:]) if len(mevcut) > 5 else "Tanımlı"
        yeni = simpledialog.askstring(
            "TCMB EVDS API Anahtarı",
            f"Mevcut Anahtar: {maskeli}\n\nYeni TCMB EVDS API Anahtarını girin:",
            parent=root,
        )
        if yeni is not None and yeni.strip():
            yapilandirma.api_anahtari_ayarla(yeni.strip())
            messagebox.showinfo("Başarılı", "API anahtarı güvenli biçimde kaydedildi.", parent=root)

    def json_sifirla_komutu() -> None:
        if messagebox.askyesno("JSON Sıfırla", "config.json dosya listesi sıfırlansın mı?", parent=root):
            yapilandirma.sifirla()
            dosya_listesini_yenile(uyari_goster=False)
            messagebox.showinfo("Sıfırlandı", "config.json başarıyla sıfırlandı.", parent=root)

    def log_dosyasini_ac() -> None:
        if not LOG_DOSYASI.exists():
            LOG_DOSYASI.write_text("", encoding="utf-8")
        if platform.system() == "Windows":
            os.startfile(str(LOG_DOSYASI))  # type: ignore[attr-defined]
        else:
            messagebox.showinfo("Log Dosyası", f"Log dosyası:\n{LOG_DOSYASI}", parent=root)

    ttk.Button(baslik_sag, text="EXE Oluştur (.exe)", style="Secondary.TButton", command=exe_olustur_komutu).pack(side="left", padx=4)
    ttk.Button(baslik_sag, text="JSON Sıfırla", style="Secondary.TButton", command=json_sifirla_komutu).pack(side="left", padx=4)
    ttk.Button(baslik_sag, text="API Anahtarı", style="Secondary.TButton", command=api_anahtari_diyalog).pack(side="left", padx=4)
    ttk.Button(baslik_sag, text="Log Aç", style="Secondary.TButton", command=log_dosyasini_ac).pack(side="left", padx=4)

    ana_cerceve = ttk.Frame(root, padding=16)
    ana_cerceve.pack(fill="both", expand=True)

    # 1. EXCEL DOSYALARIM
    dosyalar_frame = ttk.LabelFrame(ana_cerceve, text=" 1. Excel Dosyalarım ", style="Card.TLabelframe")
    dosyalar_frame.pack(fill="both", expand=True, pady=(0, 12))

    ust_buton_bar = ttk.Frame(dosyalar_frame, style="Card.TFrame")
    ust_buton_bar.pack(fill="x", pady=(0, 8))
    dosya_sayisi_var = tk.StringVar(value="Toplam Dosya Sayısı: 0")

    tablo_cerceve = ttk.Frame(dosyalar_frame, style="Card.TFrame")
    tablo_cerceve.pack(fill="both", expand=True)

    dosya_tablosu = ttk.Treeview(tablo_cerceve, columns=("isim", "yol", "durum"), show="headings", selectmode="extended", height=7)
    dosya_tablosu.heading("isim", text="Excel Dosya Adı")
    dosya_tablosu.heading("yol", text="Dosya Yolu (Tam Konum)")
    dosya_tablosu.heading("durum", text="Erişim / Güncelleme Durumu")
    dosya_tablosu.column("isim", width=220, anchor="w")
    dosya_tablosu.column("yol", width=500, anchor="w")
    dosya_tablosu.column("durum", width=240, anchor="center")

    kaydirma = ttk.Scrollbar(tablo_cerceve, orient="vertical", command=dosya_tablosu.yview)
    dosya_tablosu.configure(yscrollcommand=kaydirma.set)
    dosya_tablosu.pack(side="left", fill="both", expand=True)
    kaydirma.pack(side="right", fill="y")

    dosya_tablosu.tag_configure("eksik", foreground="#C82333")
    dosya_tablosu.tag_configure("normal", foreground="#1E293B")

    def dosya_listesini_yenile(uyari_goster: bool = False) -> None:
        for item in dosya_tablosu.get_children():
            dosya_tablosu.delete(item)
        dosyalar = yapilandirma.excel_dosyalari_getir()
        eksikler = []
        for oge in dosyalar:
            yol = oge["yol"]
            if not os.path.isfile(yol):
                dosya_tablosu.insert("", "end", values=(oge["isim"], yol, "BULUNAMADI (Konumu Değişmiş!)"), tags=("eksik",))
                eksikler.append(oge)
            else:
                dosya_tablosu.insert("", "end", values=(oge["isim"], yol, oge.get("son_durum", "Hazır")), tags=("normal",))
        dosya_sayisi_var.set(f"Toplam Dosya Sayısı: {len(dosyalar)}")

        if uyari_goster and eksikler:
            isimler = "\n".join(f"• {d['isim']} ({d['yol']})" for d in eksikler)
            if messagebox.askyesno("Dosya Konumu Uyarısı", f"Konumu değişen dosyalar:\n\n{isimler}\n\nYeni konumu seçmek ister misiniz?", parent=root):
                for eksik in eksikler:
                    yeni_yol = filedialog.askopenfilename(title=f"'{eksik['isim']}' Yeni Konumu", filetypes=[("Excel Dosyaları", "*.xlsx *.xlsm")], parent=root)
                    if yeni_yol:
                        yapilandirma.excel_dosya_yolu_guncelle(eksik["yol"], yeni_yol)
                dosya_listesini_yenile(uyari_goster=False)

    def excel_ekle_komutu() -> None:
        secilenler = filedialog.askopenfilenames(title="Excel Dosyalarını Seçin", filetypes=[("Excel Dosyaları", "*.xlsx *.xlsm")], parent=root)
        for yol in secilenler:
            yapilandirma.excel_dosyasi_ekle(yol)
        dosya_listesini_yenile(uyari_goster=False)

    def secili_dosyayi_kaldir_komutu() -> None:
        secili = dosya_tablosu.selection()
        if not secili:
            messagebox.showwarning("Uyarı", "Lütfen listeden kaldırılacak dosyayı seçin.", parent=root)
            return
        if messagebox.askyesno("Onay", f"Seçili {len(secili)} dosya listeden kaldırılsın mı?", parent=root):
            for item_id in secili:
                degerler = dosya_tablosu.item(item_id, "values")
                if degerler and len(degerler) >= 2:
                    yapilandirma.excel_dosyasi_kaldir(degerler[1])
            dosya_listesini_yenile(uyari_goster=False)

    ttk.Button(ust_buton_bar, text="+ Excel Ekle", style="Primary.TButton", command=excel_ekle_komutu).pack(side="left", padx=(0, 8))
    ttk.Button(ust_buton_bar, text="- Seçili Dosyayı Listeden Kaldır", style="Danger.TButton", command=secili_dosyayi_kaldir_komutu).pack(side="left", padx=(0, 8))
    ttk.Button(ust_buton_bar, text="Konumları Kontrol Et", style="Secondary.TButton", command=lambda: dosya_listesini_yenile(uyari_goster=True)).pack(side="left")
    ttk.Label(ust_buton_bar, textvariable=dosya_sayisi_var, style="Stat.TLabel").pack(side="right", padx=8)

    # 2. GÜNCELLEME & 3. OTOMASYON
    orta_cerceve = ttk.Frame(ana_cerceve)
    orta_cerceve.pack(fill="x", pady=(0, 12))

    guncelleme_frame = ttk.LabelFrame(orta_cerceve, text=" 2. Tarih Seçimi ve Güncelleme İşlemi ", style="Card.TLabelframe")
    guncelleme_frame.pack(side="left", fill="both", expand=True, padx=(0, 6))

    ilk_tarih_var = tk.StringVar(value=yapilandirma.veri.get("baslangic_tarihi", VARSAYILAN_BASLANGIC_TARIHI))
    bitis_tarih_var = tk.StringVar(value=datetime.now().strftime("%d-%m-%Y"))

    def takvim_secici_ac(hedef_degisken: tk.StringVar, baslik_metni: str) -> None:
        try:
            mevcut_dt = TarihYardimcisi.api_tarihini_ayristir(hedef_degisken.get())
        except Exception:
            mevcut_dt = datetime.now().date()

        secici = tk.Toplevel(root)
        secici.title(baslik_metni)
        secici.geometry("300x290")
        secici.resizable(False, False)
        secici.configure(bg=renk_kart)
        secici.transient(root)
        secici.grab_set()

        yil_var = tk.IntVar(value=mevcut_dt.year)
        ay_var = tk.IntVar(value=mevcut_dt.month)
        ay_isimleri = ["Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran", "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık"]

        ust_bar = tk.Frame(secici, bg=renk_birincil, pady=6)
        ust_bar.pack(fill="x")
        baslik_lbl = tk.Label(ust_bar, text="", bg=renk_birincil, fg="#FFFFFF", font=("Segoe UI", 10, "bold"))

        gunler_cerceve = tk.Frame(secici, bg=renk_kart, padx=8, pady=6)
        gunler_cerceve.pack(fill="both", expand=True)

        def takvimi_ciz() -> None:
            for w in gunler_cerceve.winfo_children():
                w.destroy()
            yil, ay = yil_var.get(), ay_var.get()
            baslik_lbl.configure(text=f"{ay_isimleri[ay - 1]} {yil}")
            for c_i, g_ad in enumerate(["Pzt", "Sal", "Çar", "Per", "Cum", "Cmt", "Paz"]):
                tk.Label(gunler_cerceve, text=g_ad, bg=renk_kart, fg=renk_birincil, font=("Segoe UI", 8, "bold"), width=4).grid(row=0, column=c_i, pady=2)

            for r_i, hafta in enumerate(calendar.monthcalendar(yil, ay), start=1):
                for c_i, gun in enumerate(hafta):
                    if gun == 0:
                        continue
                    def _sec(g=gun) -> None:
                        hedef_degisken.set(f"{g:02d}-{ay_var.get():02d}-{yil_var.get():04d}")
                        secici.destroy()
                    secili_mi = (gun == mevcut_dt.day and ay == mevcut_dt.month and yil == mevcut_dt.year)
                    tk.Button(
                        gunler_cerceve,
                        text=str(gun),
                        width=3,
                        bg=renk_birincil if secili_mi else "#F1F5F9",
                        fg="#FFFFFF" if secili_mi else renk_metin,
                        relief="flat",
                        font=("Segoe UI", 9, "bold" if secili_mi else "normal"),
                        command=_sec,
                    ).grid(row=r_i, column=c_i, padx=2, pady=2)

        def ay_degistir(delta: int) -> None:
            y, a = yil_var.get(), ay_var.get() + delta
            if a < 1:
                a, y = 12, y - 1
            elif a > 12:
                a, y = 1, y + 1
            yil_var.set(y)
            ay_var.set(a)
            takvimi_ciz()

        tk.Button(ust_bar, text="◀", bg=renk_birincil, fg="#FFFFFF", relief="flat", command=lambda: ay_degistir(-1)).pack(side="left", padx=8)
        baslik_lbl.pack(side="left", expand=True)
        tk.Button(ust_bar, text="▶", bg=renk_birincil, fg="#FFFFFF", relief="flat", command=lambda: ay_degistir(1)).pack(side="right", padx=8)
        takvimi_ciz()

    tarih_secim_cerceve = ttk.Frame(guncelleme_frame, style="Card.TFrame")
    tarih_secim_cerceve.pack(fill="x", pady=(0, 8))

    ttk.Label(tarih_secim_cerceve, text="İlk Tarih:").grid(row=0, column=0, sticky="w", padx=(0, 4), pady=2)
    ttk.Entry(tarih_secim_cerceve, textvariable=ilk_tarih_var, width=11, font=("Segoe UI", 10)).grid(row=0, column=1, sticky="w", padx=(0, 4), pady=2)
    ttk.Button(tarih_secim_cerceve, text="📅 Seç", style="Secondary.TButton", command=lambda: takvim_secici_ac(ilk_tarih_var, "İlk Tarihi Seçin")).grid(row=0, column=2, sticky="w", padx=(0, 14), pady=2)

    ttk.Label(tarih_secim_cerceve, text="Son Tarih:").grid(row=0, column=3, sticky="w", padx=(0, 4), pady=2)
    ttk.Entry(tarih_secim_cerceve, textvariable=bitis_tarih_var, width=11, font=("Segoe UI", 10)).grid(row=0, column=4, sticky="w", padx=(0, 4), pady=2)
    ttk.Button(tarih_secim_cerceve, text="📅 Seç", style="Secondary.TButton", command=lambda: takvim_secici_ac(bitis_tarih_var, "Son Tarihi Seçin")).grid(row=0, column=5, sticky="w", padx=(0, 4), pady=2)
    ttk.Button(tarih_secim_cerceve, text="Bugün", style="Secondary.TButton", command=lambda: bitis_tarih_var.set(datetime.now().strftime("%d-%m-%Y"))).grid(row=0, column=6, sticky="w", pady=2)

    son_islem = yapilandirma.veri.get("son_islem", {})
    guncellenen_var = tk.StringVar(value=f"Güncellenen Dosya Sayısı: {son_islem.get('guncellenen_dosya_sayisi', 0)}")
    basarisiz_var = tk.StringVar(value=f"Başarısız Dosya Sayısı: {son_islem.get('basarisiz_dosya_sayisi', 0)}")
    son_tarih_var = tk.StringVar(value=f"Son İşlem Tarihi ve Saati: {son_islem.get('tarih_saat') or 'Henüz çalıştırılmadı'}")
    ilerleme_durum_var = tk.StringVar(value="Güncellemeye hazır.")

    guncelle_btn = ttk.Button(guncelleme_frame, text="Tüm Excel Dosyalarını Güncelle", style="Success.TButton")
    guncelle_btn.pack(fill="x", pady=(0, 10))
    ilerleme_bar = ttk.Progressbar(guncelleme_frame, orient="horizontal", mode="determinate", maximum=100)
    ilerleme_bar.pack(fill="x", pady=(0, 6))
    ttk.Label(guncelleme_frame, textvariable=ilerleme_durum_var, style="Muted.TLabel").pack(anchor="w", pady=(0, 8))

    istatistik_grid = ttk.Frame(guncelleme_frame, style="Card.TFrame")
    istatistik_grid.pack(fill="x")
    ttk.Label(istatistik_grid, textvariable=guncellenen_var, style="Stat.TLabel").grid(row=0, column=0, sticky="w", padx=(0, 20), pady=2)
    ttk.Label(istatistik_grid, textvariable=basarisiz_var, style="Stat.TLabel").grid(row=0, column=1, sticky="w", pady=2)
    ttk.Label(istatistik_grid, textvariable=son_tarih_var, style="TLabel").grid(row=1, column=0, columnspan=2, sticky="w", pady=(4, 0))

    otomasyon_frame = ttk.LabelFrame(orta_cerceve, text=" 3. Otomatik Çalıştırma (Günlük) ", style="Card.TLabelframe")
    otomasyon_frame.pack(side="right", fill="both", expand=True, padx=(6, 0))

    oto_ayar = yapilandirma.veri.get("otomasyon", {})
    oto_aktif_var = tk.BooleanVar(value=bool(oto_ayar.get("aktif", False)))
    calisma_saati_var = tk.StringVar(value=str(oto_ayar.get("calisma_saati", "16:00")))
    sonraki_calisma_var = tk.StringVar(
        value="Bir Sonraki Çalışma Zamanı: " + GorevZamanlayiciYoneticisi.sonraki_calisma_zamanini_hesapla(calisma_saati_var.get(), oto_aktif_var.get())
    )

    tk.Checkbutton(
        otomasyon_frame,
        text="Günlük Otomatik Çalıştırmayı Etkinleştir",
        variable=oto_aktif_var,
        bg=renk_kart,
        fg=renk_metin,
        activebackground=renk_kart,
        font=("Segoe UI", 10, "bold"),
    ).pack(anchor="w", pady=(0, 8))

    saat_satiri = ttk.Frame(otomasyon_frame, style="Card.TFrame")
    saat_satiri.pack(fill="x", pady=(0, 8))
    ttk.Label(saat_satiri, text="Günlük Çalışma Saati (SS:DD):").pack(side="left", padx=(0, 8))
    ttk.Entry(saat_satiri, textvariable=calisma_saati_var, width=10, font=("Segoe UI", 10)).pack(side="left", padx=(0, 8))
    ttk.Label(saat_satiri, text="(Örn: 16:00)", style="Muted.TLabel").pack(side="left")
    ttk.Label(otomasyon_frame, textvariable=sonraki_calisma_var, style="Stat.TLabel").pack(anchor="w", pady=(0, 10))

    def otomasyon_kaydet_komutu() -> None:
        saat_degeri = calisma_saati_var.get().strip()
        aktif_mi = oto_aktif_var.get()
        basarili, mesaj = GorevZamanlayiciYoneticisi.otomasyonu_uygula(aktif_mi, saat_degeri, yapilandirma, raporlayici)
        sonraki_calisma_var.set("Bir Sonraki Çalışma Zamanı: " + GorevZamanlayiciYoneticisi.sonraki_calisma_zamanini_hesapla(saat_degeri, aktif_mi))
        if basarili:
            messagebox.showinfo("Otomasyon Ayarları", mesaj, parent=root)
        else:
            messagebox.showwarning("Otomasyon Uyarısı", mesaj, parent=root)

    ttk.Button(otomasyon_frame, text="Otomasyon Ayarlarını Kaydet ve Uygula", style="Primary.TButton", command=otomasyon_kaydet_komutu).pack(fill="x")

    # 4. İŞLEM RAPORU
    rapor_frame = ttk.LabelFrame(ana_cerceve, text=" 4. Son İşlem Raporu ve Doğrulama Kayıtları ", style="Card.TLabelframe")
    rapor_frame.pack(fill="both", expand=True)

    rapor_tablosu = ttk.Treeview(rapor_frame, columns=("tarih_saat", "dosya", "eklenen", "guncellenen", "sonuc", "aciklama"), show="headings", height=5)
    rapor_tablosu.heading("tarih_saat", text="İşlem Tarihi & Saati")
    rapor_tablosu.heading("dosya", text="Excel Dosyası")
    rapor_tablosu.heading("eklenen", text="Yeni Tarih")
    rapor_tablosu.heading("guncellenen", text="Düzeltilen Satır")
    rapor_tablosu.heading("sonuc", text="Sonuç")
    rapor_tablosu.heading("aciklama", text="Doğrulama / Detay Açıklaması")
    rapor_tablosu.column("tarih_saat", width=135, anchor="center")
    rapor_tablosu.column("dosya", width=190, anchor="w")
    rapor_tablosu.column("eklenen", width=85, anchor="center")
    rapor_tablosu.column("guncellenen", width=110, anchor="center")
    rapor_tablosu.column("sonuc", width=95, anchor="center")
    rapor_tablosu.column("aciklama", width=350, anchor="w")
    rapor_tablosu.pack(fill="both", expand=True)

    def rapor_tablosunu_yenile() -> None:
        for item in rapor_tablosu.get_children():
            rapor_tablosu.delete(item)
        if GECMIS_DOSYASI.exists():
            try:
                for k in reversed(json.loads(GECMIS_DOSYASI.read_text(encoding="utf-8"))[-30:]):
                    rapor_tablosu.insert(
                        "",
                        "end",
                        values=(
                            k.get("tarih_saat", ""),
                            k.get("dosya_adi", ""),
                            k.get("eklenen_tarih_sayisi", 0),
                            k.get("guncellenen_yayinlanmadi_sayisi", 0),
                            k.get("sonuc", ""),
                            k.get("hata_aciklamasi") or "Başarıyla tamamlandı",
                        ),
                    )
            except Exception:
                pass

    def guncelleme_baslat_komutu() -> None:
        try:
            ilk_dt = TarihYardimcisi.api_tarihini_ayristir(ilk_tarih_var.get())
            son_dt = TarihYardimcisi.api_tarihini_ayristir(bitis_tarih_var.get().strip() or datetime.now().strftime("%d-%m-%Y"))
            if ilk_dt > son_dt:
                messagebox.showwarning("Tarih Uyarısı", "İlk tarih, son tarihten büyük olamaz!", parent=root)
                return
            secilen_ilk_str = f"{ilk_dt.day:02d}-{ilk_dt.month:02d}-{ilk_dt.year:04d}"
            secilen_son_str = f"{son_dt.day:02d}-{son_dt.month:02d}-{son_dt.year:04d}"
            ilk_tarih_var.set(secilen_ilk_str)
            bitis_tarih_var.set(secilen_son_str)
        except Exception as exc:
            messagebox.showwarning("Geçersiz Tarih", f"Lütfen İlk Tarih ve Son Tarih alanlarını GG-AA-YYYY formatında girin.\n({exc})", parent=root)
            return

        if yapilandirma.konumu_degisen_dosyalari_bul():
            dosya_listesini_yenile(uyari_goster=True)
        guncelle_btn.configure(state="disabled")
        ilerleme_bar["value"] = 0
        ilerleme_durum_var.set(f"TCMB EVDS verileri çekiliyor ({secilen_ilk_str} .. {secilen_son_str})...")

        def ilerleme_bildir(adim: int, toplam: int, mesaj: str) -> None:
            oran = int((adim / max(toplam, 1)) * 100)
            root.after(0, lambda: ilerleme_bar.configure(value=oran))
            root.after(0, lambda: ilerleme_durum_var.set(mesaj))

        def arka_plan_islem() -> None:
            sonuc = ExcelGuncelleyici.tum_dosyalari_guncelle(
                yapilandirma,
                raporlayici,
                ilerleme_callback=ilerleme_bildir,
                baslangic_tarihi=secilen_ilk_str,
                bitis_tarihi=secilen_son_str,
            )

            def arayuz_guncelle() -> None:
                guncelle_btn.configure(state="normal")
                dosya_listesini_yenile(uyari_goster=False)
                rapor_tablosunu_yenile()
                if sonuc.get("basarili"):
                    ilerleme_bar["value"] = 100
                    guncellenen_var.set(f"Güncellenen Dosya Sayısı: {sonuc['guncellenen_dosya_sayisi']}")
                    basarisiz_var.set(f"Başarısız Dosya Sayısı: {sonuc['basarisiz_dosya_sayisi']}")
                    son_tarih_var.set(f"Son İşlem Tarihi ve Saati: {sonuc['tarih_saat']}")
                    ilerleme_durum_var.set(sonuc["mesaj"])
                    messagebox.showinfo(
                        "Güncelleme ve Doğrulama Tamamlandı",
                        f"İşlem tamamlandı!\n\n"
                        f"• Güncellenen Dosya: {sonuc['guncellenen_dosya_sayisi']}\n"
                        f"• Başarısız Dosya: {sonuc['basarisiz_dosya_sayisi']}\n"
                        f"• Eklenen Yeni Tarih: {sonuc['toplam_eklenen_tarih']}\n"
                        f"• Düzeltilen/Güncellenen Satır: {sonuc['toplam_guncellenen_tarih']}\n"
                        f"• Sıralama: En güncel tarih ilk satırda (Büyükten Küçüğe)",
                        parent=root,
                    )
                else:
                    ilerleme_durum_var.set(sonuc.get("mesaj", "Hata oluştu."))
                    messagebox.showerror("Güncelleme Hatası", sonuc.get("mesaj", "Hata oluştu."), parent=root)

            root.after(0, arayuz_guncelle)

        threading.Thread(target=arka_plan_islem, daemon=True).start()

    guncelle_btn.configure(command=guncelleme_baslat_komutu)

    def arka_plan_zamanlayici_kontrol() -> None:
        try:
            oto = yapilandirma.veri.get("otomasyon", {})
            if oto.get("aktif"):
                saat_str = oto.get("calisma_saati", "16:00")
                sonraki_calisma_var.set("Bir Sonraki Çalışma Zamanı: " + GorevZamanlayiciYoneticisi.sonraki_calisma_zamanini_hesapla(saat_str, True))
                simdi = datetime.now()
                bugun_str = simdi.strftime("%Y-%m-%d")
                if GorevZamanlayiciYoneticisi.saat_gecerli_mi(saat_str):
                    h_s, h_d = map(int, saat_str.split(":"))
                    if simdi >= simdi.replace(hour=h_s, minute=h_d, second=0) and oto.get("son_otomatik_calisma") != bugun_str:
                        yapilandirma.veri["otomasyon"]["son_otomatik_calisma"] = bugun_str
                        yapilandirma.kaydet()
                        bitis_tarih_var.set(datetime.now().strftime("%d-%m-%Y"))
                        guncelleme_baslat_komutu()
        except Exception:
            pass
        finally:
            root.after(30000, arka_plan_zamanlayici_kontrol)

    dosya_listesini_yenile(uyari_goster=False)
    rapor_tablosunu_yenile()
    root.after(600, lambda: dosya_listesini_yenile(uyari_goster=True))
    root.after(30000, arka_plan_zamanlayici_kontrol)
    root.mainloop()


# ==============================================================================
# 8. KOMUT SATIRI (CLI) VE ANA GİRİŞ NOKTASI
# ==============================================================================
def cli_argumanlarini_isle() -> int:
    parser = argparse.ArgumentParser(description=UYGULAMA_ADI)
    parser.add_argument("--auto", action="store_true", help="Arayüzsüz otomatik güncelleme modu.")
    parser.add_argument("--exe-olustur", action="store_true", help="Doviz_Kur_Sistemi.exe dosyasını oluşturur.")
    parser.add_argument("--ekle", type=str, help="Listeye yeni bir Excel dosyası ekler.")
    parser.add_argument("--kaldir", type=str, help="Listeden Excel dosyasını kaldırır.")
    parser.add_argument("--listele", action="store_true", help="Listedeki Excel dosyalarını yazdırır.")
    parser.add_argument("--json-sifirla", action="store_true", help="config.json dosyasını sıfırlar.")
    parser.add_argument("--otomasyon-ayarla", type=str, metavar="SS:DD", help="Günlük otomatik çalışma saatini ayarlar.")
    parser.add_argument("--otomasyon-kapat", action="store_true", help="Günlük otomatik çalışmayı kapatır.")

    args, _ = parser.parse_known_args()
    yapilandirma = YapilandirmaYoneticisi()
    raporlayici = IslemRaporlayici()

    if args.exe_olustur:
        basarili, mesaj = exe_paketi_olustur(raporlayici)
        print(mesaj)
        return 0 if basarili else 1

    if args.json_sifirla:
        yapilandirma.sifirla()
        print(f"JSON sıfırlandı: {yapilandirma.config_yolu}")
        return 0

    if args.ekle:
        basarili, mesaj = yapilandirma.excel_dosyasi_ekle(args.ekle)
        print(mesaj)
        return 0 if basarili else 1

    if args.kaldir:
        basarili = yapilandirma.excel_dosyasi_kaldir(args.kaldir)
        print("Kaldırıldı." if basarili else "Bulunamadı.")
        return 0 if basarili else 1

    if args.listele:
        for idx, d in enumerate(yapilandirma.excel_dosyalari_getir(), start=1):
            print(f"{idx}. {d['isim']} -> {d['yol']}")
        return 0

    if args.otomasyon_ayarla:
        basarili, mesaj = GorevZamanlayiciYoneticisi.otomasyonu_uygula(True, args.otomasyon_ayarla, yapilandirma, raporlayici)
        print(mesaj)
        return 0 if basarili else 1

    if args.otomasyon_kapat:
        basarili, mesaj = GorevZamanlayiciYoneticisi.otomasyonu_uygula(False, "16:00", yapilandirma, raporlayici)
        print(mesaj)
        return 0 if basarili else 1

    if args.auto:
        sonuc = ExcelGuncelleyici.tum_dosyalari_guncelle(yapilandirma, raporlayici)
        print(sonuc.get("mesaj"))
        return 0 if sonuc.get("basarili") else 1

    try:
        masaustu_arayuzunu_baslat(yapilandirma=yapilandirma, raporlayici=raporlayici)
        return 0
    except Exception as exc:
        print(f"[KRİTİK HATA] Masaüstü arayüzü başlatılamadı: {exc}")
        traceback.print_exc()
        return 1
if __name__ == "__main__":
    sys.exit(cli_argumanlarini_isle())