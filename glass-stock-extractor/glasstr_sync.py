"""GlassTR (app.glasstr.com) doğrudan tarayıcı aktarımı ve veri hazırlama modülü."""

from __future__ import annotations

import os
import re
import socket
import threading
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, List, Optional, Sequence, Tuple

from excel_export import (
    apply_label_prefix,
    build_combinations_df,
    build_sheets_data,
    tr_upper,
)

GLASSTR_GLASSES_URL = "https://app.glasstr.com/glasses"
GLASSTR_CATALOG_URL = "https://app.glasstr.com/igu-catalog"

GLASS_TYPES: Tuple[str, ...] = (
    "Düzcam",
    "Renkli Düzcam",
    "Kaplamalı Cam",
    "Reflekte Cam",
    "Lamine Cam",
    "Diğer",
)

# GlassTR 'Yeni ebat varyantı -> Ebat tipi' açılır menüsündeki birebir seçenekler
EBAT_PRESETS: dict[str, Tuple[int, int]] = {
    "Makine Ebadı (3210 × 2250 mm)": (3210, 2250),
    "Makine Ebadı (3210 × 2500 mm)": (3210, 2500),
    "Jumbo (3210 × 6000 mm)": (3210, 6000),
    "Özel ebat": (0, 0),
}

DEFAULT_EBAT_PRESET = "Makine Ebadı (3210 × 2250 mm)"

_TR_ASCII_MAP = str.maketrans(
    {
        "Ç": "C",
        "Ğ": "G",
        "İ": "I",
        "I": "I",
        "Ö": "O",
        "Ş": "S",
        "Ü": "U",
        "ç": "C",
        "ğ": "G",
        "ı": "I",
        "i": "I",
        "ö": "O",
        "ş": "S",
        "ü": "U",
    }
)


@dataclass
class SingleGlassTransferItem:
    """GlassTR 'Camlar -> Yeni cam ürünü' formuna aktarılacak tek cam kaydı."""

    name: str
    thickness: str
    glass_type: str
    short_code: str
    ebat_type: str = DEFAULT_EBAT_PRESET
    width_mm: int = 3210
    height_mm: int = 2250
    stock: str = ""
    critical: str = ""
    price: str = ""


@dataclass
class CombinationTransferItem:
    """GlassTR 'Ürün katalog -> Yeni ürün ekle' formuna aktarılacak kombinasyon kaydı."""

    structure: str
    layers: List[Tuple[str, bool]]
    product_title: str


@dataclass
class TransferSummary:
    """Toplu aktarım sonucu özeti."""

    total: int = 0
    added: int = 0
    failed: int = 0
    stopped: bool = False
    errors: List[str] = field(default_factory=list)


def generate_short_code(name: str, existing_codes: Optional[set[str]] = None) -> str:
    """Cam adından GlassTR 'Kısa kod' alanı için benzersiz, kısa ve okunabilir kod üretir."""
    ascii_name = tr_upper(name).translate(_TR_ASCII_MAP)
    tokens = re.findall(r"[A-Z0-9]+", ascii_name)
    filtered = [t for t in tokens if t not in {"MM", "CAM"}]
    if not filtered:
        filtered = tokens or ["CAM"]

    parts: List[str] = []
    for token in filtered:
        if token.isdigit():
            parts.append(token)
        elif token == "DUZCAM":
            parts.append("DC")
        elif token == "LAMINE":
            parts.append("LM")
        elif token == "TEMPERLI":
            parts.append("TP")
        elif token == "BOYALI":
            parts.append("BY")
        elif token == "REFLEKTE":
            parts.append("RF")
        else:
            parts.append(token[:3])

    base = "".join(parts)[:12] or "CAM"
    if existing_codes is None:
        return base

    candidate = base
    suffix = 2
    while candidate in existing_codes:
        tail = str(suffix)
        candidate = f"{base[: 12 - len(tail)]}{tail}"
        suffix += 1
    existing_codes.add(candidate)
    return candidate


def build_single_glass_transfer_items(
    products: Sequence[str],
    label: str = "",
    default_ebat: str = DEFAULT_EBAT_PRESET,
    custom_width: int = 3210,
    custom_height: int = 2250,
) -> List[SingleGlassTransferItem]:
    """Ürün listesinden GlassTR Camlar aktarımı için düzenlenebilir tek cam kayıtları üretir."""
    _, single_df = build_sheets_data(products, label=label)
    preset_dims = EBAT_PRESETS.get(default_ebat, (0, 0))
    width_mm = preset_dims[0] if preset_dims[0] > 0 else custom_width
    height_mm = preset_dims[1] if preset_dims[1] > 0 else custom_height

    used_codes: set[str] = set()
    items: List[SingleGlassTransferItem] = []
    for _, row in single_df.iterrows():
        name = str(row["Tek Cam"]).strip()
        if not name:
            continue
        thickness = str(row["Kalınlık (mm)"]).strip() or "4"
        glass_type = str(row["GlassTR Cam Tipi"]).strip()
        if glass_type not in GLASS_TYPES:
            glass_type = "Diğer"
        short_code = generate_short_code(name, used_codes)
        items.append(
            SingleGlassTransferItem(
                name=name,
                thickness=thickness,
                glass_type=glass_type,
                short_code=short_code,
                ebat_type=default_ebat,
                width_mm=width_mm,
                height_mm=height_mm,
            )
        )
    return items


def build_combination_transfer_items(
    products: Sequence[str],
    label: str = "",
) -> List[CombinationTransferItem]:
    """Ürün listesinden GlassTR Ürün Katalog aktarımı için kombinasyon kayıtları üretir."""
    combos_df = build_combinations_df(products, label=label)
    items: List[CombinationTransferItem] = []
    cam_indices = [
        int(m.group(1))
        for col in combos_df.columns
        if (m := re.fullmatch(r"Cam (\d+)", str(col)))
    ]
    for _, row in combos_df.iterrows():
        layers: List[Tuple[str, bool]] = []
        for idx in cam_indices:
            cam_name = str(row.get(f"Cam {idx}", "")).strip()
            if not cam_name:
                continue
            is_temp = str(row.get(f"Cam {idx} Temper", "")).strip().lower() == "evet"
            layers.append((cam_name, is_temp))
        if not layers:
            continue
        items.append(
            CombinationTransferItem(
                structure=str(row.get("Ürün Yapısı", "Isıcam İkili")).strip() or "Isıcam İkili",
                layers=layers,
                product_title=str(row.get("Ürün Adı", "")).strip()
                or apply_label_prefix(" + ".join(name for name, _ in layers), label),
            )
        )
    return items


def get_glasstr_profile_dir() -> Path:
    """GlassTR oturumunu kalıcı tutacak Chrome profil klasörünü döndürür."""
    local_app_data = os.environ.get("LOCALAPPDATA")
    if local_app_data:
        profile_dir = Path(local_app_data) / "CamStokOCR" / "glasstr_chrome_profile"
    else:
        profile_dir = Path.home() / ".camstokocr" / "glasstr_chrome_profile"
    profile_dir.mkdir(parents=True, exist_ok=True)
    return profile_dir


def is_cdp_endpoint_available(host: str = "127.0.0.1", port: int = 9222, timeout: float = 0.35) -> bool:
    """Açık Chrome remote-debugging (CDP) portunun dinleyip dinlemediğini hızlıca kontrol eder."""
    try:
        with socket.create_connection((host, port), timeout=timeout):
            return True
    except OSError:
        return False


class GlassTRAutomator:
    """Playwright ile GlassTR (Camlar / Ürün Katalog) sayfalarına doğrudan kayıt ekler."""

    def __init__(
        self,
        log_callback: Optional[Callable[[str], None]] = None,
        progress_callback: Optional[Callable[[int, int, str], None]] = None,
        stop_event: Optional[threading.Event] = None,
        cdp_port: int = 9222,
    ) -> None:
        self._log = log_callback or (lambda _msg: None)
        self._progress = progress_callback or (lambda _cur, _tot, _msg: None)
        self._stop_event = stop_event or threading.Event()
        self._cdp_port = cdp_port

    def _should_stop(self) -> bool:
        return self._stop_event.is_set()

    def _open_page(self, playwright, target_url: str):
        """Açık CDP Chrome'a bağlanır; yoksa kalıcı profilli Chrome başlatır."""
        if is_cdp_endpoint_available(port=self._cdp_port):
            self._log(f"Açık Chrome oturumuna bağlanılıyor (port {self._cdp_port})...")
            browser = playwright.chromium.connect_over_cdp(f"http://127.0.0.1:{self._cdp_port}")
            context = browser.contexts[0] if browser.contexts else browser.new_context()
            page = None
            for existing_page in context.pages:
                if "glasstr.com" in (existing_page.url or ""):
                    page = existing_page
                    break
            if page is None:
                page = context.new_page()
            if not (page.url or "").startswith(target_url):
                page.goto(target_url, wait_until="domcontentloaded")
            return browser, context, page, True

        profile_dir = get_glasstr_profile_dir()
        self._log("GlassTR için Chrome penceresi açılıyor (oturum kalıcı olarak kaydedilir)...")
        try:
            context = playwright.chromium.launch_persistent_context(
                user_data_dir=str(profile_dir),
                channel="chrome",
                headless=False,
                viewport=None,
                args=["--start-maximized"],
            )
        except Exception:  # noqa: BLE001
            context = playwright.chromium.launch_persistent_context(
                user_data_dir=str(profile_dir),
                headless=False,
                viewport=None,
            )
        page = context.pages[0] if context.pages else context.new_page()
        page.goto(target_url, wait_until="domcontentloaded")
        return None, context, page, False

    def _wait_for_ready_page(self, page, target_url: str, ready_button_text: str, timeout_sec: float = 300.0) -> bool:
        """Kullanıcı giriş yapmamışsa giriş ekranında bekler, hedef sayfa hazır olunca True döner."""
        deadline = time.monotonic() + timeout_sec
        login_notified = False
        while time.monotonic() < deadline:
            if self._should_stop():
                return False
            try:
                btn = page.get_by_role("button", name=re.compile(ready_button_text, re.IGNORECASE)).first
                if btn.is_visible(timeout=400):
                    return True
            except Exception:  # noqa: BLE001
                pass

            current_url = page.url or ""
            if any(k in current_url.lower() for k in ("login", "signin", "auth")):
                if not login_notified:
                    self._log(
                        "GlassTR giriş ekranı açıldı — lütfen tarayıcıdan giriş yapın. "
                        "Giriş yapınca aktarım otomatik başlayacaktır..."
                    )
                    login_notified = True
            elif target_url.rstrip("/") not in current_url and "glasstr.com" in current_url:
                try:
                    page.goto(target_url, wait_until="domcontentloaded")
                except Exception:  # noqa: BLE001
                    pass
            time.sleep(0.6)
        return False

    def _fill_input(self, scope, label_pattern: str, value: str) -> None:
        """Etiket veya placeholder ile eşleşen input alanını güvenli şekilde doldurur."""
        if not value:
            return
        regex = re.compile(label_pattern, re.IGNORECASE)
        locators = [
            scope.get_by_label(regex).first,
            scope.get_by_placeholder(regex).first,
            scope.locator(
                f"xpath=.//*[self::label or self::span][contains(translate(normalize-space(.), "
                f"'ABCDEFGHIJKLMNOPQRSTUVWXYZÇĞİÖŞÜ', 'abcdefghijklmnopqrstuvwxyzçğiöşü'), "
                f"'{label_pattern.lower()}')]/following::input[1]"
            ).first,
        ]
        last_err: Optional[Exception] = None
        for loc in locators:
            try:
                if loc.is_visible(timeout=1200):
                    loc.click()
                    loc.fill(str(value))
                    return
            except Exception as exc:  # noqa: BLE001
                last_err = exc
        raise RuntimeError(f"'{label_pattern}' alanı bulunamadı ({last_err})")

    def _select_dropdown(self, page, scope, label_pattern: str, option_text: str, searchable: bool = False) -> None:
        """MUI / React açılır listesinden ilgili seçeneği seçer."""
        regex = re.compile(label_pattern, re.IGNORECASE)
        triggers = [
            scope.get_by_label(regex).first,
            scope.get_by_role("combobox", name=regex).first,
            scope.locator(
                f"xpath=.//*[self::label or self::span][contains(translate(normalize-space(.), "
                f"'ABCDEFGHIJKLMNOPQRSTUVWXYZÇĞİÖŞÜ', 'abcdefghijklmnopqrstuvwxyzçğiöşü'), "
                f"'{label_pattern.lower()}')]/following::*[self::input or self::select or @role='combobox'][1]"
            ).first,
        ]
        trigger = None
        for loc in triggers:
            try:
                if loc.is_visible(timeout=1200):
                    trigger = loc
                    break
            except Exception:  # noqa: BLE001
                continue
        if trigger is None:
            raise RuntimeError(f"'{label_pattern}' açılır listesi bulunamadı.")

        tag_name = trigger.evaluate("el => el.tagName.toLowerCase()")
        if tag_name == "select":
            trigger.select_option(label=option_text)
            return

        trigger.click()
        if searchable and tag_name == "input":
            trigger.fill(option_text)
            time.sleep(0.35)

        exact_opt = page.get_by_role("option", name=option_text, exact=True).first
        try:
            if exact_opt.is_visible(timeout=1500):
                exact_opt.click()
                return
        except Exception:  # noqa: BLE001
            pass

        partial_opt = page.get_by_role("option", name=re.compile(re.escape(option_text), re.IGNORECASE)).first
        try:
            if partial_opt.is_visible(timeout=1500):
                partial_opt.click()
                return
        except Exception:  # noqa: BLE001
            pass

        # Fallback: listbox veya menu item içinde metin eşleştirme
        fallback_opt = page.locator("[role='listbox'] li, [role='menu'] li, ul li").filter(
            has_text=re.compile(re.escape(option_text), re.IGNORECASE)
        ).first
        fallback_opt.click(timeout=2000)

    def _click_glass_type_card(self, dialog, glass_type: str) -> None:
        """'Yeni cam ürünü' modalındaki 6 cam tipi kartından birebir eşleşeni tıklar."""
        exact_re = re.compile(rf"^\s*{re.escape(glass_type)}\s*$")
        # Kart içindeki başlık metnini tam eşleştir (örn. 'Düzcam', 'Renkli Düzcam' ile karışmasın)
        candidates = [
            dialog.get_by_text(exact_re).first,
            dialog.locator("button, div[role='button']").filter(has_text=exact_re).first,
        ]
        for loc in candidates:
            try:
                if loc.is_visible(timeout=1500):
                    loc.click()
                    return
            except Exception:  # noqa: BLE001
                continue
        raise RuntimeError(f"Cam tipi kartı bulunamadı: {glass_type}")

    def _add_single_glass(self, page, item: SingleGlassTransferItem) -> None:
        """GlassTR /glasses sayfasında tek bir cam ürünü ve ebat varyantını ekler."""
        page.get_by_role("button", name=re.compile(r"Yeni\s+Ürün", re.IGNORECASE)).first.click()

        dialog = page.locator("[role='dialog']").last
        dialog.wait_for(state="visible", timeout=5000)

        # 1. Cam tipini seç
        self._click_glass_type_card(dialog, item.glass_type)
        time.sleep(0.25)

        # 2. Temel bilgileri doldur
        self._fill_input(dialog, "Kalınlık", item.thickness)
        self._fill_input(dialog, "Ürün adı", item.name)
        self._fill_input(dialog, "Kısa kod", item.short_code)

        # 3. Ebat varyantı ekle
        dialog.get_by_role("button", name=re.compile(r"Varyant\s+ekle", re.IGNORECASE)).first.click()
        variant_dialog = page.locator("[role='dialog']").last
        variant_dialog.wait_for(state="visible", timeout=5000)

        try:
            self._select_dropdown(page, variant_dialog, "Ebat tipi", item.ebat_type)
            time.sleep(0.2)
        except Exception:  # noqa: BLE001
            pass

        if item.ebat_type == "Özel ebat" or item.width_mm > 0:
            self._fill_input(variant_dialog, "En", str(item.width_mm))
        if item.ebat_type == "Özel ebat" or item.height_mm > 0:
            self._fill_input(variant_dialog, "Boy", str(item.height_mm))
        if item.stock:
            self._fill_input(variant_dialog, "Stok", item.stock)
        if item.critical:
            self._fill_input(variant_dialog, "Kritik", item.critical)
        if item.price:
            self._fill_input(variant_dialog, "Alış fiyatı", item.price)

        variant_dialog.get_by_role("button", name=re.compile(r"^\s*Ekle\s*$", re.IGNORECASE)).first.click()
        time.sleep(0.35)

        # 4. Cam ürününü kaydet
        dialog.get_by_role("button", name=re.compile(r"^\s*Kaydet\s*$", re.IGNORECASE)).first.click()
        dialog.wait_for(state="hidden", timeout=8000)

    def _add_combination(self, page, item: CombinationTransferItem) -> None:
        """GlassTR /igu-catalog sayfasında tek bir cam kombinasyonu ekler."""
        page.get_by_role("button", name=re.compile(r"Yeni\s+ürün", re.IGNORECASE)).first.click()

        dialog = page.locator("[role='dialog']").last
        dialog.wait_for(state="visible", timeout=5000)

        try:
            self._select_dropdown(page, dialog, "Ürün Yapısı", item.structure)
            time.sleep(0.2)
        except Exception:  # noqa: BLE001
            pass

        for idx, (cam_name, is_tempered) in enumerate(item.layers, start=1):
            self._select_dropdown(page, dialog, f"Cam {idx}", cam_name, searchable=True)
            time.sleep(0.2)
            if is_tempered:
                # İlgili Cam satırının Temper kutucuğunu işaretle
                temper_boxes = dialog.get_by_label(re.compile(r"Temper", re.IGNORECASE))
                if temper_boxes.count() >= idx:
                    box = temper_boxes.nth(idx - 1)
                    if not box.is_checked():
                        box.check()

        try:
            self._fill_input(dialog, "Ürün adı", item.product_title)
        except Exception:  # noqa: BLE001
            pass

        dialog.get_by_role("button", name=re.compile(r"^\s*Kaydet\s*$", re.IGNORECASE)).first.click()
        dialog.wait_for(state="hidden", timeout=8000)

    def _dismiss_open_dialogs(self, page) -> None:
        """Hata sonrası açık kalan modalları temizce kapatır."""
        for _ in range(3):
            try:
                if page.locator("[role='dialog']").count() == 0:
                    return
                cancel_btn = page.locator("[role='dialog']").last.get_by_role(
                    "button", name=re.compile(r"İptal|Kapat", re.IGNORECASE)
                ).first
                if cancel_btn.is_visible(timeout=500):
                    cancel_btn.click()
                else:
                    page.keyboard.press("Escape")
                time.sleep(0.25)
            except Exception:  # noqa: BLE001
                break

    def transfer_single_glasses(self, items: Sequence[SingleGlassTransferItem]) -> TransferSummary:
        """Tek cam listesini GlassTR Camlar bölümüne sırayla aktarır."""
        from playwright.sync_api import sync_playwright

        summary = TransferSummary(total=len(items))
        if not items:
            return summary

        with sync_playwright() as p:
            _browser, context, page, attached_cdp = self._open_page(p, GLASSTR_GLASSES_URL)
            try:
                if not self._wait_for_ready_page(page, GLASSTR_GLASSES_URL, r"Yeni\s+Ürün"):
                    summary.stopped = self._should_stop()
                    if not summary.stopped:
                        summary.errors.append("GlassTR Camlar sayfası zaman aşımına uğradı.")
                    return summary

                for idx, item in enumerate(items, start=1):
                    if self._should_stop():
                        summary.stopped = True
                        self._log("Aktarım kullanıcı tarafından durduruldu.")
                        break
                    self._progress(idx - 1, len(items), f"Ekleniyor ({idx}/{len(items)}): {item.name}")
                    try:
                        self._add_single_glass(page, item)
                        summary.added += 1
                        self._log(
                            f"✓ Eklendi ({idx}/{len(items)}): {item.name} "
                            f"[{item.glass_type}, {item.width_mm}×{item.height_mm} mm]"
                        )
                    except Exception as exc:  # noqa: BLE001
                        summary.failed += 1
                        msg = f"✗ Hata ({item.name}): {exc}"
                        summary.errors.append(msg)
                        self._log(msg)
                        self._dismiss_open_dialogs(page)
                    self._progress(idx, len(items), f"Tamamlanan: {idx}/{len(items)}")
            finally:
                if not attached_cdp:
                    # Kullanıcının sonucu görebilmesi için tarayıcıyı hemen kapatmadan kısa süre bırakıp kapatabiliriz;
                    # ancak kalıcı profil kilidini serbest bırakmak için context'i kapatmak gerekir.
                    context.close()
        return summary

    def transfer_combinations(self, items: Sequence[CombinationTransferItem]) -> TransferSummary:
        """Kombinasyon listesini GlassTR Ürün Katalog bölümüne sırayla aktarır."""
        from playwright.sync_api import sync_playwright

        summary = TransferSummary(total=len(items))
        if not items:
            return summary

        with sync_playwright() as p:
            _browser, context, page, attached_cdp = self._open_page(p, GLASSTR_CATALOG_URL)
            try:
                if not self._wait_for_ready_page(page, GLASSTR_CATALOG_URL, r"Yeni\s+ürün"):
                    summary.stopped = self._should_stop()
                    if not summary.stopped:
                        summary.errors.append("GlassTR Ürün Katalog sayfası zaman aşımına uğradı.")
                    return summary

                for idx, item in enumerate(items, start=1):
                    if self._should_stop():
                        summary.stopped = True
                        self._log("Aktarım kullanıcı tarafından durduruldu.")
                        break
                    self._progress(idx - 1, len(items), f"Ekleniyor ({idx}/{len(items)}): {item.product_title}")
                    try:
                        self._add_combination(page, item)
                        summary.added += 1
                        self._log(f"✓ Eklendi ({idx}/{len(items)}): {item.product_title}")
                    except Exception as exc:  # noqa: BLE001
                        summary.failed += 1
                        msg = f"✗ Hata ({item.product_title}): {exc}"
                        summary.errors.append(msg)
                        self._log(msg)
                        self._dismiss_open_dialogs(page)
                    self._progress(idx, len(items), f"Tamamlanan: {idx}/{len(items)}")
            finally:
                if not attached_cdp:
                    context.close()
        return summary
