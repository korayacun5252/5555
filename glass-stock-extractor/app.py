"""Cam Stok OCR -> Excel Dönüştürücü (Tkinter Masaüstü Uygulaması)."""

from __future__ import annotations

import os
import shutil
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk
from typing import List, Optional, Sequence

import cv2
import numpy as np
import pytesseract
from PIL import Image, ImageEnhance

from excel_export import (
    apply_label_prefix,
    build_combinations_df,
    build_sheets_data,
    collect_images_from_folder,
    export_to_excel,
    extract_products_from_text,
    parse_product,
)
from glasstr_sync import (
    DEFAULT_EBAT_PRESET,
    EBAT_PRESETS,
    GLASS_TYPES,
    CombinationTransferItem,
    GlassTRAutomator,
    SingleGlassTransferItem,
    TransferSummary,
    build_combination_transfer_items,
    build_single_glass_transfer_items,
)


def configure_tesseract_path() -> Optional[str]:
    """Windows'ta yaygın UB Mannheim Tesseract kurulum yollarını otomatik bulur."""
    existing = shutil.which(pytesseract.pytesseract.tesseract_cmd)
    if existing:
        return existing

    candidates = [
        r"C:\Program Files\Tesseract-OCR\tesseract.exe",
        r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
        os.path.join(
            os.environ.get("LOCALAPPDATA", ""),
            "Programs",
            "Tesseract-OCR",
            "tesseract.exe",
        ),
    ]
    for candidate in candidates:
        if candidate and os.path.isfile(candidate):
            pytesseract.pytesseract.tesseract_cmd = candidate
            return candidate
    return None


def preprocess_image(image_path: str | Path, scale: float = 2.0, contrast: float = 1.5) -> Image.Image:
    """Küçük ekran yazılarını daha doğru okumak için görüntüyü ön işlemden geçirir.

    Adımlar:
        1. Pillow ile dosyayı açıp gri tonlamaya (L) çevirir (Türkçe dosya yollarını destekler).
        2. OpenCV ile kübik interpolasyon kullanarak görüntüyü büyütür (upscale).
        3. Pillow ile kontrastı artırır.
    """
    with Image.open(image_path) as img:
        gray = img.convert("L")
        gray_np = np.array(gray)

    upscaled_np = cv2.resize(
        gray_np,
        None,
        fx=scale,
        fy=scale,
        interpolation=cv2.INTER_CUBIC,
    )
    upscaled_pil = Image.fromarray(upscaled_np)
    return ImageEnhance.Contrast(upscaled_pil).enhance(contrast)


def extract_products_from_image(image_path: str | Path, lang: str = "tur") -> List[str]:
    """Tek bir stok ekran görüntüsünü Tesseract OCR ile okuyup ürün satırlarını ayıklar."""
    processed = preprocess_image(image_path)

    # --psm 11 (sparse text) çok tablolu ERP ekranlarında sütunların birleşmesini önler
    raw_text = pytesseract.image_to_string(processed, lang=lang, config="--psm 11")
    products = extract_products_from_text(raw_text)

    if not products:
        # Kırpılmış tek tablo görüntüleri için --psm 6 yedeği
        fallback_text = pytesseract.image_to_string(processed, lang=lang, config="--psm 6")
        products = extract_products_from_text(fallback_text)

    return products


class GlassStockApp:
    """Cam stok fotoğraflarından OCR ile ürün okuyup Excel üreten Tkinter arayüzü."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Cam Stok OCR → Excel Dönüştürücü")
        self.root.geometry("1040x620")
        self.root.minsize(820, 480)

        configure_tesseract_path()

        self._products: List[str] = []
        self._inline_editor: Optional[ttk.Entry] = None
        self._is_processing = False
        self.label_var = tk.StringVar(value="")

        self._build_ui()
        self.label_var.trace_add("write", lambda *_args: self._refresh_table())
        self._update_status("Hazır. Başlamak için 'Fotoğraf Seç' veya 'Klasör Seç' butonuna tıklayın.")

    def _build_ui(self) -> None:
        style = ttk.Style(self.root)
        if "clam" in style.theme_names():
            style.theme_use("clam")
        style.configure("Treeview", rowheight=28)
        style.configure("Treeview.Heading", padding=(6, 4))

        # Üst araç çubuğu
        toolbar = ttk.Frame(self.root, padding=(12, 10))
        toolbar.pack(fill=tk.X)

        self.btn_select = ttk.Button(
            toolbar,
            text="Fotoğraf Seç (Toplu)",
            command=self._on_select_images,
        )
        self.btn_select.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_select_folder = ttk.Button(
            toolbar,
            text="Klasör Seç",
            command=self._on_select_folder,
        )
        self.btn_select_folder.pack(side=tk.LEFT, padx=(0, 6))

        ttk.Separator(toolbar, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=6)

        self.btn_add = ttk.Button(toolbar, text="Satır Ekle", command=self._on_add_row)
        self.btn_add.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_edit = ttk.Button(toolbar, text="Düzenle", command=self._on_edit_selected)
        self.btn_edit.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_delete = ttk.Button(toolbar, text="Seçileni Sil", command=self._on_delete_selected)
        self.btn_delete.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_clear = ttk.Button(toolbar, text="Listeyi Temizle", command=self._on_clear_all)
        self.btn_clear.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_export = ttk.Button(
            toolbar,
            text="Excel'e Aktar",
            command=self._on_export_excel,
        )
        self.btn_export.pack(side=tk.RIGHT)

        self.btn_glasstr = ttk.Button(
            toolbar,
            text="GlassTR'ye Aktar",
            command=self._on_open_glasstr_transfer,
        )
        self.btn_glasstr.pack(side=tk.RIGHT, padx=(0, 6))

        # Etiket (Ön Ek) alanı
        label_frame = ttk.Frame(self.root, padding=(12, 0, 12, 6))
        label_frame.pack(fill=tk.X)

        ttk.Label(label_frame, text="Etiket (Ön Ek):").pack(side=tk.LEFT, padx=(0, 6))
        self.label_entry = ttk.Entry(label_frame, textvariable=self.label_var, width=24)
        self.label_entry.pack(side=tk.LEFT, padx=(0, 10))
        ttk.Label(
            label_frame,
            text="Opsiyonel — örn. POLEVA yazarsanız tüm tek cam ve kombinasyon adlarının başına eklenir.",
            foreground="#4B5563",
        ).pack(side=tk.LEFT)

        # Bilgi şeridi
        hint = ttk.Label(
            self.root,
            text=(
                "İpucu: OCR hatalarını düzeltmek için satıra çift tıklayabilir veya 'Düzenle' butonunu "
                "kullanabilirsiniz. 'DC' kısaltması otomatik olarak 'DÜZCAM' şeklinde aktarılır."
            ),
            padding=(12, 0, 12, 6),
            foreground="#4B5563",
        )
        hint.pack(fill=tk.X)

        # Tablo alanı (Treeview + Scrollbar)
        table_frame = ttk.Frame(self.root, padding=(12, 0, 12, 8))
        table_frame.pack(fill=tk.BOTH, expand=True)

        columns = ("index", "raw", "cam1", "cam2")
        self.tree = ttk.Treeview(
            table_frame,
            columns=columns,
            show="headings",
            selectmode="extended",
        )
        self.tree.heading("index", text="#")
        self.tree.heading("raw", text="Ürün Adı (Düzenlenebilir)")
        self.tree.heading("cam1", text="Cam 1 (Önizleme)")
        self.tree.heading("cam2", text="Cam 2 (Önizleme)")

        self.tree.column("index", width=48, minwidth=40, anchor=tk.CENTER, stretch=False)
        self.tree.column("raw", width=380, minwidth=220, anchor=tk.W)
        self.tree.column("cam1", width=260, minwidth=150, anchor=tk.W)
        self.tree.column("cam2", width=260, minwidth=150, anchor=tk.W)

        y_scroll = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.tree.yview)
        x_scroll = ttk.Scrollbar(table_frame, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")
        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)

        self.tree.bind("<Double-1>", self._on_tree_double_click)
        self.tree.bind("<Delete>", lambda _event: self._on_delete_selected())
        self.tree.bind("<F2>", lambda _event: self._on_edit_selected())

        # Alt durum çubuğu
        status_frame = ttk.Frame(self.root, padding=(12, 6))
        status_frame.pack(fill=tk.X)

        self.status_var = tk.StringVar(value="")
        self.status_label = ttk.Label(status_frame, textvariable=self.status_var, anchor=tk.W)
        self.status_label.pack(side=tk.LEFT, fill=tk.X, expand=True)

        self.counts_var = tk.StringVar(value="Bitmiş Ürün: 0  |  Tekil Cam: 0")
        self.counts_label = ttk.Label(status_frame, textvariable=self.counts_var, anchor=tk.E)
        self.counts_label.pack(side=tk.RIGHT)

    def _set_busy(self, busy: bool) -> None:
        self._is_processing = busy
        state = tk.DISABLED if busy else tk.NORMAL
        for btn in (
            self.btn_select,
            self.btn_select_folder,
            self.btn_add,
            self.btn_edit,
            self.btn_delete,
            self.btn_clear,
            self.btn_export,
            self.btn_glasstr,
            self.label_entry,
        ):
            btn.configure(state=state)

    def _update_status(self, message: str) -> None:
        self.status_var.set(message)

    def _refresh_table(self) -> None:
        self._destroy_inline_editor()
        for item_id in self.tree.get_children():
            self.tree.delete(item_id)

        label = self.label_var.get()
        for idx, product in enumerate(self._products, start=1):
            parts = [apply_label_prefix(p, label) for p in parse_product(product)]
            cam1 = parts[0] if len(parts) >= 1 else ""
            cam2 = " + ".join(parts[1:]) if len(parts) >= 2 else ""
            self.tree.insert("", tk.END, iid=str(idx - 1), values=(idx, product, cam1, cam2))

        finished_df, single_df = build_sheets_data(self._products, label=label)
        self.counts_var.set(
            f"Bitmiş Ürün: {len(finished_df)}  |  Tekil Cam: {len(single_df)}"
        )

    def _destroy_inline_editor(self) -> None:
        if self._inline_editor is not None:
            self._inline_editor.destroy()
            self._inline_editor = None

    def _on_select_images(self) -> None:
        if self._is_processing:
            return

        file_paths = filedialog.askopenfilenames(
            title="Stok Ekran Görüntülerini Seç (Ctrl/Shift ile toplu seçim)",
            filetypes=[
                ("Resim Dosyaları", "*.png *.jpg *.jpeg *.bmp *.tif *.tiff"),
                ("PNG Dosyaları", "*.png"),
                ("JPEG Dosyaları", "*.jpg *.jpeg"),
                ("Tüm Dosyalar", "*.*"),
            ],
        )
        if not file_paths:
            return

        self._start_ocr_batch(list(file_paths))

    def _on_select_folder(self) -> None:
        if self._is_processing:
            return

        folder = filedialog.askdirectory(
            title="Fotoğrafları İçeren Klasörü Seç (Alt Klasörler Dahil)",
        )
        if not folder:
            return

        scan_errors: List[str] = []

        def _record_scan_error(exc: OSError) -> None:
            target = exc.filename or str(folder)
            scan_errors.append(f"{target}: {exc.strerror or exc}")

        image_paths = collect_images_from_folder(folder, on_error=_record_scan_error)
        if scan_errors:
            messagebox.showwarning(
                "Erişilemeyen Alt Klasörler",
                "Bazı alt klasörler okunamadığı için atlandı:\n\n"
                + "\n".join(scan_errors[:10])
                + ("\n..." if len(scan_errors) > 10 else ""),
            )
        if not image_paths:
            messagebox.showinfo(
                "Fotoğraf Bulunamadı",
                "Seçilen klasörde ve alt klasörlerinde desteklenen fotoğraf dosyası "
                "(PNG, JPG, BMP, TIFF) bulunamadı.",
            )
            self._update_status("Seçilen klasörde fotoğraf bulunamadı.")
            return

        self._start_ocr_batch([str(p) for p in image_paths])

    def _start_ocr_batch(self, file_paths: List[str]) -> None:
        self._set_busy(True)
        self._update_status(f"{len(file_paths)} fotoğraf OCR ile okunuyor...")

        worker = threading.Thread(
            target=self._ocr_worker,
            args=(file_paths,),
            daemon=True,
        )
        worker.start()

    def _ocr_worker(self, file_paths: Sequence[str]) -> None:
        extracted: List[str] = []
        errors: List[str] = []
        total = len(file_paths)

        for idx, path in enumerate(file_paths, start=1):
            filename = Path(path).name
            self.root.after(
                0,
                lambda i=idx, name=filename: self._update_status(
                    f"Okunuyor ({i}/{total}): {name}"
                ),
            )
            try:
                items = extract_products_from_image(path, lang="tur")
                extracted.extend(items)
            except pytesseract.TesseractNotFoundError:
                errors.append(
                    "Tesseract OCR bulunamadı. Lütfen README.md dosyasındaki "
                    "Windows kurulum adımlarını izleyerek Tesseract'ı kurun."
                )
                break
            except pytesseract.TesseractError as exc:
                errors.append(f"{filename}: Tesseract hatası ({exc})")
            except Exception as exc:  # noqa: BLE001
                errors.append(f"{filename}: {exc}")

        self.root.after(0, lambda: self._on_ocr_complete(extracted, errors, total))

    def _on_ocr_complete(self, extracted: List[str], errors: List[str], total_files: int) -> None:
        self._set_busy(False)
        if extracted:
            self._products.extend(extracted)
            self._refresh_table()

        if errors:
            messagebox.showerror("OCR Hatası", "\n".join(errors))
            self._update_status("OCR sırasında hata oluştu.")
        elif not extracted:
            messagebox.showinfo(
                "Ürün Bulunamadı",
                "Seçilen fotoğraflarda 'X mm ... + Y mm ...' biçiminde ürün satırı bulunamadı.\n"
                "Satırları 'Satır Ekle' ile manuel olarak da ekleyebilirsiniz.",
            )
            self._update_status(f"{total_files} fotoğraf tarandı, eşleşen ürün bulunamadı.")
        else:
            self._update_status(
                f"{total_files} fotoğraftan {len(extracted)} ürün satırı eklendi."
            )

    def _on_tree_double_click(self, event: tk.Event) -> None:
        row_id = self.tree.identify_row(event.y)
        if not row_id:
            return
        self._start_inline_edit(row_id)

    def _start_inline_edit(self, row_id: str) -> None:
        self._destroy_inline_editor()
        bbox = self.tree.bbox(row_id, column="raw")
        if not bbox:
            self._edit_row_dialog(int(row_id))
            return

        x, y, width, height = bbox
        idx = int(row_id)
        entry = ttk.Entry(self.tree)
        entry.insert(0, self._products[idx])
        entry.select_range(0, tk.END)
        entry.place(x=x, y=y, width=width, height=height)
        entry.focus_set()
        self._inline_editor = entry

        def save(_event: Optional[tk.Event] = None) -> None:
            new_val = entry.get().strip()
            self._destroy_inline_editor()
            if new_val:
                self._products[idx] = new_val
                self._refresh_table()
                self.tree.selection_set(str(idx))
                self._update_status("Satır güncellendi.")

        def cancel(_event: Optional[tk.Event] = None) -> None:
            self._destroy_inline_editor()

        entry.bind("<Return>", save)
        entry.bind("<Escape>", cancel)
        entry.bind("<FocusOut>", save)

    def _edit_row_dialog(self, idx: int) -> None:
        updated = simpledialog.askstring(
            "Ürünü Düzenle",
            "Ürün adını düzenleyin (örn: 4 mm DC + 4 mm SİYAH BOYALI CAM):",
            initialvalue=self._products[idx],
            parent=self.root,
        )
        if updated is not None and updated.strip():
            self._products[idx] = updated.strip()
            self._refresh_table()
            self.tree.selection_set(str(idx))
            self._update_status("Satır güncellendi.")

    def _on_add_row(self) -> None:
        value = simpledialog.askstring(
            "Satır Ekle",
            "Ürün adını girin (örn: 4 mm DC + 4 mm SİYAH BOYALI CAM):",
            parent=self.root,
        )
        if value is not None and value.strip():
            self._products.append(value.strip())
            self._refresh_table()
            self._update_status("Yeni satır eklendi.")

    def _on_edit_selected(self) -> None:
        selection = self.tree.selection()
        if not selection:
            messagebox.showinfo("Bilgi", "Düzenlemek için bir satır seçin.")
            return
        self._start_inline_edit(selection[0])

    def _on_delete_selected(self) -> None:
        selection = self.tree.selection()
        if not selection:
            return
        indices = sorted((int(iid) for iid in selection), reverse=True)
        for idx in indices:
            if 0 <= idx < len(self._products):
                self._products.pop(idx)
        self._refresh_table()
        self._update_status(f"{len(indices)} satır silindi.")

    def _on_clear_all(self) -> None:
        if not self._products:
            return
        if messagebox.askyesno("Onay", "Listedeki tüm satırlar silinsin mi?"):
            self._products.clear()
            self._refresh_table()
            self._update_status("Liste temizlendi.")

    def _on_export_excel(self) -> None:
        if not self._products:
            messagebox.showwarning(
                "Liste Boş",
                "Excel'e aktarmak için önce fotoğraf seçin veya satır ekleyin.",
            )
            return

        incomplete_rows = [
            idx
            for idx, product in enumerate(self._products, start=1)
            if len(parse_product(product)) < 2
        ]
        if incomplete_rows:
            rows_str = ", ".join(str(i) for i in incomplete_rows)
            proceed = messagebox.askyesno(
                "Eksik Bileşen Uyarısı",
                f"Şu satırlarda '+' ile ayrılmış ikinci cam bulunmuyor: {rows_str}\n\n"
                "Bu satırlar 'Bitmiş Ürünler' sayfasına eklenmeyecek, yalnızca 'Tek Camlar' "
                "listesine dahil edilecektir.\n\nYine de aktarmak istiyor musunuz?",
            )
            if not proceed:
                return

        save_path = filedialog.asksaveasfilename(
            title="Excel Dosyasını Kaydet",
            defaultextension=".xlsx",
            initialfile="cam_stok_listesi.xlsx",
            filetypes=[("Excel Dosyası", "*.xlsx")],
        )
        if not save_path:
            return

        try:
            label = self.label_var.get()
            dest = export_to_excel(self._products, save_path, label=label)
            finished_df, single_df = build_sheets_data(self._products, label=label)
            combinations_df = build_combinations_df(self._products, label=label)
            self._update_status(f"Excel kaydedildi: {dest}")
            label_note = f"\n• Uygulanan Etiket: {label.strip()}" if label.strip() else ""
            messagebox.showinfo(
                "Aktarım Tamamlandı",
                f"Excel dosyası başarıyla oluşturuldu:\n{dest}\n\n"
                f"• Bitmiş Ürünler: {len(finished_df)} satır\n"
                f"• Tek Camlar (GlassTR Camlar): {len(single_df)} tekil cam\n"
                f"• Cam Kombinasyonları (GlassTR Ürün Katalog): {len(combinations_df)} kombinasyon"
                f"{label_note}",
            )
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("Excel Aktarım Hatası", f"Dosya kaydedilemedi:\n{exc}")

    def _on_open_glasstr_transfer(self) -> None:
        if not self._products:
            messagebox.showwarning(
                "Liste Boş",
                "GlassTR'ye aktarmak için önce fotoğraf/klasör seçin veya satır ekleyin.",
            )
            return
        GlassTRTransferDialog(self.root, self._products, label=self.label_var.get())


class GlassTRTransferDialog(tk.Toplevel):
    """GlassTR Camlar veya Ürün Katalogları bölümüne hızlı boyutlandırmalı doğrudan aktarım penceresi."""

    def __init__(self, parent: tk.Tk, products: Sequence[str], label: str = "") -> None:
        super().__init__(parent)
        self.title("GlassTR'ye Aktar")
        self.geometry("980x660")
        self.minsize(820, 540)
        self.transient(parent)
        self.grab_set()

        self._label = label.strip()
        self._single_items: List[SingleGlassTransferItem] = build_single_glass_transfer_items(
            products,
            label=self._label,
            default_ebat=DEFAULT_EBAT_PRESET,
        )
        self._combo_items: List[CombinationTransferItem] = build_combination_transfer_items(
            products,
            label=self._label,
        )
        self._stop_event = threading.Event()
        self._is_running = False

        self.target_var = tk.StringVar(value="glasses")
        self.ebat_var = tk.StringVar(value=DEFAULT_EBAT_PRESET)
        self.width_var = tk.StringVar(value="3210")
        self.height_var = tk.StringVar(value="2250")
        self.glass_type_var = tk.StringVar(value=GLASS_TYPES[0])
        self.short_code_var = tk.StringVar(value="")
        self.progress_var = tk.StringVar(value="Aktarım hedefini ve ebatları seçip 'Aktarımı Başlat'a tıklayın.")

        self._build_ui()
        self._switch_target()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def _build_ui(self) -> None:
        # 1. Hedef seçimi (Camlar / Ürün Katalogları)
        top_frame = ttk.LabelFrame(self, text="1. Aktarım Hedefi", padding=(12, 8))
        top_frame.pack(fill=tk.X, padx=12, pady=(10, 6))

        self.rb_glasses = ttk.Radiobutton(
            top_frame,
            text=f"Camlar (Tek Camlar — {len(self._single_items)} kayıt)",
            value="glasses",
            variable=self.target_var,
            command=self._switch_target,
        )
        self.rb_glasses.pack(side=tk.LEFT, padx=(0, 18))

        self.rb_catalog = ttk.Radiobutton(
            top_frame,
            text=f"Ürün Katalogları (Cam Kombinasyonları — {len(self._combo_items)} kayıt)",
            value="catalog",
            variable=self.target_var,
            command=self._switch_target,
        )
        self.rb_catalog.pack(side=tk.LEFT)

        if self._label:
            ttk.Label(
                top_frame,
                text=f"Etiket: {self._label}",
                foreground="#1D4ED8",
            ).pack(side=tk.RIGHT)

        # 2. Tek Camlar için hızlı boyutlandırma & cam tipi düzenleme paneli
        self.size_frame = ttk.LabelFrame(
            self,
            text="2. Cam Boyutlandırma (Ebat Varyantı) ve Cam Tipi — Satır seçip tekil veya 'Tümüne Uygula' ile toplu değiştirin",
            padding=(10, 8),
        )
        self.size_frame.pack(fill=tk.X, padx=12, pady=(0, 6))

        row1 = ttk.Frame(self.size_frame)
        row1.pack(fill=tk.X, pady=(0, 6))

        ttk.Label(row1, text="Ebat Tipi:").pack(side=tk.LEFT, padx=(0, 4))
        self.ebat_combo = ttk.Combobox(
            row1,
            textvariable=self.ebat_var,
            values=list(EBAT_PRESETS.keys()),
            state="readonly",
            width=30,
        )
        self.ebat_combo.pack(side=tk.LEFT, padx=(0, 10))
        self.ebat_combo.bind("<<ComboboxSelected>>", self._on_ebat_preset_changed)

        ttk.Label(row1, text="En (mm):").pack(side=tk.LEFT, padx=(0, 4))
        self.width_entry = ttk.Entry(row1, textvariable=self.width_var, width=7)
        self.width_entry.pack(side=tk.LEFT, padx=(0, 8))

        ttk.Label(row1, text="Boy (mm):").pack(side=tk.LEFT, padx=(0, 4))
        self.height_entry = ttk.Entry(row1, textvariable=self.height_var, width=7)
        self.height_entry.pack(side=tk.LEFT, padx=(0, 10))

        self.btn_apply_all_size = ttk.Button(
            row1,
            text="Ebatı Tümüne Uygula",
            command=self._on_apply_size_to_all,
        )
        self.btn_apply_all_size.pack(side=tk.RIGHT)

        row2 = ttk.Frame(self.size_frame)
        row2.pack(fill=tk.X)

        ttk.Label(row2, text="Cam Tipi:").pack(side=tk.LEFT, padx=(0, 4))
        self.glass_type_combo = ttk.Combobox(
            row2,
            textvariable=self.glass_type_var,
            values=list(GLASS_TYPES),
            state="readonly",
            width=18,
        )
        self.glass_type_combo.pack(side=tk.LEFT, padx=(0, 10))

        ttk.Label(row2, text="Kısa Kod:").pack(side=tk.LEFT, padx=(0, 4))
        self.short_code_entry = ttk.Entry(row2, textvariable=self.short_code_var, width=14)
        self.short_code_entry.pack(side=tk.LEFT, padx=(0, 10))

        self.btn_apply_selected = ttk.Button(
            row2,
            text="Seçili Satır(lar)a Uygula",
            command=self._on_apply_to_selected,
        )
        self.btn_apply_selected.pack(side=tk.LEFT)

        ttk.Label(
            row2,
            text="İpucu: Birden fazla camı Ctrl/Shift ile seçip farklı ebat atayabilirsiniz.",
            foreground="#4B5563",
        ).pack(side=tk.RIGHT)

        # Ürün Katalogları bilgi notu (sadece catalog seçiliyken görünür)
        self.catalog_hint = ttk.Label(
            self,
            text=(
                "Not: Ürün Kataloglarına eklenecek cam kombinasyonlarının tek camları "
                "önce GlassTR 'Camlar' bölümünde kayıtlı olmalıdır."
            ),
            foreground="#4B5563",
            padding=(12, 0, 12, 6),
        )

        # 3. Önizleme tablosu
        table_frame = ttk.Frame(self, padding=(12, 0, 12, 6))
        table_frame.pack(fill=tk.BOTH, expand=True)

        self.preview_tree = ttk.Treeview(table_frame, show="headings", selectmode="extended")
        y_scroll = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.preview_tree.yview)
        x_scroll = ttk.Scrollbar(table_frame, orient=tk.HORIZONTAL, command=self.preview_tree.xview)
        self.preview_tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)

        self.preview_tree.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")
        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)
        self.preview_tree.bind("<<TreeviewSelect>>", self._on_preview_select)

        # 4. Canlı aktarım günlüğü
        log_frame = ttk.LabelFrame(self, text="Aktarım Günlüğü", padding=(8, 4))
        log_frame.pack(fill=tk.X, padx=12, pady=(0, 6))

        self.log_text = tk.Text(log_frame, height=5, state=tk.DISABLED, wrap=tk.WORD)
        self.log_text.pack(fill=tk.X)

        # 5. İlerleme çubuğu ve alt butonlar
        bottom_frame = ttk.Frame(self, padding=(12, 4, 12, 10))
        bottom_frame.pack(fill=tk.X)

        self.progressbar = ttk.Progressbar(bottom_frame, mode="determinate", length=220)
        self.progressbar.pack(side=tk.LEFT, padx=(0, 10))

        ttk.Label(bottom_frame, textvariable=self.progress_var, anchor=tk.W).pack(
            side=tk.LEFT, fill=tk.X, expand=True
        )

        self.btn_close = ttk.Button(bottom_frame, text="Kapat", command=self._on_close)
        self.btn_close.pack(side=tk.RIGHT, padx=(6, 0))

        self.btn_stop = ttk.Button(
            bottom_frame,
            text="Durdur",
            command=self._on_stop_transfer,
            state=tk.DISABLED,
        )
        self.btn_stop.pack(side=tk.RIGHT, padx=(6, 0))

        self.btn_start = ttk.Button(
            bottom_frame,
            text="Aktarımı Başlat",
            command=self._on_start_transfer,
        )
        self.btn_start.pack(side=tk.RIGHT)

    def _switch_target(self) -> None:
        target = self.target_var.get()
        for row_id in self.preview_tree.get_children():
            self.preview_tree.delete(row_id)

        if target == "glasses":
            self.catalog_hint.pack_forget()
            if not self.size_frame.winfo_ismapped():
                self.size_frame.pack(fill=tk.X, padx=12, pady=(0, 6), before=self.preview_tree.master)
            cols = ("idx", "name", "thickness", "glass_type", "short_code", "ebat_type", "dims")
            self.preview_tree.configure(columns=cols)
            headers = [
                ("idx", "#", 40),
                ("name", "Tek Cam (Ürün Adı)", 240),
                ("thickness", "Kalınlık", 65),
                ("glass_type", "Cam Tipi", 120),
                ("short_code", "Kısa Kod", 95),
                ("ebat_type", "Ebat Tipi", 210),
                ("dims", "En × Boy (mm)", 115),
            ]
            for col_id, title, width in headers:
                self.preview_tree.heading(col_id, text=title)
                self.preview_tree.column(col_id, width=width, anchor=tk.CENTER if col_id in {"idx", "thickness", "dims"} else tk.W)
            for idx, item in enumerate(self._single_items, start=1):
                self.preview_tree.insert(
                    "",
                    tk.END,
                    iid=str(idx - 1),
                    values=(
                        idx,
                        item.name,
                        item.thickness,
                        item.glass_type,
                        item.short_code,
                        item.ebat_type,
                        f"{item.width_mm} × {item.height_mm}",
                    ),
                )
        else:
            self.size_frame.pack_forget()
            if not self.catalog_hint.winfo_ismapped():
                self.catalog_hint.pack(fill=tk.X, before=self.preview_tree.master)
            cols = ("idx", "structure", "cam1", "cam2", "title")
            self.preview_tree.configure(columns=cols)
            headers = [
                ("idx", "#", 40),
                ("structure", "Ürün Yapısı", 105),
                ("cam1", "Cam 1", 215),
                ("cam2", "Cam 2", 215),
                ("title", "Ürün Adı", 300),
            ]
            for col_id, title, width in headers:
                self.preview_tree.heading(col_id, text=title)
                self.preview_tree.column(col_id, width=width, anchor=tk.CENTER if col_id == "idx" else tk.W)
            for idx, item in enumerate(self._combo_items, start=1):
                c1 = f"{item.layers[0][0]}{' (Temper)' if item.layers[0][1] else ''}" if len(item.layers) >= 1 else ""
                c2 = f"{item.layers[1][0]}{' (Temper)' if item.layers[1][1] else ''}" if len(item.layers) >= 2 else ""
                self.preview_tree.insert(
                    "",
                    tk.END,
                    iid=str(idx - 1),
                    values=(idx, item.structure, c1, c2, item.product_title),
                )

    def _on_ebat_preset_changed(self, _event=None) -> None:
        preset = self.ebat_var.get()
        w, h = EBAT_PRESETS.get(preset, (0, 0))
        if w > 0 and h > 0:
            self.width_var.set(str(w))
            self.height_var.set(str(h))

    def _on_preview_select(self, _event=None) -> None:
        if self.target_var.get() != "glasses":
            return
        sel = self.preview_tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        if 0 <= idx < len(self._single_items):
            item = self._single_items[idx]
            self.ebat_var.set(item.ebat_type)
            self.width_var.set(str(item.width_mm))
            self.height_var.set(str(item.height_mm))
            self.glass_type_var.set(item.glass_type)
            self.short_code_var.set(item.short_code)

    def _parse_dimensions(self) -> Optional[tuple[int, int]]:
        try:
            w = int(self.width_var.get().strip())
            h = int(self.height_var.get().strip())
            if w <= 0 or h <= 0:
                raise ValueError
            return w, h
        except ValueError:
            messagebox.showwarning("Geçersiz Ebat", "En ve Boy değerleri 0'dan büyük tam sayı (mm) olmalıdır.", parent=self)
            return None

    def _on_apply_size_to_all(self) -> None:
        dims = self._parse_dimensions()
        if dims is None:
            return
        w, h = dims
        ebat = self.ebat_var.get()
        for item in self._single_items:
            item.ebat_type = ebat
            item.width_mm = w
            item.height_mm = h
        self._switch_target()
        self._append_log(f"Tüm tek camlara ebat uygulandı: {ebat} ({w} × {h} mm)")

    def _on_apply_to_selected(self) -> None:
        sel = self.preview_tree.selection()
        if not sel:
            messagebox.showinfo("Satır Seçin", "Önce tablodan en az bir tek cam satırı seçin.", parent=self)
            return
        dims = self._parse_dimensions()
        if dims is None:
            return
        w, h = dims
        ebat = self.ebat_var.get()
        gtype = self.glass_type_var.get()
        scode = self.short_code_var.get().strip()

        for row_id in sel:
            idx = int(row_id)
            if 0 <= idx < len(self._single_items):
                item = self._single_items[idx]
                item.ebat_type = ebat
                item.width_mm = w
                item.height_mm = h
                if gtype in GLASS_TYPES:
                    item.glass_type = gtype
                if len(sel) == 1 and scode:
                    item.short_code = scode

        self._switch_target()
        for row_id in sel:
            if self.preview_tree.exists(row_id):
                self.preview_tree.selection_add(row_id)

    def _append_log(self, msg: str) -> None:
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.insert(tk.END, msg + "\n")
        self.log_text.see(tk.END)
        self.log_text.configure(state=tk.DISABLED)

    def _set_running(self, running: bool) -> None:
        self._is_running = running
        ctrl_state = tk.DISABLED if running else tk.NORMAL
        for widget in (
            self.rb_glasses,
            self.rb_catalog,
            self.ebat_combo,
            self.width_entry,
            self.height_entry,
            self.glass_type_combo,
            self.short_code_entry,
            self.btn_apply_all_size,
            self.btn_apply_selected,
            self.btn_start,
            self.btn_close,
        ):
            widget.configure(state=ctrl_state)
        self.btn_stop.configure(state=tk.NORMAL if running else tk.DISABLED)

    def _on_start_transfer(self) -> None:
        target = self.target_var.get()
        items = self._single_items if target == "glasses" else self._combo_items
        if not items:
            messagebox.showwarning("Kayıt Yok", "Seçili hedef için aktarılacak kayıt bulunamadı.", parent=self)
            return

        self._stop_event.clear()
        self._set_running(True)
        self.progressbar.configure(maximum=len(items), value=0)
        self._append_log(
            f"--- GlassTR {'Camlar' if target == 'glasses' else 'Ürün Katalogları'} aktarımı başlatılıyor ({len(items)} kayıt) ---"
        )

        worker = threading.Thread(
            target=self._transfer_worker,
            args=(target,),
            daemon=True,
        )
        worker.start()

    def _on_stop_transfer(self) -> None:
        self._stop_event.set()
        self.progress_var.set("Durduruluyor...")

    def _transfer_worker(self, target: str) -> None:
        automator = GlassTRAutomator(
            log_callback=lambda m: self.after(0, self._append_log, m),
            progress_callback=lambda c, t, m: self.after(0, self._on_progress, c, t, m),
            stop_event=self._stop_event,
        )
        try:
            if target == "glasses":
                summary = automator.transfer_single_glasses(list(self._single_items))
            else:
                summary = automator.transfer_combinations(list(self._combo_items))
            self.after(0, self._on_transfer_done, summary, None)
        except ImportError:
            self.after(
                0,
                self._on_transfer_done,
                None,
                "Playwright kütüphanesi kurulu değil. Kurmak için: pip install playwright",
            )
        except Exception as exc:  # noqa: BLE001
            self.after(0, self._on_transfer_done, None, str(exc))

    def _on_progress(self, current: int, total: int, message: str) -> None:
        self.progressbar.configure(maximum=max(total, 1), value=current)
        self.progress_var.set(message)

    def _on_transfer_done(self, summary: Optional[TransferSummary], error: Optional[str]) -> None:
        self._set_running(False)
        if error:
            self.progress_var.set("Aktarım hata ile sonlandı.")
            self._append_log(f"HATA: {error}")
            messagebox.showerror("GlassTR Aktarım Hatası", error, parent=self)
            return

        assert summary is not None
        status_text = (
            f"Tamamlandı: {summary.added}/{summary.total} eklendi"
            + (f", {summary.failed} hata" if summary.failed else "")
            + (" (durduruldu)" if summary.stopped else "")
        )
        self.progress_var.set(status_text)
        self._append_log(f"--- {status_text} ---")
        messagebox.showinfo("GlassTR Aktarımı Bitti", status_text, parent=self)

    def _on_close(self) -> None:
        if self._is_running:
            messagebox.showinfo("Aktarım Devam Ediyor", "Kapatmak için önce 'Durdur' butonuna basın.", parent=self)
            return
        self.destroy()


def main() -> None:
    root = tk.Tk()
    GlassStockApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
