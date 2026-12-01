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


def main() -> None:
    root = tk.Tk()
    GlassStockApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
