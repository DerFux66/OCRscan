#!/usr/bin/env python3
"""Scan-OCR-App

Scannt Dokumente ueber einen Windows-Scanner (WIA, z. B. Plustek SmartOffice PS283),
optional mit OCR (Tesseract) und legt das Ergebnis als PDF mit eingebettetem,
durchsuchbarem Text ab (z. B. im Synology Drive Ordner).

Ablauf pro Job:
  1. Scanner und Scaneigenschaften waehlen
  2. "Scannen" -> alle Seiten aus dem Einzug werden uebernommen
  3. Weitere Stapel mit "Weiterscannen" uebernehmen
  4. "Fertig" -> OCR -> PDF wird im Zielordner abgelegt, naechster Job beginnt
"""

import io
import os
import queue
import tempfile
import threading
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, ttk

WIA_FORMAT_PNG = "{B96B3CAE-0728-11D3-9D7B-0000F81EF32E}"  # PNG-Bildformat

MODE_COLOR_VALUE = {"Farbe": 1, "Graustufen": 2, "Schwarz-Weiß": 4}
MODE_BIT_OPTIONS = {
    "Farbe": ["24 Bit"],
    "Graustufen": ["8 Bit"],
    "Schwarz-Weiß": ["1 Bit"],
}
MODE_BIT_VALUE = {"24 Bit": 24, "8 Bit": 8, "1 Bit": 1}
OCR_LANGS = {"Deutsch": "deu", "Englisch": "eng", "Deutsch + Englisch": "deu+eng"}


def wia_available() -> bool:
    try:
        import win32com.client  # noqa: F401

        return True
    except ImportError:
        return False


def tesseract_available() -> bool:
    try:
        import pytesseract

        pytesseract.get_tesseract_version()
        return True
    except Exception:
        return False


def list_scanners():
    """Liefert [(device_id, name)] aller WIA-Geraete."""
    import win32com.client

    dm = win32com.client.Dispatch("WIA.DeviceManager")
    scanners = []
    for info in dm.DeviceInfos:
        try:
            name = info.Properties("Name").Value
        except Exception:
            name = info.DeviceID
        scanners.append((info.DeviceID, name))
    return scanners


def _set_prop(item, name, value):
    """Setzt eine WIA-Eigenschaft, falls der Treiber sie unterstuetzt."""
    try:
        item.Properties(name).Value = value
    except Exception:
        pass


def scan_batch(device_id, mode, bits, out_dir):
    """Zieht alle aktuell eingelegten Seiten (Einzug) und speichert sie als PNG.

    Liefert die Liste der gespeicherten Dateipfade. Leere Zufuhr beendet die Schleife.
    """
    import win32com.client

    dm = win32com.client.Dispatch("WIA.DeviceManager")
    device = None
    for info in dm.DeviceInfos:
        if info.DeviceID == device_id:
            device = info.Connect()
            break
    if device is None:
        raise RuntimeError("Scanner wurde nicht gefunden.")

    item = device.Items[1]  # erstes Scan-Item (Flachbett/Einzug)
    _set_prop(item, "Color Mode", MODE_COLOR_VALUE[mode])
    _set_prop(item, "Current Intent", MODE_COLOR_VALUE[mode])
    _set_prop(item, "Bits Per Pixel", MODE_BIT_VALUE[bits])
    _set_prop(item, "Format", WIA_FORMAT_PNG)

    files = []
    index = 0
    while True:
        index += 1
        try:
            image = item.Transfer(WIA_FORMAT_PNG)
        except Exception:
            break  # Einzug leer -> Stapel fertig
        path = os.path.join(out_dir, f"seite_{index:03d}.png")
        data = bytes(bytearray(image.FileData))
        with open(path, "wb") as f:
            f.write(data)
        files.append(path)
    return files


def make_pdf(image_paths, out_path, lang, use_ocr):
    """Erzeugt das PDF. Mit OCR mit unsichtbarer Textebene, sonst reines Bild-PDF."""
    if use_ocr:
        import pytesseract
        from pypdf import PdfReader, PdfWriter

        writer = PdfWriter()
        for p in image_paths:
            pdf_bytes = pytesseract.image_to_pdf_or_image(
                p, lang=lang, config="--psm 3"
            )
            reader = PdfReader(io.BytesIO(pdf_bytes))
            for page in reader.pages:
                writer.add_page(page)
        with open(out_path, "wb") as f:
            writer.write(f)
    else:
        import img2pdf

        with open(out_path, "wb") as f:
            f.write(img2pdf.convert(image_paths))


class ScanOcrApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Scan-OCR-App")
        self.geometry("640x560")

        self.msg_queue = queue.Queue()
        self.job_pages = []  # Dateipfade des aktuellen Jobs
        self.busy = False
        self.tmp_dir = tempfile.mkdtemp(prefix="scanocr_")

        self._build_ui()
        self.after(100, self._poll_queue)
        self._refresh_scanners()

    # ---------- UI ----------

    def _build_ui(self):
        pad = {"padx": 8, "pady": 4}

        box = ttk.LabelFrame(self, text="Scanner & Einstellungen")
        box.pack(fill="x", padx=8, pady=8)

        ttk.Label(box, text="Scanner:").grid(row=0, column=0, sticky="w", **pad)
        self.scanner_var = tk.StringVar()
        self.scanner_box = ttk.Combobox(
            box, textvariable=self.scanner_var, state="readonly", width=45
        )
        self.scanner_box.grid(row=0, column=1, sticky="w", **pad)
        ttk.Button(box, text="Aktualisieren", command=self._refresh_scanners).grid(
            row=0, column=2, **pad
        )

        ttk.Label(box, text="Modus:").grid(row=1, column=0, sticky="w", **pad)
        self.mode_var = tk.StringVar(value="Farbe")
        mode_frame = ttk.Frame(box)
        mode_frame.grid(row=1, column=1, sticky="w", **pad)
        for m in MODE_COLOR_VALUE:
            ttk.Radiobutton(
                mode_frame, text=m, variable=self.mode_var, value=m,
                command=self._sync_bits,
            ).pack(side="left", padx=4)

        ttk.Label(box, text="Farbtiefe:").grid(row=2, column=0, sticky="w", **pad)
        self.bits_var = tk.StringVar(value="24 Bit")
        self.bits_box = ttk.Combobox(
            box, textvariable=self.bits_var, state="readonly", width=12
        )
        self.bits_box.grid(row=2, column=1, sticky="w", **pad)
        self._sync_bits()

        self.ocr_var = tk.BooleanVar(value=tesseract_available())
        self.ocr_check = ttk.Checkbutton(
            box, text="OCR - durchsuchbares PDF (Tesseract erforderlich)",
            variable=self.ocr_var,
        )
        self.ocr_check.grid(row=3, column=0, columnspan=3, sticky="w", **pad)
        if not tesseract_available():
            self.ocr_var.set(False)
            self.ocr_check.config(state="disabled")
            ttk.Label(
                box, text="Tesseract nicht gefunden - nur Bild-PDF moeglich.",
                foreground="gray",
            ).grid(row=4, column=0, columnspan=3, sticky="w", **pad)

        ttk.Label(box, text="OCR-Sprache:").grid(row=5, column=0, sticky="w", **pad)
        self.lang_var = tk.StringVar(value="Deutsch")
        ttk.Combobox(
            box, textvariable=self.lang_var, values=list(OCR_LANGS), state="readonly",
            width=20,
        ).grid(row=5, column=1, sticky="w", **pad)

        ttk.Label(box, text="Zielordner:").grid(row=6, column=0, sticky="w", **pad)
        self.out_var = tk.StringVar(
            value=os.path.join(os.path.expanduser("~"), "SynologyDrive", "Scans")
        )
        ttk.Entry(box, textvariable=self.out_var, width=45).grid(
            row=6, column=1, sticky="w", **pad
        )
        ttk.Button(box, text="...", command=self._browse_out).grid(row=6, column=2, **pad)

        job = ttk.LabelFrame(self, text="Aktueller Job")
        job.pack(fill="both", expand=True, padx=8, pady=8)

        self.page_label = ttk.Label(job, text="0 Seiten gescannt")
        self.page_label.pack(anchor="w", padx=8, pady=4)

        btn_frame = ttk.Frame(job)
        btn_frame.pack(fill="x", padx=8, pady=4)
        self.scan_btn = ttk.Button(
            btn_frame, text="Scannen", command=self._start_scan
        )
        self.scan_btn.pack(side="left", padx=4)
        self.more_btn = ttk.Button(
            btn_frame, text="Weiterscannen", command=self._start_scan
        )
        self.more_btn.pack(side="left", padx=4)
        self.done_btn = ttk.Button(
            btn_frame, text="Fertig - PDF speichern", command=self._finish_job
        )
        self.done_btn.pack(side="left", padx=4)
        ttk.Button(btn_frame, text="Job verwerfen", command=self._discard_job).pack(
            side="left", padx=4
        )

        self.progress = ttk.Progressbar(job, mode="indeterminate")
        self.progress.pack(fill="x", padx=8, pady=4)

        self.log = tk.Text(job, height=10, state="disabled")
        self.log.pack(fill="both", expand=True, padx=8, pady=4)

    def _sync_bits(self):
        self.bits_box.config(values=MODE_BIT_OPTIONS[self.mode_var.get()])
        self.bits_var.set(MODE_BIT_OPTIONS[self.mode_var.get()][0])

    def _browse_out(self):
        d = filedialog.askdirectory(initialdir=self.out_var.get() or os.path.expanduser("~"))
        if d:
            self.out_var.set(d)

    def _refresh_scanners(self):
        if not wia_available():
            self.scanner_box.config(values=[])
            self.scanner_var.set("(nur auf Windows mit pywin32 verfuegbar)")
            return
        try:
            scanners = list_scanners()
            names = [n for _, n in scanners]
            self.scanner_box.config(values=names)
            self._scanner_ids = [i for i, _ in scanners]
            if names:
                self.scanner_box.current(0)
        except Exception as e:
            self._log(f"Scanner-Suche fehlgeschlagen: {e}")

    # ---------- Logik ----------

    def _log(self, msg):
        self.log.config(state="normal")
        self.log.insert("end", msg + "\n")
        self.log.see("end")
        self.log.config(state="disabled")

    def _selected_device_id(self):
        idx = self.scanner_box.current()
        if idx < 0 or not getattr(self, "_scanner_ids", None):
            raise RuntimeError("Bitte zuerst einen Scanner auswaehlen.")
        return self._scanner_ids[idx]

    def _set_busy(self, busy):
        self.busy = busy
        state = "disabled" if busy else "normal"
        for b in (self.scan_btn, self.more_btn, self.done_btn):
            b.config(state=state)
        if busy:
            self.progress.start(12)
        else:
            self.progress.stop()

    def _start_scan(self):
        if self.busy:
            return
        if not wia_available():
            messagebox.showerror(
                "Nicht möglich", "WIA/pywin32 ist nicht verfügbar (nur Windows)."
            )
            return
        self._set_busy(True)
        self._log("Scan läuft ...")
        threading.Thread(target=self._scan_worker, daemon=True).start()

    def _scan_worker(self):
        try:
            device_id = self._selected_device_id()
            files = scan_batch(
                device_id,
                self.mode_var.get(),
                self.bits_var.get(),
                self.tmp_dir,
            )
            self.msg_queue.put(("scanned", files))
        except Exception as e:
            self.msg_queue.put(("error", str(e)))

    def _finish_job(self):
        if self.busy:
            return
        if not self.job_pages:
            messagebox.showinfo("Hinweis", "Es wurden noch keine Seiten gescannt.")
            return
        out_dir = self.out_var.get().strip()
        if not out_dir:
            messagebox.showerror("Fehler", "Bitte einen Zielordner angeben.")
            return
        os.makedirs(out_dir, exist_ok=True)
        name = "scan_" + datetime.now().strftime("%Y%m%d_%H%M%S") + ".pdf"
        out_path = os.path.join(out_dir, name)
        use_ocr = self.ocr_var.get()
        lang = OCR_LANGS[self.lang_var.get()]
        pages = list(self.job_pages)
        self._set_busy(True)
        self._log(f"PDF wird erstellt ({len(pages)} Seiten, OCR={use_ocr}) ...")
        threading.Thread(
            target=self._pdf_worker, args=(pages, out_path, lang, use_ocr), daemon=True
        ).start()

    def _pdf_worker(self, pages, out_path, lang, use_ocr):
        try:
            make_pdf(pages, out_path, lang, use_ocr)
            self.msg_queue.put(("done", out_path))
        except Exception as e:
            self.msg_queue.put(("error", str(e)))

    def _discard_job(self):
        if self.busy:
            return
        for p in self.job_pages:
            try:
                os.remove(p)
            except OSError:
                pass
        self.job_pages = []
        self._update_page_label()
        self._log("Job verworfen.")

    def _update_page_label(self):
        n = len(self.job_pages)
        self.page_label.config(
            text=f"{n} Seite{'n' if n != 1 else ''} gescannt"
        )

    def _poll_queue(self):
        try:
            while True:
                kind, payload = self.msg_queue.get_nowait()
                if kind == "scanned":
                    self.job_pages.extend(payload)
                    self._update_page_label()
                    self._log(f"{len(payload)} Seite(n) übernommen "
                              f"(gesamt {len(self.job_pages)}). 'Weiterscannen' für mehr, "
                              "'Fertig' zum Speichern.")
                    self._set_busy(False)
                elif kind == "done":
                    self._log(f"Fertig: {payload}")
                    messagebox.showinfo("Fertig", f"PDF gespeichert:\n{payload}")
                    self._discard_job_silent()
                    self._set_busy(False)
                elif kind == "error":
                    self._log(f"Fehler: {payload}")
                    messagebox.showerror("Fehler", payload)
                    self._set_busy(False)
        except queue.Empty:
            pass
        self.after(150, self._poll_queue)

    def _discard_job_silent(self):
        for p in self.job_pages:
            try:
                os.remove(p)
            except OSError:
                pass
        self.job_pages = []
        self._update_page_label()


def main():
    app = ScanOcrApp()
    app.mainloop()


if __name__ == "__main__":
    main()
