"""
DiscBurner - burn and read CD / DVD / Blu-ray discs on Windows.

Setup:   pip install pywin32
Run:     python DiscBurner.py
Build:   pip install pyinstaller
         pyinstaller --onefile --noconsole DiscBurner.py
"""
import os
import shutil
import subprocess
import tempfile
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import pythoncom
import win32com.client

MEDIA = {
    0: "Unknown / no disc", 1: "CD-ROM", 2: "CD-R", 3: "CD-RW", 4: "DVD-ROM",
    5: "DVD-RAM", 6: "DVD+R", 7: "DVD+RW", 8: "DVD+R DL", 9: "DVD-R",
    10: "DVD-RW", 11: "DVD-R DL", 12: "DVD (dual layer)", 13: "HD DVD-ROM",
    14: "HD DVD-R", 15: "HD DVD-RAM", 16: "BD-ROM", 17: "BD-R", 18: "BD-RE",
}
ACTIONS = {1: "Validating media", 2: "Formatting", 3: "Initializing hardware",
           4: "Calibrating laser", 5: "Writing data", 6: "Finalizing",
           7: "Completed", 8: "Verifying"}

_progress_cb = None  # set by the burn thread; called from IMAPI events


class FormatEvents:
    def OnUpdate(self, obj, progress):
        if _progress_cb is None:
            return
        try:
            p = win32com.client.Dispatch(progress)
            action = p.CurrentAction
            pct = None
            if action == 5 and p.SectorCount:
                pct = 100.0 * (p.LastWrittenLba - p.StartLba) / p.SectorCount
            _progress_cb(ACTIONS.get(action, "Working"), pct, p.RemainingTime)
        except Exception:
            pass


def list_drives():
    """Return [(label, unique_id)] for every optical drive."""
    drives = []
    master = win32com.client.Dispatch("IMAPI2.MsftDiscMaster2")
    for i in range(master.Count):
        uid = master.Item(i)
        rec = win32com.client.Dispatch("IMAPI2.MsftDiscRecorder2")
        rec.InitializeDiscRecorder(uid)
        letters = ", ".join(rec.VolumePathNames) if rec.VolumePathNames else "?"
        name = f"{letters}  {rec.VendorId.strip()} {rec.ProductId.strip()}"
        drives.append((name, uid, (rec.VolumePathNames or ["?"])[0]))
    return drives


def make_recorder(uid):
    rec = win32com.client.Dispatch("IMAPI2.MsftDiscRecorder2")
    rec.InitializeDiscRecorder(uid)
    return rec


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Disc Burner")
        self.geometry("720x560")
        self.drives = []
        self.items = []  # file / folder paths to burn
        self.busy = False
        self._build_ui()
        self.refresh_drives()

    # ---------- UI ----------
    def _build_ui(self):
        top = ttk.Frame(self, padding=10)
        top.pack(fill="x")
        ttk.Label(top, text="Drive:").pack(side="left")
        self.drive_var = tk.StringVar()
        self.drive_box = ttk.Combobox(top, textvariable=self.drive_var,
                                      state="readonly", width=45)
        self.drive_box.pack(side="left", padx=6)
        self.drive_box.bind("<<ComboboxSelected>>", lambda e: self.update_media())
        ttk.Button(top, text="Refresh", command=self.refresh_drives).pack(side="left")
        ttk.Button(top, text="Eject", command=self.eject).pack(side="left", padx=6)
        self.media_lbl = ttk.Label(self, text="Disc: -", padding=(10, 0))
        self.media_lbl.pack(anchor="w")

        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=10, pady=10)

        # Burn tab
        burn = ttk.Frame(nb, padding=10)
        nb.add(burn, text="Burn disc")
        row = ttk.Frame(burn)
        row.pack(fill="x")
        ttk.Button(row, text="Add files", command=self.add_files).pack(side="left")
        ttk.Button(row, text="Add folder", command=self.add_folder).pack(side="left", padx=6)
        ttk.Button(row, text="Remove", command=self.remove_item).pack(side="left")
        ttk.Button(row, text="Clear", command=self.clear_items).pack(side="left", padx=6)
        self.listbox = tk.Listbox(burn, height=10, selectmode="extended")
        self.listbox.pack(fill="both", expand=True, pady=8)
        row2 = ttk.Frame(burn)
        row2.pack(fill="x")
        ttk.Label(row2, text="Disc name:").pack(side="left")
        self.label_var = tk.StringVar(value="MY_DISC")
        ttk.Entry(row2, textvariable=self.label_var, width=20).pack(side="left", padx=6)
        self.eject_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(row2, text="Eject when done", variable=self.eject_var).pack(side="left", padx=10)
        ttk.Button(row2, text="Burn", command=self.start_burn).pack(side="right")
        self.size_lbl = ttk.Label(burn, text="Selected: 0 MB")
        self.size_lbl.pack(anchor="w")

        # ISO / erase tab
        tools = ttk.Frame(nb, padding=10)
        nb.add(tools, text="ISO & erase")
        ttk.Button(tools, text="Burn an ISO image...", command=self.burn_iso).pack(anchor="w", pady=4)
        ttk.Label(tools, text="Opens the Windows disc image burner (works for CD, DVD and Blu-ray).").pack(anchor="w")
        ttk.Separator(tools).pack(fill="x", pady=12)
        self.full_erase = tk.BooleanVar(value=False)
        ttk.Checkbutton(tools, text="Full erase (slower)", variable=self.full_erase).pack(anchor="w")
        ttk.Button(tools, text="Erase rewritable disc (CD-RW / DVD-RW / BD-RE)",
                   command=self.start_erase).pack(anchor="w", pady=4)

        # Read tab
        read = ttk.Frame(nb, padding=10)
        nb.add(read, text="Read disc")
        ttk.Button(read, text="Copy everything from disc to a folder...",
                   command=self.start_copy).pack(anchor="w", pady=4)
        ttk.Button(read, text="Open disc in Explorer", command=self.open_disc).pack(anchor="w", pady=4)
        self.tree = tk.Listbox(read, height=12)
        self.tree.pack(fill="both", expand=True, pady=8)
        ttk.Button(read, text="List disc contents", command=self.list_disc).pack(anchor="w")

        # status
        self.bar = ttk.Progressbar(self, maximum=100)
        self.bar.pack(fill="x", padx=10)
        self.status = ttk.Label(self, text="Ready", padding=10)
        self.status.pack(anchor="w")

    # ---------- helpers ----------
    def set_status(self, text, pct=None):
        def _do():
            self.status.config(text=text)
            if pct is not None:
                self.bar["value"] = pct
        self.after(0, _do)

    def current_drive(self):
        i = self.drive_box.current()
        return self.drives[i] if i >= 0 else None

    def refresh_drives(self):
        try:
            self.drives = list_drives()
        except Exception as e:
            messagebox.showerror("Error", f"Could not read drives:\n{e}")
            self.drives = []
        self.drive_box["values"] = [d[0] for d in self.drives]
        if self.drives:
            self.drive_box.current(0)
            self.update_media()
        else:
            self.media_lbl.config(text="No optical drive found")

    def update_media(self):
        d = self.current_drive()
        if not d:
            return
        try:
            rec = make_recorder(d[1])
            fmt = win32com.client.Dispatch("IMAPI2.MsftDiscFormat2Data")
            fmt.Recorder = rec
            if not fmt.IsCurrentMediaSupported(rec):
                self.media_lbl.config(text="Disc: none, or not writable by this drive")
                return
            kind = MEDIA.get(fmt.CurrentPhysicalMediaType, "Unknown")
            blank = "blank" if fmt.MediaHeuristicallyBlank else "contains data"
            self.media_lbl.config(text=f"Disc: {kind} ({blank})")
        except Exception:
            self.media_lbl.config(text="Disc: none, or drive not ready")

    def eject(self):
        d = self.current_drive()
        if d:
            try:
                make_recorder(d[1]).EjectMedia()
            except Exception as e:
                messagebox.showerror("Eject failed", str(e))

    # ---------- file list ----------
    def _refresh_list(self):
        self.listbox.delete(0, "end")
        total = 0
        for p in self.items:
            self.listbox.insert("end", p)
            if os.path.isfile(p):
                total += os.path.getsize(p)
            else:
                for r, _, fs in os.walk(p):
                    for f in fs:
                        try:
                            total += os.path.getsize(os.path.join(r, f))
                        except OSError:
                            pass
        self.size_lbl.config(text=f"Selected: {total / 1024 / 1024:,.1f} MB")

    def add_files(self):
        for f in filedialog.askopenfilenames():
            if f not in self.items:
                self.items.append(f)
        self._refresh_list()

    def add_folder(self):
        f = filedialog.askdirectory()
        if f and f not in self.items:
            self.items.append(f)
            self._refresh_list()

    def remove_item(self):
        for i in reversed(self.listbox.curselection()):
            del self.items[i]
        self._refresh_list()

    def clear_items(self):
        self.items.clear()
        self._refresh_list()

    # ---------- burning ----------
    def start_burn(self):
        d = self.current_drive()
        if self.busy or not d:
            return
        if not self.items:
            messagebox.showinfo("Nothing to burn", "Add some files or folders first.")
            return
        if not messagebox.askyesno("Burn", "Start burning? This cannot be undone."):
            return
        self.busy = True
        threading.Thread(target=self._burn_worker, args=(d[1], list(self.items),
                         self.label_var.get().strip() or "DISC",
                         self.eject_var.get()), daemon=True).start()

    def _burn_worker(self, uid, items, label, eject):
        global _progress_cb
        pythoncom.CoInitializeEx(pythoncom.COINIT_MULTITHREADED)
        staging = None
        try:
            rec = make_recorder(uid)
            fmt = win32com.client.DispatchWithEvents("IMAPI2.MsftDiscFormat2Data", FormatEvents)
            fmt.Recorder = rec
            fmt.ClientName = "DiscBurner"
            if not fmt.IsCurrentMediaSupported(rec):
                raise RuntimeError("No writable disc in the drive.")
            if not fmt.MediaHeuristicallyBlank:
                raise RuntimeError("The disc is not blank. Erase it first (rewritable discs only) "
                                   "or insert a blank disc.")

            self.set_status("Preparing files...", 0)
            fsi = win32com.client.Dispatch("IMAPI2FS.MsftFileSystemImage")
            fsi.ChooseImageDefaultsForMediaType(fmt.CurrentPhysicalMediaType)
            fsi.VolumeName = label[:16]
            staging = tempfile.mkdtemp(prefix="discburn_")
            loose = os.path.join(staging, "files")
            os.makedirs(loose)
            have_loose = False
            for p in items:
                if os.path.isdir(p):
                    fsi.Root.AddTree(p, True)
                else:
                    dest = os.path.join(loose, os.path.basename(p))
                    try:
                        os.link(p, dest)
                    except OSError:
                        shutil.copy2(p, dest)
                    have_loose = True
            if have_loose:
                fsi.Root.AddTree(loose, False)

            result = fsi.CreateResultImage()
            stream = result.ImageStream

            def cb(action, pct, remaining):
                txt = action + (f" - {remaining}s left" if remaining else "")
                self.set_status(txt, pct)
            _progress_cb = cb

            fmt.Write(stream)
            self.set_status("Burn complete.", 100)
            if eject:
                rec.EjectMedia()
            self.after(0, lambda: messagebox.showinfo("Done", "Disc burned successfully."))
        except Exception as e:
            msg = str(e)
            self.set_status("Failed", 0)
            self.after(0, lambda: messagebox.showerror("Burn failed", msg))
        finally:
            _progress_cb = None
            if staging:
                shutil.rmtree(staging, ignore_errors=True)
            pythoncom.CoUninitialize()
            self.busy = False
            self.after(0, self.update_media)

    def burn_iso(self):
        d = self.current_drive()
        iso = filedialog.askopenfilename(filetypes=[("Disc images", "*.iso *.img")])
        if iso and d:
            subprocess.Popen(["isoburn.exe", d[2].rstrip("\\"), iso])

    def start_erase(self):
        d = self.current_drive()
        if self.busy or not d:
            return
        if not messagebox.askyesno("Erase", "ALL data on the disc will be lost. Continue?"):
            return
        self.busy = True

        def work(uid, full):
            pythoncom.CoInitializeEx(pythoncom.COINIT_MULTITHREADED)
            try:
                rec = make_recorder(uid)
                er = win32com.client.Dispatch("IMAPI2.MsftDiscFormat2Erase")
                er.Recorder = rec
                er.ClientName = "DiscBurner"
                if not er.IsCurrentMediaSupported(rec):
                    raise RuntimeError("Disc is missing or cannot be erased (not rewritable).")
                er.FullErase = full
                self.set_status("Erasing... this can take a few minutes", 50)
                er.EraseMedia()
                self.set_status("Erase complete.", 100)
            except Exception as e:
                msg = str(e)
                self.set_status("Erase failed", 0)
                self.after(0, lambda: messagebox.showerror("Erase failed", msg))
            finally:
                pythoncom.CoUninitialize()
                self.busy = False
                self.after(0, self.update_media)

        threading.Thread(target=work, args=(d[1], self.full_erase.get()), daemon=True).start()

    # ---------- reading ----------
    def list_disc(self):
        d = self.current_drive()
        self.tree.delete(0, "end")
        if not d:
            return
        try:
            for r, dirs, files in os.walk(d[2]):
                for name in dirs + files:
                    self.tree.insert("end", os.path.join(r, name))
        except OSError as e:
            messagebox.showerror("Read failed", str(e))

    def open_disc(self):
        d = self.current_drive()
        if d:
            os.startfile(d[2])

    def start_copy(self):
        d = self.current_drive()
        if self.busy or not d:
            return
        dest = filedialog.askdirectory(title="Choose a destination folder")
        if not dest:
            return
        self.busy = True

        def work():
            try:
                files = []
                for r, _, fs in os.walk(d[2]):
                    files += [os.path.join(r, f) for f in fs]
                if not files:
                    raise RuntimeError("No readable files on the disc.")
                bad = 0
                for n, src in enumerate(files, 1):
                    rel = os.path.relpath(src, d[2])
                    out = os.path.join(dest, rel)
                    os.makedirs(os.path.dirname(out), exist_ok=True)
                    try:
                        shutil.copy2(src, out)
                    except OSError:
                        bad += 1
                    self.set_status(f"Copying {n}/{len(files)}: {rel}", 100 * n / len(files))
                self.set_status(f"Done. {len(files) - bad} copied, {bad} failed.", 100)
            except Exception as e:
                msg = str(e)
                self.set_status("Copy failed", 0)
                self.after(0, lambda: messagebox.showerror("Copy failed", msg))
            finally:
                self.busy = False

        threading.Thread(target=work, daemon=True).start()


if __name__ == "__main__":
    App().mainloop()
