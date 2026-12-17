import csv
import io
import zipfile
from openpyxl import load_workbook
import hashlib
import json
import re
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import numpy as np
from matplotlib.figure import Figure
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

PALETTES = {
    "Herbarium": ("#f5f0e5", "#365b49", "#b27a36"),
    "Ink": ("#ffffff", "#151515", "#777777"),
    "Nocturne": ("#101923", "#80d8cc", "#f3bb78"),
    "Cyanotype": ("#102d52", "#e8f4ff", "#8fb9e0"),
    "Ember": ("#f9eee5", "#942d28", "#d48a44"),
}

def recording_format(path):
    try:
        with path.open("rb") as stream:
            head = stream.read(4096)
        if head.startswith(b"PK"):
            with zipfile.ZipFile(path) as archive:
                names = archive.namelist()
                if "xl/workbook.xml" in names:
                    return "xlsx"
                if any(n.lower().endswith(".csv") for n in names):
                    return "zip"
        else:
            header = head.decode("utf-8-sig").splitlines()[0]
            normalized = re.sub(r"[^a-z0-9]", "", header.lower())
            if "time" in normalized and all("acceleration"+axis in normalized for axis in "xyz"):
                return "csv"
    except (OSError, ValueError, IndexError, zipfile.BadZipFile):
        pass
    return None

def load_recording(path):
    raw = Path(path).read_bytes()
    tables = []
    kind = recording_format(path)
    if kind == "xlsx":
        wb = load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
        try:
            tables = [list(ws.values) for ws in wb.worksheets]
        finally:
            wb.close()
    elif kind == "zip":
        with zipfile.ZipFile(io.BytesIO(raw)) as z:
            tables = [list(csv.reader(z.read(n).decode("utf-8-sig").splitlines())) for n in z.namelist() if n.lower().endswith(".csv")]
    else:
        tables = [list(csv.reader(raw.decode("utf-8-sig").splitlines()))]
    rows = next((r for r in tables if r and all(any(re.sub(r"[^a-z0-9]", "", str(h).lower()).startswith("acceleration"+axis) for h in r[0]) for axis in "xyz")), None)
    if rows is None:
        raise ValueError("No raw acceleration XYZ table found")
    if not rows:
        raise ValueError("Empty CSV")
    headers = [re.sub(r"[^a-z0-9]", "", str(x).lower()) for x in rows[0]]
    def column(prefixes):
        return next(i for i, h in enumerate(headers) if any(h.startswith(p) for p in prefixes))
    try:
        cols = [column(("time",)), column(("accelerationx","accx","x")), column(("accelerationy","accy","y")), column(("accelerationz","accz","z"))]
    except StopIteration:
        raise ValueError("Expected time and acceleration X, Y, Z columns")
    a = np.array([[float(r[i]) for i in cols] for r in rows[1:] if any(r)], dtype=float)
    if a.ndim != 2 or len(a) < 2 or not np.isfinite(a).all() or np.any(np.diff(a[:,0]) <= 0):
        raise ValueError("Recording must contain finite, strictly increasing timestamps")
    return a, hashlib.sha256(raw).hexdigest()

def detect_journeys(a):
    t = a[:,0]
    dev = np.linalg.norm(a[:,1:4],axis=1)-9.80665
    edges = np.arange(np.ceil(t[0]),np.floor(t[-1])+1)
    if len(edges)<30:
        raise ValueError("Recording too short for automatic detection")
    idx = np.searchsorted(t,edges)
    energy = np.array([np.sqrt(np.mean(dev[i:j]**2)) if j>i else np.nan for i,j in zip(idx[:-1],idx[1:])])
    if not np.isfinite(energy).all():
        raise ValueError("Missing acceleration intervals; review manually")
    smooth = np.array([np.median(energy[max(0,i-2):i+3]) for i in range(len(energy))])
    low,high = np.percentile(smooth,[15,85])
    if high-low < .2:
        raise ValueError("No clear movement contrast; enter intervals manually")
    active = smooth > max(.15,low+.25*(high-low))
    changes = np.flatnonzero(np.diff(np.r_[False,~active,False]))
    for i,j in zip(changes[::2],changes[1::2]):
        if i>0 and j<len(active) and j-i<5:
            active[i:j]=True
    changes = np.flatnonzero(np.diff(np.r_[False,active,False]))
    runs = [(float(edges[i]),float(edges[j])) for i,j in zip(changes[::2],changes[1::2]) if j-i>=20]
    if len(runs)<2:
        raise ValueError("Two sustained movement bouts not detected; enter intervals manually")
    return (*runs[0],*runs[1])

def features(a, start, end, n=180):
    if not np.isfinite([start,end]).all() or not a[0,0] <= start < end <= a[-1,0]:
        raise ValueError("Journey interval outside recording")
    t = a[:,0]
    dev = np.linalg.norm(a[:,1:4], axis=1) - 9.80665
    edges = np.linspace(start,end,n+1)
    result = []
    for lo, hi in zip(edges[:-1],edges[1:]):
        v = dev[(t >= lo) & (t < hi)]
        if not len(v):
            raise ValueError("Empty time bin; check recording gaps or interval length")
        result.append(float(np.sqrt(np.mean(v*v))))
    return np.array(result)

def geometry(values, journey):
    angle = (np.arange(len(values))*np.pi*(3-np.sqrt(5))) % np.pi + journey*np.pi
    radius = 20*values
    return np.column_stack((radius*np.cos(angle),radius*np.sin(angle)))

DESIGNS = ("Petal bloom", "Seedhead", "Allium", "Contour imprint", "Radial original")

def draw_portrait(ax, values, colors, design):
    # Shared monotonic compression, not per-person normalization.
    # One mark per measured bin; no random or duplicated marks.
    for j, (vals, color) in enumerate(zip(values, colors)):
        q = np.log1p(vals)
        n = len(q)
        for i, v in enumerate(q):
            k = 2*i+j
            angle = k*np.pi*(3-np.sqrt(5))
            ca, sa = np.cos(angle), np.sin(angle)
            if design == "Petal bloom":
                # Closed lens: length and width both encode the bin.
                t = np.linspace(0,1,65)
                length = 28*v
                x = length*t
                y = length*.19*np.sin(np.pi*t)
                xx = np.r_[x,x[::-1]]
                yy = np.r_[y,-y[::-1]]
                ax.plot(xx*ca-yy*sa,xx*sa+yy*ca,color=color,lw=.48,alpha=.72)
            elif design == "Seedhead":
                r = 2.2*np.sqrt(k)
                ax.add_patch(__import__("matplotlib.patches",fromlist=["Ellipse"]).Ellipse((r*ca,r*sa), 2.5*v,1.4*v,angle=np.degrees(angle),facecolor=color,edgecolor="none",alpha=.85))
            elif design == "Allium":
                r = 24*v
                ax.plot([0,r*ca],[0,r*sa],color=color,lw=.38,alpha=.45)
                ax.add_patch(__import__("matplotlib.patches",fromlist=["Circle"]).Circle((r*ca,r*sa),v*.9,fill=False,edgecolor=color,lw=.55))
            elif design == "Contour imprint":
                # Consecutive bins trace a single expanding spiral per journey.
                pass
            else:
                a = (i*np.pi*(3-np.sqrt(5))) % np.pi+j*np.pi
                ax.plot([0,20*vals[i]*np.cos(a)],[0,20*vals[i]*np.sin(a)],color=color,lw=.65)
        if design == "Contour imprint":
            a = np.linspace(0,10*np.pi,n)+j*np.pi
            r = 2+np.arange(n)*.18+3*q
            ax.plot(r*np.cos(a),r*np.sin(a),color=color,lw=.8)
    ax.autoscale_view()
    lo,hi = ax.get_xlim()
    bot,top = ax.get_ylim()
    return max(abs(lo),abs(hi),abs(bot),abs(top),1)*1.08

class Studio:
    def __init__(self, root):
        self.root = root
        root.title("Alley Gaitor | THIS IS WHAT I AM")
        root.geometry("1100x760")
        self.paths = []
        self.provenance = None
        self.data = None
        panel = ttk.Frame(root,padding=16)
        panel.pack(side="left",fill="y")
        ttk.Label(panel,text="DESIGN STUDIO",font=("TkDefaultFont",16,"bold")).pack(anchor="w")
        ttk.Button(panel,text="Load data folder",command=self.folder).pack(fill="x",pady=10)
        self.recordings = tk.Listbox(panel,width=35,height=12,exportselection=False)
        self.recordings.pack(fill="x")
        self.recordings.bind("<<ListboxSelect>>",self.select)
        self.bounds = []
        for label in ("Outward start (s)","Outward end (s)","Return start (s)","Return end (s)"):
            ttk.Label(panel,text=label).pack(anchor="w",pady=(8,0))
            v = tk.StringVar()
            v.trace_add("write",self.invalidate)
            ttk.Entry(panel,textvariable=v).pack(fill="x")
            self.bounds.append(v)
        self.design = tk.StringVar(value=DESIGNS[0])
        ttk.Label(panel,text="Portrait design").pack(anchor="w",pady=(12,0))
        design_box = ttk.Combobox(panel,textvariable=self.design,values=DESIGNS,state="readonly")
        design_box.pack(fill="x")
        design_box.bind("<<ComboboxSelected>>",lambda e:self.preview())
        self.palette = tk.StringVar(value="Herbarium")
        ttk.Label(panel,text="Palette").pack(anchor="w",pady=(12,0))
        cb = ttk.Combobox(panel,textvariable=self.palette,values=list(PALETTES),state="readonly")
        cb.pack(fill="x")
        cb.bind("<<ComboboxSelected>>",lambda e:self.preview())
        ttk.Button(panel,text="Generate preview",command=self.preview).pack(fill="x",pady=12)
        for ext in ("svg","png"):
            ttk.Button(panel,text="Export "+ext.upper(),command=lambda e=ext:self.export(e)).pack(fill="x",pady=3)
        self.status = tk.StringVar(value="Load a folder to begin.")
        ttk.Label(panel,textvariable=self.status,wraplength=250).pack(anchor="w",pady=12)
        self.fig = Figure(figsize=(7,7))
        self.ax = self.fig.add_subplot(111)
        self.ax.set_axis_off()
        self.canvas = FigureCanvasTkAgg(self.fig,master=root)
        self.canvas.get_tk_widget().pack(side="right",fill="both",expand=True)

    def invalidate(self,*args):
        self.provenance = None

    def folder(self):
        folder = filedialog.askdirectory()
        if not folder: return
        self.paths = sorted(p for p in Path(folder).rglob("*") if p.is_file() and not p.name.startswith("~$") and recording_format(p))
        self.recordings.delete(0,"end")
        self.data = None
        self.invalidate()
        for p in self.paths:
            self.recordings.insert("end",str(p.relative_to(folder)))
        self.status.set(f"{len(self.paths)} recordings found.")
        if self.paths:
            self.recordings.selection_set(0)
            self.select()
        else:
            messagebox.showwarning("Import","No readable acceleration recordings found. Files may be cloud-only placeholders; download them locally and try again.")

    def select(self,event=None):
        sel = self.recordings.curselection()
        if not sel: return
        self.invalidate()
        self.data = None
        try:
            self.path = self.paths[sel[0]]
            self.data,self.digest = load_recording(self.path)
            for v in self.bounds: v.set("")
            try:
                bounds = detect_journeys(self.data)
            except ValueError as exc:
                self.status.set(str(exc))
                return
            for field,value in zip(self.bounds,bounds):
                field.set(str(value))
            self.preview()
            if self.provenance:
                self.status.set("Estimated first two movement bouts. Check intervals before export; direction not verified.")
        except Exception as e:
            self.status.set(str(e))

    def preview(self):
        self.invalidate()
        try:
            if self.data is None: raise ValueError("Select a valid recording first")
            s,e,u,v = [float(x.get()) for x in self.bounds]
            if not s < e <= u < v: raise ValueError("Intervals must be ordered and non-overlapping")
            values = [features(self.data,s,e),features(self.data,u,v)]
            bg,c1,c2 = PALETTES[self.palette.get()]
            self.fig.set_facecolor(bg)
            self.ax.clear()
            self.ax.set_facecolor(bg)
            limit = draw_portrait(self.ax, values, (c1,c2), self.design.get())
            self.ax.set(xlim=(-limit,limit),ylim=(-limit,limit),aspect="equal")
            self.ax.set_axis_off()
            self.fig.subplots_adjust(left=.04,right=.96,bottom=.04,top=.96)
            self.canvas.draw()
            self.provenance = {"method":"portrait-rms-v2","design":self.design.get(),"transform":"log1p except radial original","sha256":self.digest,"source":self.path.name,"intervals_seconds":[[s,e],[u,v]],"palette":self.palette.get(),"rms_bins":[x.tolist() for x in values],"gravity_reference":9.80665}
            self.status.set("Preview ready. 360 measured summaries; no random embellishment.")
        except Exception as e:
            self.status.set(str(e))

    def export(self,ext):
        if self.provenance is None:
            messagebox.showerror("Export","Generate a valid preview first.")
            return
        path = filedialog.asksaveasfilename(defaultextension="."+ext,filetypes=[(ext.upper(),"*."+ext)])
        if not path: return
        try:
            self.fig.savefig(path,format=ext,dpi=300,facecolor=self.fig.get_facecolor())
            Path(path+".json").write_text(json.dumps(self.provenance,indent=2),encoding="utf-8")
            self.status.set("Exported image and provenance JSON.")
        except Exception as e:
            messagebox.showerror("Export",str(e))

if __name__ == "__main__":
    root = tk.Tk()
    Studio(root)
    root.mainloop()
