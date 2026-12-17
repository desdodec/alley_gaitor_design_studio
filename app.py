import csv
import queue
import threading
from matplotlib.collections import LineCollection
from matplotlib.colors import LinearSegmentedColormap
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

# Rich palettes: background, outward base, return base, additional accents.
PALETTES.update({
    "Botanical spectrum": ("#f5f0e5","#315c49","#b65d48","#d2a23c","#768d65","#795d89"),
    "Peacock": ("#101923","#24b9b0","#e9b44c","#426bd1","#a76dd2","#e77d80"),
    "Wild meadow": ("#f8f4e8","#526b38","#a23e68","#d39a26","#647bb0","#d76d48"),
    "Aurora": ("#101322","#50e3c2","#f29bb2","#8b7cf6","#52a9ef","#f6ce79"),
    "Mineral": ("#f1ece5","#265c79","#a54b39","#b18b35","#657d73","#785c80"),
    "Electric": ("#101018","#00d9ff","#ff4da6","#f9df45","#9d77ff","#62e88a"),
})

COLOR_MODES = ("Journey colours", "Full spectrum", "Chromatic gradient", "Data-driven intensity", "Individual identity")

class ColorScheme:
    def __init__(self, colors, mode, person=0):
        self.colors = tuple(colors)
        self.mode = mode
        self.person = person
        self.cmap = LinearSegmentedColormap.from_list("portrait", self.colors, N=256)
    def __getitem__(self, key):
        return self.colors[key]
    def color(self, journey, index, progress=0., intensity=0.):
        if self.mode == "Journey colours":
            return self.colors[journey]
        if self.mode == "Full spectrum":
            return self.colors[(index+journey*2)%len(self.colors)]
        if self.mode == "Chromatic gradient":
            return self.cmap(np.clip((journey+progress)/2,0,1))
        if self.mode == "Data-driven intensity":
            return self.cmap(np.clip(np.log1p(max(0.,intensity))/np.log1p(8.),0,1))
        base = (self.person * 0.61803398875) % 1
        return self.cmap((base + .16*progress + .08*journey)%1)

def palette_color(colors, journey, index, progress=0., intensity=0.):
    return colors.color(journey,index,progress,intensity)

def colored_line(ax,x,y,colors,journey,values,lw=.8,alpha=.8,index=0):
    points=np.column_stack((x,y))
    segments=np.stack((points[:-1],points[1:]),axis=1)
    n=len(segments)
    shades=[palette_color(colors,journey,index+i,i/max(1,n-1),float((values[i]+values[i+1])/2)) for i in range(n)]
    ax.add_collection(LineCollection(segments,colors=shades,linewidths=lw,alpha=alpha))
    ax.update_datalim(points)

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
    samples = []
    for line, r in enumerate(rows[1:], 2):
        if all(i >= len(r) or r[i] is None or str(r[i]).strip() == "" for i in cols):
            continue
        try:
            samples.append([float(r[i]) for i in cols])
        except (ValueError, TypeError, IndexError) as exc:
            raise ValueError(f"Invalid acceleration row {line}: {exc}") from exc
    a = np.array(samples, dtype=float)
    if a.ndim != 2 or len(a) < 2:
        raise ValueError("Not enough acceleration samples")
    original_count = len(a)
    finite = np.isfinite(a).all(axis=1)
    a = a[finite]
    if len(a)<2:
        raise ValueError("Not enough finite acceleration samples")
    dt = np.diff(a[:,0])
    # A substantial clock reversal may indicate a restarted recording.
    if np.any(dt < -1.0):
        raise ValueError(f"Recording clock reversed by {-dt.min():.3f} s; possible recording restart. Cannot safely combine sessions.")
    reversals = int(np.sum(dt<0))
    a = a[np.argsort(a[:,0],kind="stable")]
    duplicates = int(np.sum(np.diff(a[:,0])==0))
    # Keep every finite measured sample, including equal timestamps.
    # Time-bin RMS can naturally accommodate multiple samples at one time.
    if a[-1,0] <= a[0,0]:
        raise ValueError("Recording has no positive elapsed duration")
    audit = {"original_samples":original_count,"nonfinite_excluded":int(original_count-len(a)),"duplicate_timestamps_retained":duplicates,"minor_timestamp_reversals_sorted":reversals}
    return a, hashlib.sha256(raw).hexdigest(), audit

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
    for j, (vals, color) in enumerate(zip(values, colors[:2])):
        q = np.log1p(vals)
        n = len(q)
        for i, v in enumerate(q):
            color = palette_color(colors,j,i,i/max(1,n-1),float(vals[i]))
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
            colored_line(ax,r*np.cos(a),r*np.sin(a),colors,j,vals,lw=.8,alpha=1)
    ax.autoscale_view()
    lo,hi = ax.get_xlim()
    bot,top = ax.get_ylim()
    return max(abs(lo),abs(hi),abs(bot),abs(top),1)*1.08

NEW_DESIGNS = ("Anthesis", "Resonance", "Interwoven", "Morphogenesis")
DESIGNS = DESIGNS + NEW_DESIGNS

def axis_bins(a, start, end, n=180):
    edges = np.linspace(start,end,n+1)
    result = []
    for lo,hi in zip(edges[:-1],edges[1:]):
        x = a[(a[:,0]>=lo)&(a[:,0]<hi),1:4]
        if not len(x): raise ValueError("Empty time bin")
        result.append(np.std(x,axis=0))
    return np.asarray(result)

def draw_spatial(ax, axes, colors, design):
    for j,(data,color) in enumerate(zip(axes,colors[:2])):
        q = np.log1p(data)
        n = len(q)
        t = np.linspace(0,1,80)
        if design == "Anthesis":
            for i,(x,y,z) in enumerate(q):
                color = palette_color(colors,j,i,i/max(1,n-1),float(np.linalg.norm(data[i])))
                a = (2*i+j)*np.pi*(3-np.sqrt(5))
                r = 25*np.linalg.norm([x,y,z])*np.sin(np.pi*t/2)
                w = 12*x*np.sin(np.pi*t)
                bend = 9*y*t*t
                h = 12*z*np.sin(np.pi*t)
                for sign in (-1,1):
                    ax.plot(r*np.cos(a)-(sign*w+bend)*np.sin(a), .78*(r*np.sin(a)+(sign*w+bend)*np.cos(a))+h,color=color,lw=.48,alpha=.65)
        elif design == "Resonance":
            # Spectrum of the axis-variability envelope, not raw vibration.
            spectrum = np.fft.rfft(q-q.mean(axis=0),axis=0)/n
            theta = np.linspace(0,2*np.pi,720)
            for k in range(1,len(spectrum)):
                color = palette_color(colors,j,k,k/max(1,len(spectrum)-1),float(np.linalg.norm(spectrum[k])))
                c = spectrum[k]
                r = 2+k*.32+12*np.real(c[0]*np.exp(1j*k*theta))
                ax.plot(r*np.cos(theta)+12*np.real(c[1]*np.exp(1j*k*theta)),r*np.sin(theta)+12*np.real(c[2]*np.exp(1j*k*theta)),color=color,lw=.45,alpha=.6)
        elif design == "Interwoven":
            theta = np.linspace(0,6*np.pi,n)+j*np.pi
            for k in range(3):
                color = palette_color(colors,j,k)
                r = 8+np.arange(n)*.12+9*q[:,k]
                colored_line(ax,r*np.cos(theta+k*2*np.pi/3),r*np.sin(theta+k*2*np.pi/3),colors,j,data[:,k],lw=.9,index=k)
        else:
            theta = 2*np.pi*t
            for i,(x,y,z) in enumerate(q):
                a = i/n*2*np.pi+j*np.pi
                cx,cy = 18*np.cos(a),18*np.sin(a)
                ax.plot(cx+8*x*np.cos(theta)*np.cos(a)-8*y*np.sin(theta)*np.sin(a),cy+8*x*np.cos(theta)*np.sin(a)+8*y*np.sin(theta)*np.cos(a)+5*z*np.sin(2*theta),color=color,lw=.45,alpha=.6)
    ax.autoscale_view()
    return max(1,*map(abs,ax.get_xlim()),*map(abs,ax.get_ylim()))*1.08

def render_design(ax,data,bounds,colors,design):
    s,e,u,v=bounds
    rms=[features(data,s,e),features(data,u,v)]
    axes=[axis_bins(data,s,e),axis_bins(data,u,v)]
    limit=draw_spatial(ax,axes,colors,design) if design in NEW_DESIGNS else draw_portrait(ax,rms,colors,design)
    return limit,rms,axes

class Studio:
    def __init__(self, root):
        self.root = root
        root.title("Alley Gaitor | THIS IS WHAT I AM")
        root.geometry("1100x760")
        self.paths = []
        self.provenance = None
        self.data = None
        self.busy = False
        self.cache = {}
        self.events = queue.Queue()
        self.load_error = ""
        self.controls = []
        self.show_names = tk.BooleanVar(value=False)
        self.name_artists = []
        self.name_specs = []
        self.group_records = None
        self.group_kind = None
        panel = ttk.Frame(root,padding=16)
        panel.pack(side="left",fill="y")
        ttk.Label(panel,text="DESIGN STUDIO",font=("TkDefaultFont",16,"bold")).pack(anchor="w")
        folder_button = ttk.Button(panel,text="Load data folder",command=self.folder)
        folder_button.pack(fill="x",pady=10)
        self.controls.append(folder_button)
        self.recordings = tk.Listbox(panel,width=35,height=5,exportselection=False)
        self.recordings.pack(fill="x")
        group_button = ttk.Button(panel,text="Family / group studio",command=self.group)
        group_button.pack(fill="x",pady=3)
        self.controls.append(group_button)
        self.recordings.bind("<<ListboxSelect>>",self.select)
        individual_button = ttk.Button(panel,text="Return to individual",command=self.return_individual)
        individual_button.pack(fill="x",pady=2)
        self.controls.append(individual_button)
        self.bounds = []
        for label in ("Outward start (s)","Outward end (s)","Return start (s)","Return end (s)"):
            ttk.Label(panel,text=label).pack(anchor="w",pady=(3,0))
            v = tk.StringVar()
            v.trace_add("write",self.invalidate)
            entry = ttk.Entry(panel,textvariable=v)
            entry.pack(fill="x")
            self.controls.append(entry)
            self.bounds.append(v)
        self.design = tk.StringVar(value=DESIGNS[0])
        ttk.Label(panel,text="Portrait design").pack(anchor="w",pady=(12,0))
        design_box = ttk.Combobox(panel,textvariable=self.design,values=DESIGNS,state="readonly")
        design_box.pack(fill="x")
        self.controls.append(design_box)
        design_box.bind("<<ComboboxSelected>>",lambda e:self.preview())
        self.palette = tk.StringVar(value="Peacock")
        ttk.Label(panel,text="Palette").pack(anchor="w",pady=(12,0))
        cb = ttk.Combobox(panel,textvariable=self.palette,values=list(PALETTES),state="readonly")
        cb.pack(fill="x")
        self.controls.append(cb)
        cb.bind("<<ComboboxSelected>>",lambda e:self.preview())
        self.color_mode = tk.StringVar(value="Full spectrum")
        ttk.Label(panel,text="Colour mapping").pack(anchor="w")
        mapping = ttk.Combobox(panel,textvariable=self.color_mode,values=COLOR_MODES,state="readonly")
        mapping.pack(fill="x")
        mapping.bind("<<ComboboxSelected>>",lambda e:self.preview())
        self.controls.append(mapping)
        preview_button = ttk.Button(panel,text="Generate preview",command=self.preview)
        preview_button.pack(fill="x",pady=8)
        self.controls.append(preview_button)
        name_check = ttk.Checkbutton(panel,text="Display subject names",variable=self.show_names,command=self.refresh_names)
        name_check.pack(anchor="w",pady=3)
        self.controls.append(name_check)
        self.export_buttons = []
        for ext in ("svg","png"):
            button = ttk.Button(panel,text="Export "+ext.upper(),command=lambda e=ext:self.export(e))
            button.pack(fill="x",pady=3)
            self.export_buttons.append(button)
            button.state(["disabled"])
        self.status = tk.StringVar(value="Load a folder to begin.")
        self.progress = ttk.Progressbar(panel,mode="determinate",maximum=100)
        self.progress.pack(fill="x",pady=(8,0))
        ttk.Label(panel,textvariable=self.status,wraplength=250).pack(anchor="w",pady=6)
        self.fig = Figure(figsize=(7,7))
        self.ax = self.fig.add_subplot(111)
        self.ax.set_axis_off()
        self.canvas = FigureCanvasTkAgg(self.fig,master=root)
        self.canvas.get_tk_widget().pack(side="right",fill="both",expand=True)

    def refresh_names(self):
        for artist in self.name_artists:
            try: artist.remove()
            except (ValueError, NotImplementedError): pass
        self.name_artists = []
        if self.show_names.get():
            bg = self.fig.get_facecolor()
            color = "#ffffff" if sum(bg[:3])/3 < .5 else "#222222"
            for ax,label in self.name_specs:
                self.name_artists.append(ax.text(.5,.015,label,transform=ax.transAxes,ha="center",va="bottom",color=color,fontsize=9,clip_on=False))
        if self.provenance is not None:
            self.provenance["display_subject_names"] = bool(self.show_names.get())
        self.canvas.draw_idle()

    def invalidate(self,*args):
        self.provenance = None
        for button in getattr(self,"export_buttons",[]):
            button.state(["disabled"])

    def clear_preview(self):
        self.invalidate()
        self.name_specs = []
        self.name_artists = []
        self.fig.clear()
        self.ax=self.fig.add_subplot(111)
        self.ax.set_axis_off()
        self.canvas.draw_idle()

    def set_busy(self, busy):
        self.busy = busy
        for widget in self.controls:
            widget.state(["disabled"] if busy else ["!disabled"])
        self.recordings.configure(state="disabled" if busy else "normal")
        if busy:
            self.invalidate()
            self.progress.configure(mode="indeterminate")
            self.progress.start(12)
        else:
            self.progress.stop()
            self.progress.configure(mode="determinate",value=0)

    def task(self, work, done, label):
        if self.busy:
            return
        self.set_busy(True)
        self.status.set(label)
        def worker():
            try:
                self.events.put((True,work()))
            except Exception as exc:
                self.events.put((False,f"{type(exc).__name__}: {exc}"))
        threading.Thread(target=worker,daemon=True).start()
        def poll():
            try:
                ok,result = self.events.get_nowait()
            except queue.Empty:
                self.root.after(50,poll)
                return
            self.set_busy(False)
            if ok:
                done(result)
            else:
                self.load_error = result
                self.status.set(result)
                messagebox.showerror("Processing failed",result)
        self.root.after(50,poll)

    def folder(self):
        if self.busy: return
        folder = filedialog.askdirectory()
        if not folder: return
        self.data = None
        self.group_records = None
        self.cache.clear()
        self.load_error = ""
        self.recordings.delete(0,"end")
        self.clear_preview()
        def scan():
            return sorted(p for p in Path(folder).rglob("*") if p.is_file() and not p.name.startswith("~$") and recording_format(p))
        def done(paths):
            self.paths = paths
            for p in paths:
                self.recordings.insert("end",str(p.relative_to(folder)))
            if paths:
                self.recordings.selection_set(0)
                self.select()
            else:
                self.status.set("No readable recordings found.")
                messagebox.showwarning("Import","No readable recordings found. Download cloud files locally.")
        self.task(scan,done,"Scanning folder for recordings…")

    def select(self,event=None):
        if self.busy: return
        sel = self.recordings.curselection()
        if not sel: return
        path = self.paths[sel[0]]
        if self.group_records is None and self.data is not None and getattr(self,"path",None)==path:
            return
        self.group_records = None
        self.clear_preview()
        self.data = None
        self.load_error = ""
        self.path = path
        for field in self.bounds: field.set("")
        def work():
            data,digest,audit = load_recording(path)
            try:
                return data,digest,detect_journeys(data),"",audit
            except ValueError as exc:
                return data,digest,None,str(exc),audit
        def done(result):
            self.cache[path] = result
            self.data,self.digest,bounds,error,self.audit = result
            if bounds is None:
                self.status.set(f"{path.name}: loaded {len(self.data)} samples. {error}")
                return
            for field,value in zip(self.bounds,bounds):
                field.set(str(value))
            self.preview()
        if path in self.cache:
            done(self.cache[path])
        else:
            self.task(work,done,f"Reading {path.name} and detecting journeys…")

    def return_individual(self):
        self.group_records = None
        self.preview()

    def preview(self):
        if self.busy: return
        if self.group_records is not None:
            self.render_group(self.group_records,self.group_kind)
            return
        self.invalidate()
        if self.data is None:
            self.status.set(self.load_error or "Load a recording first.")
            return
        self.progress.configure(value=20)
        self.status.set("Calculating movement features…")
        self.root.update_idletasks()
        try:
            if self.data is None: raise ValueError("Select a valid recording first")
            s,e,u,v = [float(x.get()) for x in self.bounds]
            if not s < e <= u < v: raise ValueError("Intervals must be ordered and non-overlapping")
            values = [features(self.data,s,e),features(self.data,u,v)]
            bg,*colors = PALETTES[self.palette.get()]
            self.fig.set_facecolor(bg)
            self.fig.clear()
            self.ax=self.fig.add_subplot(111)
            self.ax.set_facecolor(bg)
            self.progress.configure(value=50)
            self.status.set("Rendering "+self.design.get()+"…")
            self.root.update_idletasks()
            limit,values,axes = render_design(self.ax,self.data,(s,e,u,v),ColorScheme(colors,self.color_mode.get(),self.paths.index(self.path)),self.design.get())
            self.ax.set(xlim=(-limit,limit),ylim=(-limit,limit),aspect="equal")
            self.ax.set_axis_off()
            self.fig.subplots_adjust(left=.04,right=.96,bottom=.04,top=.96)
            self.name_artists = []
            self.name_specs = [(self.ax,self.path.stem)]
            self.refresh_names()
            self.canvas.draw()
            self.provenance = {"method":"portrait-rms-v2","design":self.design.get(),"transform":"log1p except radial original","sha256":self.digest,"source":self.path.name,"intervals_seconds":[[s,e],[u,v]],"palette":self.palette.get(),"color_mapping":self.color_mode.get(),"palette_colors":list(PALETTES[self.palette.get()]),"color_subject_index":self.paths.index(self.path),"rms_bins":[x.tolist() for x in values],"gravity_reference":9.80665,"import_audit":self.audit,"display_subject_names":bool(self.show_names.get()),"axis_std_bins":[x.tolist() for x in axes],"spatial_method":"axis standard deviations per elapsed-time bin; log1p; fixed geometry; Resonance uses FFT of variability envelope"}
            self.progress.configure(value=100)
            for button in self.export_buttons: button.state(["!disabled"])
            self.status.set(f"{self.path.name} | {self.design.get()} ready. Check intervals. Excluded {self.audit['nonfinite_excluded']} nonfinite rows; retained {self.audit['duplicate_timestamps_retained']} duplicate times; sorted {self.audit['minor_timestamp_reversals_sorted']} reversals.")
        except Exception as e:
            self.progress.configure(value=0)
            self.clear_preview()
            self.status.set(f"Preview failed: {e}")

    def group(self):
        if self.busy or not self.paths: return
        win=tk.Toplevel(self.root)
        win.title("Family / group studio")
        win.geometry("440x480")
        ttk.Label(win,text="Select participants (Ctrl / Shift for multiple)").pack(pady=8)
        listing=tk.Listbox(win,selectmode="extended",exportselection=False)
        listing.pack(fill="both",expand=True,padx=12)
        for p in self.paths: listing.insert("end",p.name)
        listing.selection_set(0,"end")
        mode=tk.StringVar(value="Collective")
        ttk.Combobox(win,textvariable=mode,values=["Collective","Composite"],state="readonly").pack(pady=6)
        ttk.Label(win,text="Uses current design and palette; automatic intervals for other recordings.",wraplength=400).pack(pady=6)
        def go():
            paths=[self.paths[i] for i in listing.curselection()]
            if not paths: return
            kind=mode.get()
            design=self.design.get()
            palette=self.palette.get()
            current=self.path if self.data is not None else None
            try:
                manual=tuple(float(x.get()) for x in self.bounds) if current in paths else None
            except ValueError:
                messagebox.showerror("Group","Complete current participant intervals first.",parent=win)
                return
            win.destroy()
            def work():
                records=[]
                for p in paths:
                    data,digest,audit=load_recording(p)
                    bounds=manual if p==current else detect_journeys(data)
                    records.append((p,data,digest,audit,bounds))
                return records
            def done(records):
                self.group_records = records
                self.group_kind = kind
                self.render_group(records,kind)
            self.task(work,done,"Loading group recordings…")
        ttk.Button(win,text="Generate group portrait",command=go).pack(pady=12)

    def render_group(self,records,kind):
        self.invalidate()
        design=self.design.get()
        palette=self.palette.get()
        self.status.set("Rendering group portrait…")
        self.progress.configure(value=50)
        self.root.update_idletasks()
        try:
            self.fig.clear()
            bg,*colors = PALETTES[palette]
            self.fig.set_facecolor(bg)
            meta=[]
            self.name_specs=[]
            self.name_artists=[]
            if kind=="Collective":
                cols=int(np.ceil(np.sqrt(len(records))))
                rows=int(np.ceil(len(records)/cols))
                plots=[]
                for i,(p,data,digest,audit,bounds) in enumerate(records):
                    ax=self.fig.add_subplot(rows,cols,i+1)
                    ax.set_facecolor(bg)
                    limit,rms,axes=render_design(ax,data,bounds,ColorScheme(colors,self.color_mode.get(),self.paths.index(p)),design)
                    plots.append((ax,limit))
                    self.name_specs.append((ax,p.stem))
                    meta.append({"source":p.name,"sha256":digest,"intervals":bounds,"audit":audit,"color_subject_index":self.paths.index(p)})
                limit=max(l for ax,l in plots)
                for ax,_ in plots:
                    ax.set(xlim=(-limit,limit),ylim=(-limit,limit),aspect="equal")
                    ax.set_axis_off()
            else:
                ax=self.fig.add_subplot(111)
                ax.set_facecolor(bg)
                # All participant channels retained as separate strands.
                for i,(p,data,digest,audit,bounds) in enumerate(records):
                    for j,(lo,hi) in enumerate(zip(bounds[::2],bounds[1::2])):
                        scheme=ColorScheme(colors,self.color_mode.get(),self.paths.index(p))
                        q=np.log1p(axis_bins(data,lo,hi))
                        t=np.linspace(0,8*np.pi,len(q))
                        for k in range(3):
                            a=t+2*np.pi*(3*i+k)/(3*len(records))+j*np.pi
                            r=5+np.arange(len(q))*.12+8*q[:,k]
                            colored_line(ax,r*np.cos(a),r*np.sin(a),scheme,j,np.expm1(q[:,k]),lw=.65,alpha=.7,index=k)
                    meta.append({"source":p.name,"sha256":digest,"intervals":bounds,"audit":audit,"color_subject_index":self.paths.index(p)})
                self.name_specs.append((ax," · ".join(p.stem for p,*_ in records)))
                ax.set_aspect("equal")
                ax.set_axis_off()
            self.ax=self.fig.axes[0]
            self.fig.subplots_adjust(left=.03,right=.97,bottom=.03,top=.97,wspace=.02,hspace=.02)
            self.refresh_names()
            self.canvas.draw()
            self.provenance={"method":"group-v1","mode":kind,"display_subject_names":bool(self.show_names.get()),"design":design if kind=="Collective" else "multichannel spiral","palette":palette,"color_mapping":self.color_mode.get(),"palette_colors":list(PALETTES[palette]),"participants":meta,"alignment":"180 equal elapsed-time bins per journey; no simultaneous movement implied"}
            for button in self.export_buttons: button.state(["!disabled"])
            self.progress.configure(value=100)
            self.status.set(f"{kind}: {len(records)} participants. Review automatic intervals.")
        except Exception as exc:
            self.status.set(f"Group rendering failed: {exc}")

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
