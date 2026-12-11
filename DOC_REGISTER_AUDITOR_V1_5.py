# -*- coding: utf-8 -*-
"""DOC-REGISTER AUDITOR V1.5 — inventaire statique, sans exécution des macros.
Python >=3.10 ; pip install openpyxl oletools (oletools optionnel pour analyse VBA).
"""
from __future__ import annotations
import os, re, sys, queue, threading, subprocess, zipfile, json, csv, traceback
from pathlib import Path
from dataclasses import dataclass, field
from datetime import datetime
import xml.etree.ElementTree as ET
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinter.scrolledtext import ScrolledText

ROOT = r'S:\09-EXCHG_BE\02-ENG-CLIENTS\11-BE\1-Projets'
CORE = {'ANX_ENTREPRISE','DIFF_DOC','DIFF_ENT','DIFF_REV','LIV_DRAW','LIV_TITRE'}
EXTRA = {'ANX_DISCIPLINE','ANX_ISSUE','PROJECT','USER','REVI','CFG_ENTREPRISES'}
SHEETS = {'ANX','DIFFUSION','LIVRABLE'}
NS = {'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
COLUMNS = [('color_status','STATUT COULEUR',145),('project','DOSSIER PROJET',250),('file','DOC-REGISTER RETENU',320),('verdict','IDENTIFICATION',155),('names','NOMS',130),('control','FORMULAIRE',135),('sharing','PARTAGE',155),('revi','REVI',85),('modified','Modifié le',150),('security','DÉBLOQUER / MOTW',175),('location','IMPLANTATION',150),('issues','ALERTES',80),('candidates','CANDIDATS',105),('folder','DOSSIER',500)]

# Numérotation stable des catégories, utilisable dans les filtres et l'export.
COLOR_STATUS = {
    'VERT': '1 - VERT',
    'BLEU_CIEL': '2 - BLEU CIEL',
    'ORANGE': '3 - ORANGE',
    'BLANC': '4 - BLANC',
    'ERREUR': '5 - ROUGE PÂLE',
    'NEUTRE': '6 - NEUTRE',
}

# Priorité : erreur rouge ; absence ou XLSX blanc ; puis classification des confirmés.
def row_color(r):
    if r.verdict in ('ERREUR', 'INCOMPLET') or r.severity == 'ERREUR':
        return 'ERREUR'
    if r.verdict == 'ABSENT' or (r.path and r.path.lower().endswith('.xlsx')):
        return 'BLANC'
    if r.verdict == 'CONFIRMÉ' and r.names == '6/6 obligatoires':
        control = r.control.upper()
        if control == 'LISTBOX' and r.revi == 'OUI':
            return 'VERT'
        if control == 'LISTBOX' and r.revi == 'NON':
            return 'BLEU_CIEL'
        if control in ('LISTBOX', 'LISTVIEW') and r.revi in ('OUI', 'NON'):
            return 'ORANGE'
    return 'NEUTRE'


@dataclass
class Result:
    path: str
    project: str = ''
    verdict: str = 'EXCLU'
    severity: str = 'INFO'
    names: str = ''
    control: str = 'INDÉTERMINÉ'
    sharing: str = 'INDÉTERMINÉ'
    revi: str = 'NON'
    users: str = 'INDÉTERMINÉ'
    modified: str = ''
    security: str = 'INDÉTERMINÉ'
    location: str = ''
    names_detail: dict = field(default_factory=dict)
    alerts: list = field(default_factory=list)
    evidence: list = field(default_factory=list)
    candidates: int = 0
    project_folder: str = ''
    def values(self):
        return (COLOR_STATUS[row_color(self)],self.project,Path(self.path).name if self.path else '—',self.verdict,self.names,self.control,self.sharing,self.revi,self.modified,self.security,self.location,len(self.alerts),self.candidates,self.project_folder or str(Path(self.path).parent))

def project_code(s):
    m = re.search(r'(?i)(\d{3})[-_ ]?([A-Z])[-_ ]?(\d{4})',s)
    return ''.join(m.groups()).upper() if m else ''

def local_security(path):
    if os.name != 'nt': return 'NON TESTÉ (hors Windows)'
    try:
        with open(path+':Zone.Identifier','rb') as f: content=f.read(4096).decode('utf-8','replace')
        match=re.search(r'ZoneId\s*=\s*(\d+)',content,re.I)
        return 'MOTW ZoneId='+match.group(1) if match else 'MOTW présent (zone ?)' 
    except FileNotFoundError: return 'MOTW non détecté'
    except OSError as e:
        # Certains serveurs SMB ne permettent pas de lire les flux alternatifs.
        return 'INDÉTERMINÉ (ADS: '+str(getattr(e,'winerror',e.errno))+')'

def inspect(path, deep=True):
    r=Result(path=path)
    try:
        r.modified=datetime.fromtimestamp(os.stat(path).st_mtime).strftime('%d/%m/%Y %H:%M')
    except OSError as e:
        r.evidence.append('Date de modification indisponible : '+str(e))
    # Le fichier de verrouillage ~$ est un indice, pas une liste fiable d'utilisateurs.
    lock=os.path.join(os.path.dirname(path),'~$'+os.path.basename(path)[2:])
    try:
        if os.path.isfile(lock):
            r.users='OUI (verrou indice)'
            r.evidence.append('Fichier de verrouillage Office détecté : '+lock)
        else:
            r.users='INDÉTERMINÉ'
            r.evidence.append('Aucun verrou Office détecté : ne prouve pas absence d’utilisateurs, notamment via SMB/Excel.')
    except OSError as e:
        r.evidence.append('Contrôle verrou impossible : '+str(e))
    parts=Path(path).parts
    r.project=next((project_code(p) for p in reversed(parts[:-1]) if project_code(p)), '')
    code_file=project_code(Path(path).name)
    r.location='OK' if any(p.lower()=='3-mechanical' for p in parts[:-1]) else 'HORS 3-Mechanical'
    if r.location!='OK': r.alerts.append('Emplacement non standard : 3-Mechanical absent du chemin')
    if r.project and code_file and r.project!=code_file: r.alerts.append(f'Identifiant projet incohérent : dossier={r.project}, fichier={code_file}')
    if r.project and not code_file: r.alerts.append('Identifiant projet absent du nom du classeur')
    r.security=local_security(path)
    if r.security.startswith('MOTW '): r.alerts.append('Marqueur de provenance Windows présent : blocage macro possible')
    try:
        with zipfile.ZipFile(path) as z:
            members=set(z.namelist())
            if 'xl/workbook.xml' not in members: raise ValueError('xl/workbook.xml absent')
            wb=ET.fromstring(z.read('xl/workbook.xml'))
            defined={}
            for el in wb.findall('.//m:definedName',NS):
                name=el.attrib.get('name','')
                if name: defined[name.upper()]=el.text or ''
            r.names_detail=defined
            r.revi='OUI' if 'REVI' in defined else 'NON'
            found=CORE.intersection(defined)
            sheet_names={x.attrib.get('name','').upper() for x in wb.findall('.//m:sheet',NS)}
            sheets_ok=SHEETS.intersection(sheet_names)
            r.names=f'{len(found)}/{len(CORE)} obligatoires'
            if len(found)==len(CORE) and len(sheets_ok)==len(SHEETS): r.verdict='CONFIRMÉ'
            elif len(found)>=4 and len(sheets_ok)>=2: r.verdict='PROBABLE'
            else: r.verdict='EXCLU'
            if r.verdict=='EXCLU': return r
            missing=CORE-found
            if missing: r.alerts.append('Noms essentiels manquants : '+', '.join(sorted(missing)))
            missing_sheets=SHEETS-sheets_ok
            if missing_sheets: r.alerts.append('Feuilles essentielles absentes : '+', '.join(sorted(missing_sheets)))
            broken=[k for k,v in defined.items() if not k.startswith('_XLNM.') and '#REF!' in v.upper()]
            if broken: r.alerts.append('Noms avec #REF! : '+', '.join(broken[:20]))
            r.evidence.append('Noms métiers : '+', '.join(sorted(k for k in defined if not k.startswith('_XLNM.') and not k.startswith('Z_'))))
            r.evidence.append('Noms optionnels : '+', '.join(sorted(EXTRA.intersection(defined))))
            r.evidence.append('Feuilles : '+', '.join(sorted(sheet_names)))
            r.evidence.append('Présence vbaProject.bin : '+str('xl/vbaProject.bin' in members))
            if 'xl/vbaProject.bin' not in members: r.alerts.append('Projet VBA absent')
            # Le partage hérité est porté par workbookProtection/revisions et les relations, pas uniquement fileSharing.
            shared=wb.find('m:fileSharing',NS)
            revisions=[p for p in members if p.startswith('xl/revisions/')]
            legacy=wb.find('m:workbookProtection',NS)
            if revisions: r.sharing='INDICES PARTAGE HÉRITÉ'
            elif shared is not None: r.sharing='fileSharing présent'
            else: r.sharing='NON PROUVÉ (statique)'
            r.evidence.append(f'OOXML : fileSharing={shared is not None}, revisions={len(revisions)}, workbookProtection={legacy is not None}')
            if revisions: r.alerts.append('Historique de révisions détecté : vérifier partage hérité dans Excel')
            if deep and 'xl/vbaProject.bin' in members:
                try:
                    from oletools.olevba import VBA_Parser
                    parser=VBA_Parser(filename=path)
                    code='\n'.join(code for _,_,_,code in parser.extract_macros())
                    parser.close()
                    lv=bool(re.search(r'\bListView\d*\b|\blvwReport\b|\.ListItems\b',code,re.I))
                    lb=bool(re.search(r'\bListBox\d*\b|fmMultiSelectMulti',code,re.I))
                    r.control='LISTVIEW + LISTBOX' if lv and lb else 'LISTVIEW' if lv else 'LISTBOX' if lb else 'NON IDENTIFIÉ'
                    if lv: r.alerts.append('Code ListView : dépendance COM potentielle, vérifier contrôle et références')
                    if re.search(r'Application\.OnKey',code,re.I): r.alerts.append('Application.OnKey : risque de raccourcis persistants dans la session Excel')
                    if re.search(r'On Error GoTo MyErr',code,re.I) and re.search(r'MyErr\s*:\s*(?:Exit Sub|Application\.Calculation|Unload)',code,re.I|re.S): r.alerts.append('Gestionnaire d’erreurs potentiellement silencieux dans VBA')
                    r.evidence.append(f'Code VBA extrait : {len(code)} caractères ; ListView={lv} ; ListBox={lb}')
                except ImportError: r.control='NON ANALYSÉ (installer oletools)'
                except Exception as e:
                    r.control='INDÉTERMINÉ (VBA)'
                    r.evidence.append('Extraction VBA impossible : '+str(e))
            if r.control=='INDÉTERMINÉ': r.control='NON ANALYSÉ'
            r.severity='CRITIQUE' if missing or missing_sheets or broken else 'ALERTE' if r.alerts else 'OK'
    except Exception as e:
        r.verdict='ERREUR';r.severity='ERREUR';r.alerts.append(f'Lecture impossible : {type(e).__name__}: {e}')
    return r

def iter_xlsm(root, stop, errors):
    """Parcours réseau éprouvé de V1.0 : ne pas préfixer le lecteur S: avec \\?\\."""
    def onerror(exc):
        errors.append(f"[{type(exc).__name__}] {exc}")
    for base, dirs, files in os.walk(root, onerror=onerror, followlinks=False):
        if stop.is_set():
            break
        dirs[:] = [d for d in dirs if not d.startswith('~$')]
        for name in files:
            if stop.is_set():
                break
            if name.lower().endswith('.xlsm') and not name.startswith('~$'):
                yield os.path.join(base, name)

def inspect_project(folder, stop, errors, deep=True):
    """Exactly one aggregate row per direct child folder, regardless of its contents."""
    project_name = os.path.basename(os.path.normpath(folder))
    aggregate = Result(path='', project=project_name, project_folder=folder,
                       verdict='ABSENT', severity='ALERTE', location='DOSSIER PROJET')
    register_files, fallback_files = [], []
    local_errors = []
    def onerror(exc):
        msg = f'[{project_name}] [{type(exc).__name__}] {exc}'
        errors.append(msg)
        local_errors.append(msg)
    for base, dirs, files in os.walk(folder, onerror=onerror, followlinks=False):
        if stop.is_set():
            break
        dirs[:] = [d for d in dirs if not d.startswith('~$')]
        for name in files:
            if name.startswith('~$') or not name.lower().endswith(('.xlsm','.xlsx','.xlsb','.xls')):
                continue
            path = os.path.join(base,name)
            if 'register' in name.casefold():
                register_files.append(path)
            elif name.lower().endswith('.xlsm'):
                fallback_files.append(path)
    # Prefer explicit register filenames, but do not treat the filename as proof.
    candidates = sorted(register_files, key=str.casefold) if register_files else sorted(fallback_files, key=str.casefold)
    aggregate.candidates = len(candidates)
    aggregate.evidence.append(f'Fichiers contenant register : {len(register_files)} ; XLSM fallback : {len(fallback_files)}')
    if not candidates:
        if local_errors:
            aggregate.verdict='INCOMPLET';aggregate.severity='ERREUR'
            aggregate.alerts.append('Recherche incomplète : répertoires inaccessibles')
        else:
            aggregate.alerts.append('Aucun fichier register et aucun XLSM de repli')
        return aggregate, 0
    examined = []
    for candidate in candidates:
        if stop.is_set():break
        if not candidate.lower().endswith('.xlsm'):
            # xlsx can be checked for defined names; no VBA possible.
            pass
        item = inspect(candidate, deep=deep)
        examined.append(item)
    valid = [r for r in examined if r.verdict in ('CONFIRMÉ','PROBABLE')]
    valid.sort(key=lambda r:(r.verdict=='CONFIRMÉ', r.location=='OK', r.modified),reverse=True)
    if valid:
        selected=valid[0]
    else:
        selected=next((r for r in examined if r.verdict=='ERREUR'), examined[0])
        selected.verdict='NON IDENTIFIÉ' if selected.verdict=='EXCLU' else selected.verdict
        selected.severity='ERREUR' if selected.verdict=='ERREUR' else 'ALERTE'
        selected.alerts.append('Aucun candidat ne satisfait les noms définis et feuilles obligatoires')
    selected.project=project_name
    selected.project_folder=folder
    selected.candidates=len(candidates)
    selected.evidence.insert(0,f'PROJET : {folder}')
    selected.evidence.insert(1,f'Candidats analysés : {len(examined)} ; identifiés : {len(valid)}')
    for item in examined:
        selected.evidence.append(f'CANDIDAT : {item.path} | {item.verdict} | {item.names} | {item.control}')
    if len(valid)>1:
        selected.alerts.append(f'{len(valid)} DOC-REGISTER identifiés dans ce projet (voir détails)')
        selected.severity='ALERTE' if selected.severity=='OK' else selected.severity
    if local_errors:
        selected.alerts.append(f'{len(local_errors)} erreur(s) de parcours : inventaire potentiellement incomplet')
        selected.severity='ERREUR'
    return selected, len(examined)

class FilterDialog(tk.Toplevel):
    def __init__(self,parent,col,values,selected):
        super().__init__(parent);self.title('Filtrer : '+col);self.geometry('440x500');self.result=None
        self.vars={v:tk.BooleanVar(value=v in selected) for v in values}
        bar=ttk.Frame(self);bar.pack(fill='x',padx=8,pady=5)
        ttk.Button(bar,text='Tout cocher',command=lambda:[v.set(True) for v in self.vars.values()]).pack(side='left')
        ttk.Button(bar,text='Tout décocher',command=lambda:[v.set(False) for v in self.vars.values()]).pack(side='left')
        search=tk.StringVar();ttk.Entry(self,textvariable=search).pack(fill='x',padx=8)
        holder=ttk.Frame(self);holder.pack(fill='both',expand=True,padx=8,pady=5)
        canvas=tk.Canvas(holder);scroll=ttk.Scrollbar(holder,orient='vertical',command=canvas.yview)
        inside=ttk.Frame(canvas);inside.bind('<Configure>',lambda e:canvas.configure(scrollregion=canvas.bbox('all')))
        canvas.create_window((0,0),window=inside,anchor='nw');canvas.configure(yscrollcommand=scroll.set)
        canvas.pack(side='left',fill='both',expand=True);scroll.pack(side='right',fill='y')
        widgets={}
        for value,var in self.vars.items(): widgets[value]=ttk.Checkbutton(inside,text=value or '(vide)',variable=var);widgets[value].pack(anchor='w')
        def refresh(*_):
            for value,w in widgets.items():
                if search.get().lower() in value.lower():w.pack(anchor='w')
                else:w.pack_forget()
        search.trace_add('write',refresh)
        def accept():self.result={k for k,v in self.vars.items() if v.get()};self.destroy()
        ttk.Button(self,text='Appliquer',command=accept).pack(pady=8)
        self.transient(parent);self.grab_set()

class App(tk.Tk):
    def __init__(self):
        super().__init__();self.title('DOC-REGISTER AUDITOR V1.5 — Lecture seule');self.geometry('1550x850');self.minsize(1050,600)
        self.q=queue.Queue();self.stop=threading.Event();self.results=[];self.filters={};self.sort_col=None;self.reverse=False;self.running=False
        style=ttk.Style(self)
        try:style.theme_use('clam')
        except tk.TclError:pass
        style.configure('Treeview.Heading',background='#FFF4A3',foreground='#111111',font=('Segoe UI',9,'bold'))
        style.configure('Treeview',rowheight=24)
        self.scan_errors=[]
        self.rootvar=tk.StringVar(value=ROOT);self.status=tk.StringVar(value='Prêt — audit statique sans modification des classeurs')
        top=ttk.Frame(self);top.pack(fill='x',padx=9,pady=7)
        ttk.Label(top,text='Racine :').pack(side='left');ttk.Entry(top,textvariable=self.rootvar).pack(side='left',fill='x',expand=True,padx=5)
        ttk.Button(top,text='Parcourir…',command=self.browse).pack(side='left')
        actions=ttk.Frame(self);actions.pack(fill='x',padx=9,pady=3)
        self.startbtn=ttk.Button(actions,text='Scanner récursivement',command=self.start);self.startbtn.pack(side='left')
        ttk.Button(actions,text='Arrêter',command=self.stop.set).pack(side='left',padx=5)
        ttk.Button(actions,text='Ouvrir dossier DOC-REGISTER',command=self.open_folder).pack(side='left',padx=5)
        ttk.Button(actions,text='Exporter XLSX',command=self.export).pack(side='left',padx=5)
        ttk.Button(actions,text='Effacer filtres',command=self.reset_filters).pack(side='left',padx=5)
        ttk.Button(actions,text='Journal erreurs',command=self.show_errors).pack(side='left',padx=5)
        self.deep=tk.BooleanVar(value=True);ttk.Checkbutton(actions,text='Analyser code VBA (oletools)',variable=self.deep).pack(side='right')
        self.progress=ttk.Progressbar(self,mode='indeterminate');self.progress.pack(fill='x',padx=9,pady=3)
        ttk.Label(self,textvariable=self.status).pack(anchor='w',padx=10)
        pane=ttk.Panedwindow(self,orient='vertical');pane.pack(fill='both',expand=True,padx=9,pady=7)
        grid=ttk.Frame(pane);pane.add(grid,weight=4)
        keys=[x[0] for x in COLUMNS];self.tree=ttk.Treeview(grid,columns=keys,show='headings',selectmode='extended')
        for key,label,width in COLUMNS:
            self.tree.heading(key,text=label+' ▼',command=lambda k=key:self.filter_dialog(k));self.tree.column(key,width=width,minwidth=65,stretch=False)
        y=ttk.Scrollbar(grid,orient='vertical',command=self.tree.yview);x=ttk.Scrollbar(grid,orient='horizontal',command=self.tree.xview)
        self.tree.configure(yscrollcommand=y.set,xscrollcommand=x.set)
        self.tree.grid(row=0,column=0,sticky='nsew');y.grid(row=0,column=1,sticky='ns');x.grid(row=1,column=0,sticky='ew')
        grid.rowconfigure(0,weight=1);grid.columnconfigure(0,weight=1)
        for name,bg in [('VERT','#D7F3D9'),('BLEU_CIEL','#D9F1FF'),('ORANGE','#FFE1B2'),('BLANC','#FFFFFF'),('ERREUR','#FFC2C2'),('NEUTRE','#F7F7F7')]:self.tree.tag_configure(name,background=bg)
        self.tree.bind('<<TreeviewSelect>>',self.details);self.tree.bind('<Double-1>',lambda e:self.open_folder() if self.tree.identify_region(e.x,e.y)=='cell' else None)
        self.tree.bind('<Button-3>',self.context)
        ttk.Label(actions,text='Filtres : cliquer sur ▼ dans un en-tête').pack(side='right',padx=12)
        self.menu=tk.Menu(self,tearoff=0);self.menu.add_command(label='Ouvrir dossier du classeur',command=self.open_folder);self.menu.add_command(label='Copier chemin',command=self.copy_path);self.menu.add_command(label='Trier par colonne',command=self.sort_selected)
        self.detailsbox=ScrolledText(pane,height=11,font=('Consolas',9),wrap='word');pane.add(self.detailsbox,weight=1)
        self.after(100,self.poll)
    def show_errors(self):
        win=tk.Toplevel(self);win.title('Journal des erreurs de parcours');win.geometry('1100x550')
        txt=ScrolledText(win,wrap='none',font=('Consolas',9));txt.pack(fill='both',expand=True)
        txt.insert('1.0','\n'.join(self.scan_errors) if self.scan_errors else 'Aucune erreur de parcours enregistrée.')
        txt.configure(state='disabled')
    def browse(self):
        p=filedialog.askdirectory(initialdir=self.rootvar.get() if os.path.isdir(self.rootvar.get()) else None)
        if p:self.rootvar.set(p)
    def start(self):
        root=self.rootvar.get().strip()
        if self.running:return
        if not os.path.isdir(root):messagebox.showerror('Chemin inaccessible','Dossier introuvable ou inaccessible :\n'+root);return
        self.scan_errors=[];self.results.clear();self.filters.clear();self.tree.delete(*self.tree.get_children());self.stop.clear();self.running=True
        self.startbtn.configure(state='disabled');self.progress.start(10)
        threading.Thread(target=self.worker,args=(root,self.deep.get()),daemon=True).start()
    def worker(self,root,deep):
        errors=[];count=0;projects=0
        try:
            with os.scandir(root) as entries:
                folders=sorted((e.path for e in entries if e.is_dir(follow_symlinks=False)),key=str.casefold)
            self.q.put(('status',f'{len(folders)} dossiers projets directs détectés — analyse en cours'))
            for folder in folders:
                if self.stop.is_set():break
                projects+=1
                try:
                    r, n=inspect_project(folder,self.stop,errors,deep)
                    count+=n
                except Exception as exc:
                    errors.append(f'[{folder}] {type(exc).__name__}: {exc}')
                    r=Result(path='',project=os.path.basename(folder),project_folder=folder,
                             verdict='ERREUR',severity='ERREUR',alerts=[str(exc)])
                self.q.put(('result',r))
                self.q.put(('status',f'{projects}/{len(folders)} projets | {count} candidats analysés | {len(errors)} erreurs de parcours | {os.path.basename(folder)}'))
        except Exception:
            errors.append(traceback.format_exc())
        self.q.put(('done',(count,projects,errors,self.stop.is_set())))
    def poll(self):
        try:
            for _ in range(120):
                kind,value=self.q.get_nowait()
                if kind=='result':self.results.append(value);self.add_row(len(self.results)-1,value)
                elif kind=='status':self.status.set(value)
                elif kind=='done':
                    count,projects,errors,stopped=value;self.running=False;self.progress.stop();self.startbtn.configure(state='normal')
                    self.status.set(f'{projects} dossiers projets examinés | {len(self.results)} lignes | {count} candidats analysés | {len(errors)} erreurs de parcours'+(' | ARRÊTÉ' if stopped else ' | TERMINÉ'))
                    if errors:
                        self.scan_errors=errors
                        self.status.set(self.status.get()+' | Voir journal erreurs')
        except queue.Empty:pass
        self.after(100,self.poll)
    def add_row(self,i,r):
        if any(str(dict(zip([x[0] for x in COLUMNS],r.values()))[k]) not in v for k,v in self.filters.items()):return
        self.tree.insert('', 'end',iid=str(i),values=r.values(),tags=(row_color(r),))
    def refresh(self):
        self.tree.delete(*self.tree.get_children())
        indexed=list(enumerate(self.results))
        if self.sort_col:
            keys=[x[0] for x in COLUMNS];idx=keys.index(self.sort_col)
            indexed.sort(key=lambda x:str(x[1].values()[idx]).casefold(),reverse=self.reverse)
        for i,r in indexed:self.add_row(i,r)
        self.status.set(f'{len(self.tree.get_children())} affichés / {len(self.results)} résultats | Filtres : {len(self.filters)}')
    def filter_dialog(self,col):
        idx=[x[0] for x in COLUMNS].index(col)
        vals=sorted({str(r.values()[idx]) for r in self.results})
        if not vals:return
        dlg=FilterDialog(self,col,vals,self.filters.get(col,set(vals)));self.wait_window(dlg)
        if dlg.result is not None:
            if dlg.result==set(vals):self.filters.pop(col,None)
            else:self.filters[col]=dlg.result
            self.refresh()
    def reset_filters(self):self.filters.clear();self.refresh()
    def selected(self):
        ids=self.tree.selection();return self.results[int(ids[0])] if ids else None
    def details(self,event=None):
        r=self.selected();self.detailsbox.delete('1.0','end')
        if not r:return
        lines=['DOSSIER PROJET : '+r.project_folder,'CANDIDATS : '+str(r.candidates),'REVI : '+r.revi,'MODIFIÉ LE : '+r.modified,'','FICHIER : '+r.path,'IDENTIFICATION : '+r.verdict,'SÉCURITÉ : '+r.security,'PARTAGE : '+r.sharing,'FORMULAIRE : '+r.control,'','ALERTES :']
        lines.extend(' - '+a for a in r.alerts) if r.alerts else lines.append(' Aucune alerte issue des vérifications disponibles')
        lines+=['','PREUVES :']+r.evidence
        lines+=['','NOMS DÉFINIS (nom = formule) :']+[f'{k} = {v}' for k,v in sorted(r.names_detail.items()) if not k.startswith('Z_')]
        self.detailsbox.insert('1.0','\n'.join(lines))
    def open_folder(self):
        r=self.selected()
        if not r:messagebox.showinfo('Sélection','Sélectionner un DOC-REGISTER.');return
        try:
            if os.name=='nt':
                if r.path and os.path.isfile(r.path):subprocess.Popen(['explorer.exe','/select,',os.path.normpath(r.path)])
                else:subprocess.Popen(['explorer.exe',os.path.normpath(r.project_folder)])
            elif sys.platform=='darwin':subprocess.Popen(['open',str(Path(r.path).parent)])
            else:subprocess.Popen(['xdg-open',r.project_folder])
        except Exception as e:messagebox.showerror('Explorateur',str(e))
    def copy_path(self):
        r=self.selected()
        if r:self.clipboard_clear();self.clipboard_append(r.path or r.project_folder)
    def context(self,event):
        item=self.tree.identify_row(event.y)
        if item:self.tree.selection_set(item);self.menu.tk_popup(event.x_root,event.y_root)
    def sort_selected(self):
        self.sort_col='file';self.reverse=not self.reverse;self.refresh()
    def export(self):
        if not self.results:messagebox.showinfo('Export','Aucun résultat.');return
        try:
            from openpyxl import Workbook
            from openpyxl.styles import Font,PatternFill,Alignment
            from openpyxl.utils import get_column_letter
        except ImportError:messagebox.showerror('Dépendance','Installer openpyxl : pip install openpyxl');return
        dest=filedialog.asksaveasfilename(defaultextension='.xlsx',filetypes=[('Excel','*.xlsx')],initialfile='DOC_REGISTER_AUDIT_PROJETS_'+datetime.now().strftime('%Y%m%d_%H%M%S')+'.xlsx')
        if not dest:return
        try:
            wb=Workbook();ws=wb.active;ws.title='SYNTHÈSE';ws.append([x[1] for x in COLUMNS])
            for r in self.results:ws.append(list(r.values()))
            detail=wb.create_sheet('ANOMALIES');detail.append(['DOSSIER PROJET','FICHIER','GRAVITÉ','ALERTE'])
            names=wb.create_sheet('NOMS DÉFINIS');names.append(['DOSSIER PROJET','FICHIER','NOM','FORMULE'])
            for r in self.results:
                for a in r.alerts:detail.append([r.project_folder,r.path,r.severity,a])
                for k,v in r.names_detail.items():names.append([r.project_folder,r.path,k,v])
            color_map={'VERT':'D7F3D9','BLEU_CIEL':'D9F1FF','ORANGE':'FFE1B2','BLANC':'FFFFFF','ERREUR':'FFC2C2','NEUTRE':'F7F7F7'}
            for row_idx,r in enumerate(self.results,start=2):
                fill=PatternFill('solid',fgColor=color_map[row_color(r)])
                for cell in ws[row_idx]:
                    cell.fill=fill
            for sheet in wb:
                sheet.freeze_panes='A2';sheet.auto_filter.ref=sheet.dimensions
                for c in sheet[1]:c.fill=PatternFill('solid',fgColor='FFF4A3');c.font=Font(bold=True)
                for j,col in enumerate(sheet.columns,1):
                    sample=list(col)[:300];width=min(75,max(13,max(len(str(c.value or '')) for c in sample)+2))
                    sheet.column_dimensions[get_column_letter(j)].width=width
            wb.save(dest);messagebox.showinfo('Export',f'Rapport enregistré :\n{dest}')
        except Exception as e:messagebox.showerror('Export',str(e))

if __name__=='__main__':App().mainloop()
