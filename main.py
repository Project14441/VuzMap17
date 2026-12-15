import csv, json, os, sys, threading, webbrowser, re, sqlite3, mimetypes
from pathlib import Path
from urllib.parse import quote
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

try:
    import tkintermapview
except ImportError:
    tkintermapview = None
try:
    from openpyxl import load_workbook
except ImportError:
    load_workbook = None
try:
    from PIL import Image, ImageDraw, ImageTk
except ImportError:
    Image = ImageDraw = ImageTk = None

APP_TITLE = 'VuzMap — Вузы на карте'
FIELDS = ['id','gosb','name','city','address','segment','holding','teachers','students','sber','lat','lon']


def resource_path(relative):
    base = Path(getattr(sys, '_MEIPASS', Path(__file__).resolve().parent))
    return base / relative

def fmt(value):
    try: return f'{int(float(value or 0)):,}'.replace(',', ' ')
    except Exception: return str(value or 0)

def clean(value):
    return '' if value is None else str(value).strip()

def to_int(value):
    try: return int(float(str(value).replace(' ', '').replace(',', '.')))
    except Exception: return 0

def to_float(value):
    try: return float(str(value).replace(',', '.'))
    except Exception: return None

# Нормализация часто встречающихся вариантов написания городов.
CITY_ALIASES = {
    'луганьск': 'Луганск', 'луганск': 'Луганск', 'луганьськ': 'Луганск',
    'киев': 'Киев', 'київ': 'Киев', 'киiв': 'Киев', 'кiев': 'Киев',
    'kiev': 'Киев', 'kyiv': 'Киев', 'харьков': 'Харьков', 'харків': 'Харьков',
    'одесса': 'Одесса', 'одеса': 'Одесса', 'днепр': 'Днепр', 'дніпро': 'Днепр',
}
UKR_TO_RU = str.maketrans({'і':'и','ї':'и','є':'е','ґ':'г','І':'И','Ї':'И','Є':'Е','Ґ':'Г'})
def normalize_city(value):
    value = clean(value).translate(UKR_TO_RU).replace('’', "'").strip()
    key = re.sub(r'\s+', ' ', value.casefold()).strip(' .,')
    if key in CITY_ALIASES: return CITY_ALIASES[key]
    # Частая опечатка «Луганьск».
    if key == 'луганьск': return 'Луганск'
    return value

def normalize_address(value, city=''):
    value = clean(value).translate(UKR_TO_RU)
    city = normalize_city(city)
    # Исправляем название города в начале адреса, сохраняя улицу и дом.
    if city:
        value = re.sub(r'^\s*(?:луганьск|луганск|киев|київ|киiв|кiев|kiev|kyiv)(?=\s*[,;])', city, value, flags=re.I)
    return value

class VuzMapApp:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry('1540x940')
        self.root.minsize(1180, 760)
        self.app_dir = Path(os.getenv('APPDATA', str(Path.home()))) / 'VuzMap'
        self.app_dir.mkdir(parents=True, exist_ok=True)
        self.user_data_path = self.app_dir / 'universities.json'
        self.cache_path = self.app_dir / 'geocache.json'
        self.fav_path = self.app_dir / 'favorites.json'
        self.map_config_path = self.app_dir / 'offline_map.json'
        self.offline_map_path = self._read_json(self.map_config_path, {}).get('path', '')
        self.tile_server = None
        self.tile_server_thread = None
        defaults = self._read_json(resource_path('data/universities.json'), [])
        saved = self._read_json(self.user_data_path, None)
        self.items = saved if isinstance(saved, list) else defaults
        if not saved:
            self._save_items()
        self.cache = self._read_json(self.cache_path, {})
        self.favorites = set(self._read_json(self.fav_path, []))
        self.filtered = list(self.items)
        self.markers = []
        self.marker_icon = self._create_marker_icon()
        self.selected = None
        self.map = None
        self.theme = 'light'
        self.brightness = 100
        self.show_favorites = tk.BooleanVar(value=False)
        self.search_var = tk.StringVar()
        self.gosb_var = tk.StringVar(value='Все')
        self.city_var = tk.StringVar(value='Все')
        self.segment_var = tk.StringVar(value='Все')
        self.holding_var = tk.StringVar(value='Все')
        for item in self.items:
            item['city'] = normalize_city(item.get('city', ''))
            item['address'] = normalize_address(item.get('address', ''), item['city'])
        self._save_items()
        self._style()
        self._build_ui()
        self._apply_filters()
        self.root.after(900, self._load_map_markers)

    def _create_marker_icon(self):
        """Create a compact map pin dot; labels are shown only after a click."""
        if Image is None:
            return None
        image = Image.new('RGBA', (14, 14), (0, 0, 0, 0))
        draw = ImageDraw.Draw(image)
        draw.ellipse((1, 1, 12, 12), fill='#ffffff', outline='#ffffff', width=1)
        draw.ellipse((3, 3, 10, 10), fill='#326df2', outline='#326df2')
        return ImageTk.PhotoImage(image, master=self.root)

    def _read_json(self, path, default):
        try:
            p = Path(path)
            if p.exists(): return json.loads(p.read_text(encoding='utf-8'))
        except Exception: pass
        return default

    def _save_items(self):
        self.user_data_path.write_text(json.dumps(self.items, ensure_ascii=False, indent=2), encoding='utf-8')

    def _save_cache(self):
        self.cache_path.write_text(json.dumps(self.cache, ensure_ascii=False), encoding='utf-8')

    def _palette(self):
        if self.theme == 'dark':
            base = {'bg':'#101522','panel':'#192235','panel2':'#202c42','text':'#edf2fb','muted':'#9eacc2','line':'#2c3a52','input':'#111b2c','accent':'#6d9cff','accent2':'#315fbd','header':'#111a2b','mapbg':'#263449'}
        else:
            base = {'bg':'#eef2f8','panel':'#ffffff','panel2':'#f3f6fb','text':'#172033','muted':'#64748b','line':'#dce4ef','input':'#ffffff','accent':'#326df2','accent2':'#2456c7','header':'#172744','mapbg':'#e5ebf3'}
        return {k:self._brightness_color(v) for k,v in base.items()}

    def _brightness_color(self, color):
        if self.brightness == 100: return color
        factor = self.brightness / 100
        rgb = [int(color[i:i+2],16) for i in (1,3,5)]
        # Brightness adjusts the app palette without changing the monitor brightness.
        if self.theme == 'dark': rgb = [min(255, int(c * (0.65 + factor*0.35))) for c in rgb]
        else: rgb = [min(255, int(c * factor + 255*(1-factor)*0.20)) for c in rgb]
        return '#%02x%02x%02x' % tuple(rgb)

    def _style(self):
        p = self._palette(); s = ttk.Style()
        try: s.theme_use('clam')
        except Exception: pass
        s.configure('Treeview', rowheight=36, font=('Segoe UI',10), background=p['panel'], fieldbackground=p['panel'], foreground=p['text'], borderwidth=0)
        s.configure('Treeview.Heading', font=('Segoe UI',9,'bold'), background=p['panel2'], foreground=p['muted'], relief='flat')
        s.map('Treeview', background=[('selected',p['accent2'])], foreground=[('selected','#ffffff')])
        s.configure('TCombobox', padding=7, fieldbackground=p['input'], background=p['panel2'], foreground=p['text'])
        s.configure('TCheckbutton', background=p['panel'], foreground=p['text'], font=('Segoe UI',9))

    def _button(self, parent, text, command, primary=False, width=None):
        p=self._palette(); bg=p['accent'] if primary else p['panel2']; fg='#ffffff' if primary else p['text']
        b=tk.Button(parent,text=text,command=command,bg=bg,fg=fg,activebackground=p['accent2'],activeforeground='white',relief='flat',bd=0,cursor='hand2',font=('Segoe UI',9,'bold'),padx=12,pady=8,width=width)
        normal=bg
        b.bind('<Enter>',lambda e:b.configure(bg=p['accent2'] if primary else p['line']))
        b.bind('<Leave>',lambda e:b.configure(bg=normal))
        b.bind('<ButtonPress-1>',lambda e:b.configure(relief='sunken',pady=6))
        b.bind('<ButtonRelease-1>',lambda e:b.configure(relief='flat',pady=8))
        return b

    def _build_ui(self):
        p=self._palette()
        for w in self.root.winfo_children(): w.destroy()
        self.root.configure(bg=p['bg'])
        header=tk.Frame(self.root,bg=p['header'],height=76);header.pack(fill='x');header.pack_propagate(False)
        tk.Label(header,text='🎓  VuzMap',bg=p['header'],fg='white',font=('Segoe UI',22,'bold')).pack(side='left',padx=24)
        tk.Label(header,text='Университеты • аналитика • карта',bg=p['header'],fg='#c5d3e8',font=('Segoe UI',10)).pack(side='left',pady=(12,0))
        self.total_badge=tk.Label(header,text=f'{len(self.items)} вузов в базе',bg='#2d4265',fg='white',font=('Segoe UI',10,'bold'),padx=14,pady=8);self.total_badge.pack(side='right',padx=12)
        self._button(header,'⚙ Настройки',self._settings).pack(side='right',padx=12,pady=16)
        self._button(header,'＋ Загрузить Excel',self._import_file,True).pack(side='right',padx=5,pady=16)

        body=tk.Frame(self.root,bg=p['bg']);body.pack(fill='both',expand=True,padx=14,pady=14)
        left=tk.Frame(body,bg=p['panel'],width=390,highlightbackground=p['line'],highlightthickness=1);left.pack(side='left',fill='y',padx=(0,12));left.pack_propagate(False)
        tk.Label(left,text='АНАЛИТИКА',bg=p['panel'],fg=p['muted'],font=('Segoe UI',9,'bold')).pack(anchor='w',padx=16,pady=(15,5))
        cards=tk.Frame(left,bg=p['panel']);cards.pack(fill='x',padx=12)
        self.analytics_total=self._metric(cards,'Всего вузов',str(len(self.items)),0,0,p)
        self.analytics_cities=self._metric(cards,'Городов',str(len({x.get('city') for x in self.items if x.get('city')})),1,0,p)
        self.analytics_students=self._metric(cards,'Студентов',fmt(sum(to_int(x.get('students')) for x in self.items)),0,1,p)
        self.analytics_teachers=self._metric(cards,'Преподавателей',fmt(sum(to_int(x.get('teachers')) for x in self.items)),1,1,p)
        self.analytics_segments=self._metric(cards,'Сегментов',str(len({x.get('segment') for x in self.items if x.get('segment')})),0,2,p)
        self.analytics_holdings=self._metric(cards,'Холдингов',str(len({x.get('holding') for x in self.items if x.get('holding')})),1,2,p)
        tk.Label(left,text='РАСПРЕДЕЛЕНИЕ ПО ГОРОДАМ',bg=p['panel'],fg=p['muted'],font=('Segoe UI',8,'bold')).pack(anchor='w',padx=16,pady=(13,4))
        self.city_analytics=tk.Frame(left,bg=p['panel']);self.city_analytics.pack(fill='x',padx=16)
        tk.Frame(left,bg=p['line'],height=1).pack(fill='x',padx=14,pady=12)
        tk.Label(left,text='ПОИСК И ФИЛЬТРЫ',bg=p['panel'],fg=p['text'],font=('Segoe UI',13,'bold')).pack(anchor='w',padx=16,pady=(0,8))
        ent=ttk.Entry(left,textvariable=self.search_var,font=('Segoe UI',10));ent.pack(fill='x',padx=16,ipady=7);self.search_var.trace_add('write',lambda *_:self._apply_filters())
        filters=tk.Frame(left,bg=p['panel']);filters.pack(fill='x',padx=16,pady=9)
        tk.Label(filters,text='ГОСБ',bg=p['panel'],fg=p['muted'],font=('Segoe UI',8,'bold')).grid(row=0,column=0,sticky='w')
        tk.Label(filters,text='Город',bg=p['panel'],fg=p['muted'],font=('Segoe UI',8,'bold')).grid(row=0,column=1,sticky='w',padx=(8,0))
        self.gosb_combo=ttk.Combobox(filters,textvariable=self.gosb_var,state='readonly');self.gosb_combo.grid(row=1,column=0,sticky='ew',pady=(3,0))
        self.city_combo=ttk.Combobox(filters,textvariable=self.city_var,state='readonly');self.city_combo.grid(row=1,column=1,sticky='ew',padx=(8,0),pady=(3,0))
        tk.Label(filters,text='Сегмент',bg=p['panel'],fg=p['muted'],font=('Segoe UI',8,'bold')).grid(row=2,column=0,sticky='w',pady=(8,0))
        tk.Label(filters,text='Холдинг',bg=p['panel'],fg=p['muted'],font=('Segoe UI',8,'bold')).grid(row=2,column=1,sticky='w',padx=(8,0),pady=(8,0))
        self.segment_combo=ttk.Combobox(filters,textvariable=self.segment_var,state='readonly');self.segment_combo.grid(row=3,column=0,sticky='ew',pady=(3,0))
        self.holding_combo=ttk.Combobox(filters,textvariable=self.holding_var,state='readonly');self.holding_combo.grid(row=3,column=1,sticky='ew',padx=(8,0),pady=(3,0))
        filters.columnconfigure(0,weight=1);filters.columnconfigure(1,weight=1)
        self.gosb_combo.bind('<<ComboboxSelected>>',lambda e:self._apply_filters());self.city_combo.bind('<<ComboboxSelected>>',lambda e:self._apply_filters())
        self.segment_combo.bind('<<ComboboxSelected>>',lambda e:self._apply_filters());self.holding_combo.bind('<<ComboboxSelected>>',lambda e:self._apply_filters())
        row=tk.Frame(left,bg=p['panel']);row.pack(fill='x',padx=16,pady=(0,7))
        ttk.Checkbutton(row,text='Только избранные',variable=self.show_favorites,command=self._apply_filters).pack(side='left')
        self.count_label=tk.Label(row,text='',bg=p['panel'],fg=p['muted'],font=('Segoe UI',8));self.count_label.pack(side='right')
        cols=('name','city','gosb');self.tree=ttk.Treeview(left,columns=cols,show='headings',selectmode='browse')
        self.tree.heading('name',text='Университет');self.tree.heading('city',text='Город');self.tree.heading('gosb',text='ГОСБ')
        self.tree.column('name',width=190);self.tree.column('city',width=95);self.tree.column('gosb',width=80)
        self.tree.pack(fill='both',expand=True,padx=10,pady=(0,10));self.tree.bind('<<TreeviewSelect>>',self._on_select);self.tree.bind('<Double-1>',lambda e:self._show_details_window())

        right=tk.Frame(body,bg=p['panel'],highlightbackground=p['line'],highlightthickness=1);right.pack(side='left',fill='both',expand=True)
        map_top=tk.Frame(right,bg=p['panel'],height=48);map_top.pack(fill='x');map_top.pack_propagate(False)
        tk.Label(map_top,text='КАРТА УНИВЕРСИТЕТОВ',bg=p['panel'],fg=p['text'],font=('Segoe UI',12,'bold')).pack(side='left',padx=16,pady=12)
        self._button(map_top,'Офлайн-карта',self._choose_offline_map).pack(side='right',padx=5,pady=7)
        self._button(map_top,'Показать все',self._fit_all).pack(side='right',padx=5,pady=7)
        self.map_frame=tk.Frame(right,bg=p['mapbg']);self.map_frame.pack(fill='both',expand=True)
        if tkintermapview:
            self._start_offline_tile_server()
            self.map=tkintermapview.TkinterMapView(self.map_frame,corner_radius=0);self.map.pack(fill='both',expand=True)
            if self.tile_server:
                try: self.map.set_tile_server('http://127.0.0.1:8765/{z}/{x}/{y}.png', max_zoom=18)
                except Exception: pass
            self.map.set_position(55.75,37.62);self.map.set_zoom(4)
        else:
            self.map=None;tk.Label(self.map_frame,text='Не установлен модуль карты tkintermapview',bg=p['mapbg'],fg=p['text'],font=('Segoe UI',13)).pack(expand=True)
        footer=tk.Frame(right,bg=p['panel']);footer.pack(fill='x')
        self.status=tk.Label(footer,text='Готово',bg=p['panel'],fg=p['muted'],anchor='w');self.status.pack(side='left',padx=12,pady=9)
        self._button(footer,'Экспорт CSV',self._export_csv).pack(side='right',padx=7,pady=5)
        self._button(footer,'＋ Добавить вуз',self._add_one,True).pack(side='right',padx=4,pady=5)
        self.detail=tk.Frame(self.root,bg=p['panel'],highlightbackground=p['line'],highlightthickness=1);self.detail.pack(fill='x',padx=14,pady=(0,12));self._empty_details()
        self._update_filters_options();self._update_analytics()

    def _metric(self,parent,title,value,row,col,p):
        box=tk.Frame(parent,bg=p['panel2'],highlightbackground=p['line'],highlightthickness=1);box.grid(row=row,column=col,sticky='nsew',padx=4,pady=4)
        tk.Label(box,text=title,bg=p['panel2'],fg=p['muted'],font=('Segoe UI',8)).pack(anchor='w',padx=9,pady=(7,0))
        label=tk.Label(box,text=value,bg=p['panel2'],fg=p['text'],font=('Segoe UI',15,'bold'));label.pack(anchor='w',padx=9,pady=(1,7))
        parent.columnconfigure(col,weight=1)
        return label

    def _update_analytics(self):
        if not hasattr(self,'analytics_total'): return
        self.analytics_total.config(text=fmt(len(self.items)))
        self.analytics_cities.config(text=fmt(len({x.get('city') for x in self.items if x.get('city')})))
        self.analytics_students.config(text=fmt(sum(to_int(x.get('students')) for x in self.items)))
        self.analytics_teachers.config(text=fmt(sum(to_int(x.get('teachers')) for x in self.items)))
        self.analytics_segments.config(text=fmt(len({x.get('segment') for x in self.items if x.get('segment')})))
        self.analytics_holdings.config(text=fmt(len({x.get('holding') for x in self.items if x.get('holding')})))
        p=self._palette()
        for w in self.city_analytics.winfo_children(): w.destroy()
        counts={}
        for u in self.items: counts[u.get('city') or 'Не указан']=counts.get(u.get('city') or 'Не указан',0)+1
        top=sorted(counts.items(),key=lambda x:x[1],reverse=True)[:4]
        maxv=max([v for _,v in top],default=1)
        for city,n in top:
            line=tk.Frame(self.city_analytics,bg=p['panel']);line.pack(fill='x',pady=2)
            tk.Label(line,text=city,bg=p['panel'],fg=p['text'],font=('Segoe UI',8),width=19,anchor='w').pack(side='left')
            barbg=tk.Frame(line,bg=p['panel2'],height=7);barbg.pack(side='left',fill='x',expand=True,padx=4)
            tk.Frame(barbg,bg=p['accent'],height=7,width=max(4,int(110*n/maxv))).pack(side='left')
            tk.Label(line,text=str(n),bg=p['panel'],fg=p['muted'],font=('Segoe UI',8)).pack(side='right')

    def _update_filters_options(self):
        if hasattr(self,'gosb_combo'):
            self.gosb_combo['values']=['Все']+sorted({str(x.get('gosb')) for x in self.items if x.get('gosb')})
            self.city_combo['values']=['Все']+sorted({str(x.get('city')) for x in self.items if x.get('city')})
            self.segment_combo['values']=['Все']+sorted({str(x.get('segment')) for x in self.items if x.get('segment')})
            self.holding_combo['values']=['Все']+sorted({str(x.get('holding')) for x in self.items if x.get('holding')})
            if self.gosb_var.get() not in self.gosb_combo['values']: self.gosb_var.set('Все')
            if self.city_var.get() not in self.city_combo['values']: self.city_var.set('Все')
            if self.segment_var.get() not in self.segment_combo['values']: self.segment_var.set('Все')
            if self.holding_var.get() not in self.holding_combo['values']: self.holding_var.set('Все')

    def _empty_details(self):
        for w in self.detail.winfo_children(): w.destroy()
        p=self._palette();tk.Label(self.detail,text='Выбери вуз в списке или нажми на метку карты — здесь появится карточка университета.',bg=p['panel'],fg=p['muted'],font=('Segoe UI',9),pady=13).pack(anchor='w',padx=16)

    def _apply_filters(self):
        q=self.search_var.get().strip().casefold();g=self.gosb_var.get();city=self.city_var.get();segment=self.segment_var.get();holding=self.holding_var.get()
        self.filtered=[u for u in self.items if (g=='Все' or u.get('gosb')==g) and (city=='Все' or u.get('city')==city) and (segment=='Все' or u.get('segment')==segment) and (holding=='Все' or u.get('holding')==holding) and (not self.show_favorites.get() or u['id'] in self.favorites) and (not q or any(q in str(u.get(k,'')).casefold() for k in ('name','city','address','segment','holding','gosb')))]
        self._refresh_list();self._refresh_markers();self._update_analytics()

    def _refresh_list(self):
        self.tree.delete(*self.tree.get_children())
        for u in self.filtered:
            self.tree.insert('', 'end', iid=str(u['id']), values=(('★ ' if u['id'] in self.favorites else '')+u.get('name',''),u.get('city',''),u.get('gosb','')))
        self.count_label.config(text=f'{len(self.filtered)} / {len(self.items)}')
        self.total_badge.config(text=f'{len(self.items)} вузов в базе')

    def _on_select(self,_=None):
        sel=self.tree.selection()
        if not sel:return
        u=next((x for x in self.items if str(x['id'])==sel[0]),None)
        if u:self._select(u,center=True)

    def _select(self,u,center=False):
        self.selected=u;self._show_details_panel(u)
        # Brief highlight gives a tactile selection response similar to a mobile list.
        if hasattr(self,'detail'):
            p=self._palette();self.detail.configure(highlightbackground=p['accent'])
            self.root.after(220,lambda:self.detail.configure(highlightbackground=p['line']) if self.detail.winfo_exists() else None)
        coords=self._coords(u)
        if center and coords and self.map:self.map.set_position(*coords);self.map.set_zoom(14)

    def _show_details_panel(self,u):
        for w in self.detail.winfo_children():w.destroy()
        p=self._palette();top=tk.Frame(self.detail,bg=p['panel']);top.pack(fill='x',padx=16,pady=(9,2))
        tk.Label(top,text=u.get('name','Без названия'),bg=p['panel'],fg=p['text'],font=('Segoe UI',13,'bold'),wraplength=800).pack(side='left',anchor='w')
        self._button(top,'★ Избранное' if u['id'] in self.favorites else '☆ В избранное',self._toggle_selected_favorite).pack(side='right')
        info=f"{u.get('city','—')} · {u.get('address','Адрес не указан')}   |   ГОСБ: {u.get('gosb','—')}   |   Сегмент: {u.get('segment','—')}   |   Холдинг: {u.get('holding','—')}"
        tk.Label(self.detail,text=info,bg=p['panel'],fg=p['muted'],font=('Segoe UI',9),wraplength=1300,justify='left').pack(anchor='w',padx=16,pady=3)
        row=tk.Frame(self.detail,bg=p['panel']);row.pack(fill='x',padx=16,pady=(4,9))
        for label,key in [('Преподаватели','teachers'),('Студенты','students'),('В Сбере','sber')]:
            box=tk.Frame(row,bg=p['panel2']);box.pack(side='left',padx=(0,7))
            tk.Label(box,text=fmt(u.get(key,0)),bg=p['panel2'],fg=p['text'],font=('Segoe UI',11,'bold')).pack(padx=12,pady=(5,0))
            tk.Label(box,text=label,bg=p['panel2'],fg=p['muted'],font=('Segoe UI',8)).pack(padx=12,pady=(0,5))
        self._button(row,'Маршрут ↗',lambda:self._route(u),True).pack(side='right',padx=4)
        self._button(row,'Копировать адрес',lambda:self._copy_address(u)).pack(side='right',padx=4)

    def _show_details_window(self):
        if not self.selected:return
        u=self.selected;win=tk.Toplevel(self.root);win.title(u['name']);win.geometry('560x420')
        p=self._palette();win.configure(bg=p['bg'])
        tk.Label(win,text=u['name'],bg=p['bg'],fg=p['text'],font=('Segoe UI',16,'bold'),wraplength=510).pack(anchor='w',padx=22,pady=(20,12))
        for k,v in [('ГОСБ',u.get('gosb')),('Город',u.get('city')),('Адрес',u.get('address')),('Сегмент',u.get('segment')),('Холдинг',u.get('holding')),('Преподаватели',fmt(u.get('teachers'))),('Студенты',fmt(u.get('students'))),('В Сбере',fmt(u.get('sber')))]:
            tk.Label(win,text=f'{k}: {v or "—"}',bg=p['bg'],fg=p['text'],font=('Segoe UI',10)).pack(anchor='w',padx=24,pady=5)
        self._button(win,'Открыть маршрут',lambda:self._route(u),True).pack(anchor='w',padx=22,pady=15)

    def _toggle_selected_favorite(self):
        if not self.selected:return
        uid=self.selected['id']
        if uid in self.favorites:self.favorites.remove(uid)
        else:self.favorites.add(uid)
        self.fav_path.write_text(json.dumps(sorted(self.favorites)),encoding='utf-8')
        self._apply_filters();self._show_details_panel(self.selected)

    def _copy_address(self,u):
        self.root.clipboard_clear();self.root.clipboard_append(f"{u.get('city','')}, {u.get('address','')}");self.status.config(text='Адрес скопирован')

    def _route(self,u):
        webbrowser.open('https://yandex.ru/maps/?text='+quote(f"{u.get('city','')}, {u.get('address','')}"))

    def _coords(self,u):
        if u.get('lat') is not None and u.get('lon') is not None:return (u['lat'],u['lon'])
        key=f"{u.get('name')}|{u.get('city')}|{u.get('address')}";return self.cache.get(key)

    def _start_offline_tile_server(self):
        """Serve raster MBTiles locally; no network access is used for map tiles."""
        path = Path(self.offline_map_path) if self.offline_map_path else None
        if not path or not path.is_file():
            self.tile_server = None
            return
        try:
            with sqlite3.connect(str(path)) as db:
                tables = {r[0] for r in db.execute("SELECT name FROM sqlite_master WHERE type='table'")}
                if 'tiles' not in tables:
                    raise ValueError('В файле нет таблицы tiles формата MBTiles.')
                row = db.execute("SELECT value FROM metadata WHERE name='format'").fetchone() if 'metadata' in tables else None
                fmt = (row[0].lower() if row else 'png')
                if fmt not in ('png', 'jpg', 'jpeg'):
                    raise ValueError('Эта версия поддерживает растровые MBTiles (PNG/JPG). Векторный PBF пока не поддерживается.')
        except Exception as exc:
            self.offline_map_path = ''
            messagebox.showwarning('Офлайн-карта', str(exc))
            return

        db_path = str(path)
        class TileHandler(BaseHTTPRequestHandler):
            def do_GET(handler):
                try:
                    parts = handler.path.strip('/').split('/')
                    if len(parts) != 3: raise ValueError('bad tile path')
                    z, x, y = map(int, parts)
                    tms_y = (1 << z) - 1 - y
                    with sqlite3.connect(f'file:{db_path}?mode=ro', uri=True, timeout=10) as db:
                        found = db.execute('SELECT tile_data FROM tiles WHERE zoom_level=? AND tile_column=? AND tile_row=?', (z, x, tms_y)).fetchone()
                    if not found:
                        handler.send_error(404); return
                    data = found[0]
                    content = 'image/jpeg' if data[:3] == b'\xff\xd8\xff' else 'image/png'
                    handler.send_response(200); handler.send_header('Content-Type', content)
                    handler.send_header('Content-Length', str(len(data))); handler.send_header('Access-Control-Allow-Origin', '*')
                    handler.end_headers(); handler.wfile.write(data)
                except Exception:
                    handler.send_error(400)
            def log_message(self, *_args): pass
        try:
            self.tile_server = ThreadingHTTPServer(('127.0.0.1', 8765), TileHandler)
            self.tile_server_thread = threading.Thread(target=self.tile_server.serve_forever, daemon=True)
            self.tile_server_thread.start()
        except OSError:
            self.tile_server = None

    def _choose_offline_map(self):
        path = filedialog.askopenfilename(title='Выберите растровую офлайн-карту MBTiles', filetypes=[('MBTiles', '*.mbtiles'), ('Все файлы', '*.*')])
        if not path: return
        try:
            with sqlite3.connect(path) as db:
                tables = {r[0] for r in db.execute("SELECT name FROM sqlite_master WHERE type='table'")}
                if 'tiles' not in tables: raise ValueError('Это не MBTiles: отсутствует таблица tiles.')
                row = db.execute("SELECT value FROM metadata WHERE name='format'").fetchone() if 'metadata' in tables else None
                fmt = row[0].lower() if row else 'png'
                if fmt not in ('png', 'jpg', 'jpeg'):
                    raise ValueError('Нужна растровая карта PNG/JPG. Векторная PBF-карта в этой сборке не поддерживается.')
            self.offline_map_path = path
            self.map_config_path.write_text(json.dumps({'path': path}, ensure_ascii=False, indent=2), encoding='utf-8')
            if self.tile_server:
                self.tile_server.shutdown(); self.tile_server.server_close(); self.tile_server = None
            self._start_offline_tile_server()
            if not self.tile_server: raise RuntimeError('Не удалось запустить локальный сервер карты. Возможно, порт 8765 занят.')
            self.map.set_tile_server('http://127.0.0.1:8765/{z}/{x}/{y}.png', max_zoom=18)
            self.map.set_position(20, 0); self.map.set_zoom(2)
            self.status.config(text='Офлайн-карта подключена. Файл хранится отдельно от программы.')
            messagebox.showinfo('Офлайн-карта подключена', 'Карта будет загружаться с этого компьютера без интернета. Не перемещайте и не удаляйте файл MBTiles.')
        except Exception as exc:
            messagebox.showerror('Не удалось подключить карту', str(exc))

    def _load_map_markers(self):
        if not self.map:self.status.config(text='Карта недоступна: установите зависимости.');return
        self.status.config(text='Определяем координаты вузов…')
        threading.Thread(target=self._geocode_missing,daemon=True).start()

    def _geocode_missing(self):
        try:
            from geopy.geocoders import Nominatim
            from geopy.extra.rate_limiter import RateLimiter
            geolocator=Nominatim(user_agent='VuzMapWindows/3.0');geocode=RateLimiter(geolocator.geocode,min_delay_seconds=1.1,swallow_exceptions=True)
            pending=[u for u in self.items if not self._coords(u)]
            for i,u in enumerate(pending,1):
                for query in (f"{u.get('name')}, {u.get('city')}",f"{u.get('city')}, {u.get('address')}",u.get('city','')):
                    if not query.strip():continue
                    loc=geocode(query)
                    if loc:
                        key=f"{u.get('name')}|{u.get('city')}|{u.get('address')}";self.cache[key]=[loc.latitude,loc.longitude];self._save_cache();break
                if i%4==0:self.root.after(0,lambda i=i,n=len(pending):self.status.config(text=f'Поиск координат: {i}/{n}'))
            self.root.after(0,self._refresh_markers);self.root.after(0,lambda:self.status.config(text='Карта готова'))
        except Exception as e:self.root.after(0,lambda:self.status.config(text=f'Ошибка карты: {e}'))

    def _refresh_markers(self):
        if not self.map:return
        for m in self.markers:
            try:m.delete()
            except Exception:pass
        self.markers=[]
        for u in self.filtered:
            c=self._coords(u)
            if c:
                marker_options = {'text': None, 'command': lambda _marker,item=u:self._select(item,False)}
                if self.marker_icon is not None:
                    marker_options.update({'icon': self.marker_icon, 'icon_anchor': 'center'})
                marker=self.map.set_marker(c[0],c[1],**marker_options);self.markers.append(marker)

    def _fit_all(self):
        if not self.map:return
        pts=[self._coords(u) for u in self.filtered];pts=[p for p in pts if p]
        if pts:self.map.fit_bounding_box((max(p[0] for p in pts),min(p[1] for p in pts)),(min(p[0] for p in pts),max(p[1] for p in pts)))
        else:self.status.config(text='Координаты пока не найдены')

    def _import_file(self):
        path=filedialog.askopenfilename(title='Загрузить список вузов',filetypes=[('Excel и CSV','*.xlsx *.xlsm *.csv'),('Excel','*.xlsx *.xlsm'),('CSV','*.csv')])
        if not path:return
        try:
            suffix=Path(path).suffix.lower()
            if suffix=='.csv':
                with open(path,encoding='utf-8-sig',newline='') as f: rows=list(csv.reader(f))
            else:
                if load_workbook is None:raise RuntimeError('Для чтения Excel не установлен openpyxl. Обновите зависимости и пересоберите EXE.')
                ws=load_workbook(path,data_only=True,read_only=True).active
                rows=list(ws.iter_rows(values_only=True))
            imported=self._rows_to_items(rows)
            if not imported:raise ValueError('Не найдены строки с названием вуза. Проверьте столбцы файла.')
            existing={(x.get('name','').casefold(),x.get('city','').casefold(),x.get('address','').casefold()) for x in self.items}
            added=0
            for u in imported:
                key=(u['name'].casefold(),u['city'].casefold(),u['address'].casefold())
                if key in existing:continue
                u['id']=max([int(x.get('id',0)) for x in self.items]+[0])+1
                self.items.append(u);existing.add(key);added+=1
            self._save_items();self._update_filters_options();self._apply_filters()
            self.status.config(text=f'Импорт завершён: добавлено {added}, пропущено дубликатов {len(imported)-added}')
            if added:
                self.root.after(500,self._load_map_markers)
            messagebox.showinfo('Импорт вузов',f'Прочитано строк: {len(imported)}\nДобавлено новых вузов: {added}\nДубликатов пропущено: {len(imported)-added}\n\nДанные сохранены на этом компьютере.')
        except Exception as e:messagebox.showerror('Не удалось загрузить файл',str(e))

    def _rows_to_items(self,rows):
        rows=[list(r) for r in rows if r and any(clean(v) for v in r)]
        if not rows:return []
        headers=[clean(x).casefold() for x in rows[0]]
        aliases={
            'gosb':['госб','госб'], 'name':['вуз','наименорвание вуза','наименование вуза','название вуза','университет','name'],
            'city':['населенный пункт','населённый пункт','город','city'], 'address':['адрес','address'],
            'segment':['сегмент','segment'], 'holding':['холдинг','holding'],
            'teachers':['численность преподавателей','преподаватели','teachers'],
            'students':['численность студентов','студенты','students'], 'sber':['численность в сбере','в сбере','sber'],
            'lat':['широта','lat','latitude'], 'lon':['долгота','lon','longitude']}
        idx={}
        for field,names in aliases.items():
            for i,h in enumerate(headers):
                if any(h.startswith(n) for n in names):idx[field]=i;break
        positional=len(idx)<4
        out=[]
        for row in rows[1:]:
            def get(field,default=''):
                i=idx.get(field)
                if i is not None and i<len(row):return row[i]
                if positional:
                    fallback={'gosb':0,'name':1,'city':2,'address':3,'segment':4,'holding':5,'teachers':6,'students':7,'sber':8,'lat':9,'lon':10}.get(field)
                    if fallback is not None and fallback<len(row):return row[fallback]
                return default
            name=clean(get('name'))
            if not name:continue
            city=normalize_city(get('city'))
            out.append({'id':0,'gosb':clean(get('gosb')),'name':name,'city':city,'address':normalize_address(get('address'),city),'segment':clean(get('segment')),'holding':clean(get('holding')),'teachers':to_int(get('teachers')),'students':to_int(get('students')),'sber':to_int(get('sber')),'lat':to_float(get('lat')),'lon':to_float(get('lon'))})
        return out

    def _add_one(self):
        p=self._palette();win=tk.Toplevel(self.root);win.title('Добавить вуз');win.geometry('480x470');win.configure(bg=p['bg']);win.transient(self.root);win.grab_set()
        fields=[('Название','name'),('Город','city'),('Адрес','address'),('ГОСБ','gosb'),('Сегмент','segment'),('Холдинг','holding')];vars={}
        tk.Label(win,text='Новый университет',bg=p['bg'],fg=p['text'],font=('Segoe UI',16,'bold')).pack(anchor='w',padx=22,pady=18)
        for label,key in fields:
            tk.Label(win,text=label,bg=p['bg'],fg=p['muted'],font=('Segoe UI',9)).pack(anchor='w',padx=22)
            v=tk.StringVar();vars[key]=v;ttk.Entry(win,textvariable=v).pack(fill='x',padx=22,pady=(2,8),ipady=4)
        def save():
            if not vars['name'].get().strip() or not vars['address'].get().strip():messagebox.showwarning('Заполни данные','Нужны хотя бы название и адрес.');return
            u={k:vars[k].get().strip() for _,k in fields};u.update({'id':max([int(x.get('id',0)) for x in self.items]+[0])+1,'teachers':0,'students':0,'sber':0,'lat':None,'lon':None})
            self.items.append(u);self._save_items();self._update_filters_options();self._apply_filters();win.destroy();self.status.config(text='Вуз добавлен');self.root.after(400,self._load_map_markers)
        self._button(win,'Сохранить вуз',save,True).pack(anchor='e',padx=22,pady=15)

    def _settings(self):
        p=self._palette();win=tk.Toplevel(self.root);win.title('Настройки VuzMap');win.geometry('440x330');win.configure(bg=p['bg']);win.transient(self.root)
        tk.Label(win,text='Настройки оформления',bg=p['bg'],fg=p['text'],font=('Segoe UI',16,'bold')).pack(anchor='w',padx=22,pady=(20,15))
        tk.Label(win,text='Тема приложения',bg=p['bg'],fg=p['muted'],font=('Segoe UI',9)).pack(anchor='w',padx=22)
        theme=tk.StringVar(value=self.theme);row=tk.Frame(win,bg=p['bg']);row.pack(anchor='w',padx=22,pady=8)
        ttk.Radiobutton(row,text='Светлая',value='light',variable=theme).pack(side='left',padx=(0,15));ttk.Radiobutton(row,text='Тёмная',value='dark',variable=theme).pack(side='left')
        tk.Label(win,text='Яркость интерфейса',bg=p['bg'],fg=p['muted'],font=('Segoe UI',9)).pack(anchor='w',padx=22,pady=(12,0))
        bright=tk.IntVar(value=self.brightness);tk.Scale(win,from_=60,to=120,orient='horizontal',variable=bright,bg=p['bg'],fg=p['text'],troughcolor=p['line'],highlightthickness=0,length=370).pack(padx=22,fill='x')
        tk.Label(win,text='Яркость меняет оформление внутри программы, а не экран Windows.',bg=p['bg'],fg=p['muted'],font=('Segoe UI',8),wraplength=380).pack(anchor='w',padx=22,pady=5)
        def apply():
            self.theme=theme.get();self.brightness=bright.get();self._style();self._build_ui();self._apply_filters();self._refresh_markers();win.destroy()
        self._button(win,'Применить настройки',apply,True).pack(anchor='e',padx=22,pady=15)

    def _export_csv(self):
        path=filedialog.asksaveasfilename(defaultextension='.csv',filetypes=[('CSV','*.csv')],initialfile='vuzmap_export.csv')
        if not path:return
        try:
            with open(path,'w',newline='',encoding='utf-8-sig') as f:
                w=csv.DictWriter(f,fieldnames=FIELDS,extrasaction='ignore');w.writeheader();w.writerows(self.filtered)
            self.status.config(text=f'Экспортировано записей: {len(self.filtered)}')
        except Exception as e:messagebox.showerror('Ошибка экспорта',str(e))

if __name__=='__main__':
    root=tk.Tk();app=VuzMapApp(root)
    def close_app():
        try:
            if app.tile_server: app.tile_server.shutdown(); app.tile_server.server_close()
        except Exception: pass
        root.destroy()
    root.protocol('WM_DELETE_WINDOW', close_app);root.mainloop()
