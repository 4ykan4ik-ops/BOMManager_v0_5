"""KOMPAS BOM Manager 0.5: hierarchical assembly and consolidated BOM."""
import sys,threading,queue,traceback,re
from collections import defaultdict
from pathlib import Path
from datetime import datetime
import tkinter as tk
from tkinter import ttk,filedialog,messagebox,colorchooser
from bom_core import HEADERS,TREE_HEADERS,SECTIONS,BOMModel,SERVICE_HEADERS
from stk_theme import STKTheme
from export_xlsx import export,export_tree
from palette import DEFAULTS,SUGGESTED,load_palette,save_palette,soft_color,tag,normalize

PAGE_SIZE=500

def default_filename(mode,root,when=None,fallback="Главная сборка"):
    prefix="Состав по сборкам" if mode=="details" else "Сводный состав"
    designation=root.designation.strip() if root is not None else ""
    name=root.name.strip() if root is not None else ""
    label=" ".join(x for x in (designation,name) if x) or fallback
    # Windows-safe filename; the user can still change it in the save dialog.
    label=re.sub(r'[<>:"/\\|?*\x00-\x1f]+','_',label).strip(" .")
    label=label[:140].rstrip(" .") or "Главная сборка"
    stamp=(when or datetime.now()).strftime("%Y-%m-%d_%H-%M-%S")
    return f"{prefix} - {label} - {stamp}.xlsx"

class Tooltip:
    def __init__(self,widget,text):
        self.widget=widget;self.text=text;self.timer=None;self.tip=None
        widget.bind("<Enter>",self.enter,add="+");widget.bind("<Leave>",self.leave,add="+");widget.bind("<ButtonPress>",self.leave,add="+")
    def enter(self,event):
        self.leave();self.timer=self.widget.after(500,self.show)
    def leave(self,event=None):
        if self.timer is not None:self.widget.after_cancel(self.timer);self.timer=None
        if self.tip is not None:self.tip.destroy();self.tip=None
    def show(self):
        self.timer=None;self.tip=tk.Toplevel(self.widget)
        self.tip.wm_overrideredirect(True)
        x=self.widget.winfo_rootx();y=self.widget.winfo_rooty()+self.widget.winfo_height()+5
        self.tip.wm_geometry(f"+{x}+{y}")
        tk.Label(self.tip,text=self.text,justify="left",wraplength=430,background="#EEF4FC",foreground="#193A59",relief="solid",borderwidth=1,padx=10,pady=7).pack()

class App:
    def __init__(self,root,palette_path=None):
        self.palette_path=palette_path;self.palette=load_palette(palette_path);self.expand_generation=0
        self.root=root;root.title("KOMPAS BOM Manager | 0.5 / СТК Enterprise")
        root.geometry("1500x850");root.minsize(1040,650)
        self.theme=STKTheme(root);self.theme.header(self.logs);work=self.theme.workspace()
        body=ttk.Frame(work,padding=12,style="Card.TFrame");body.pack(fill="both",expand=True,padx=16,pady=12)
        ttk.Label(body,text="Ведомость состава изделия (BOM)",font=self.theme.fonts["panel"]).pack(anchor="w")
        self.status=tk.StringVar(value="Откройте сборку A3D. Изменения в таблицах не изменяют документы КОМПАСа.")
        ttk.Label(body,textvariable=self.status,wraplength=1300).pack(anchor="w",pady=5)
        bar=ttk.Frame(body);bar.pack(fill="x",pady=5)
        self.scan_button=ttk.Button(bar,text="Анализ сборки",command=self.scan,style="Primary.TButton");self.scan_button.pack(side="left",padx=3)
        self.stop_button=ttk.Button(bar,text="Отмена",command=self.stop,state="disabled");self.stop_button.pack(side="left",padx=3)
        self.include=tk.BooleanVar(value=False);self.explode=tk.BooleanVar(value=True)
        self.include_check=ttk.Checkbutton(bar,text="Включить исключённые из спецификации ⓘ",variable=self.include)
        self.include_check.pack(side="left",padx=10)
        self.include_help=Tooltip(self.include_check,"Включено: показывать компоненты, у которых в КОМПАС-3D отключена опция «Включить в спецификацию». Выключено: такие компоненты и исключённые ветви пропускаются. Включение влияет только на отчёт BOM, не изменяет модель. Применяется при обновлении состава.")
        self.explode_check=ttk.Checkbutton(bar,text="Раскрывать стандартные и покупные сборки ⓘ",variable=self.explode)
        self.explode_check.pack(side="left",padx=10)
        self.palette_button=ttk.Button(bar,text="Цвета разделов",command=self.palette_dialog,image=self.theme.icons["color"],compound="left");self.palette_button.pack(side="right",padx=3)
        self.explode_help=Tooltip(self.explode_check,"Включено: считать не только покупную или стандартную сборку, но и все её внутренние компоненты.\nВыключено: учитывать такую сборку как одну готовую позицию, без её внутренностей.\nОбычные сборочные единицы и подсборки, представленные составными частями, раскрываются всегда. Применяется при обновлении состава.")
        ttk.Label(body,text="Двойной щелчок по разделу или кнопка «Изменить раздел». Правки отражаются на обеих вкладках, но не записываются в КОМПАС.",wraplength=1200).pack(anchor="w",pady=5)
        options=ttk.Frame(body);options.pack(fill="x",pady=(0,5))
        ttk.Label(options,text="Показывать столбцы:").pack(side="left",padx=(0,10))
        self.show_control=tk.BooleanVar(value=False);self.show_kind=tk.BooleanVar(value=False)
        self.control_check=ttk.Checkbutton(options,text="Контроль",variable=self.show_control,command=self.apply_columns);self.control_check.pack(side="left",padx=(0,16))
        self.kind_check=ttk.Checkbutton(options,text="Тип объекта",variable=self.show_kind,command=self.apply_columns);self.kind_check.pack(side="left")
        ttk.Label(options,text="(на обеих вкладках и в Excel)").pack(side="left",padx=12)
        self.tabs=ttk.Notebook(body);self.tabs.pack(fill="both",expand=True)
        self.trees={};self.update_buttons={};self.edit_buttons={};self.export_buttons={};self.pages={};self.page_labels={};self.prev_buttons={};self.next_buttons={};self.filter_vars={}
        self.make_tab("details","1. Состав по сборкам",TREE_HEADERS,[145,200,330,195,165,80,65,210])
        self.make_tab("summary","2. Сводный состав",HEADERS,[200,200,350,180,85,65,240])
        self.messages=queue.Queue();self.cancel=threading.Event();self.model=None;self.summary={};self.issues=[];self.errors=[];self.busy=False;self.filtered={};self.dirty=False
        self.root.after(80,self.poll)
        self.set_busy(False)
    def make_tab(self,mode,title,headers,widths):
        tab=ttk.Frame(self.tabs,padding=5);self.tabs.add(tab,text=title)
        btns=ttk.Frame(tab);btns.pack(fill="x",pady=(0,5))
        self.update_buttons[mode]=ttk.Button(btns,text="Обновить состав",command=self.scan,image=self.theme.icons["restore"],compound="left");self.update_buttons[mode].pack(side="left",padx=3)
        self.edit_buttons[mode]=ttk.Button(btns,text="Изменить раздел",command=lambda:self.edit(mode));self.edit_buttons[mode].pack(side="left",padx=3)
        caption="Сохранить состав в Excel" if mode=="details" else "Сохранить сводный состав в Excel"
        self.export_buttons[mode]=ttk.Button(btns,text=caption,style="Primary.TButton",command=lambda:self.save(mode));self.export_buttons[mode].pack(side="left",padx=3)
        ttk.Label(btns,text="Поиск:").pack(side="left",padx=(15,2));self.filter_vars[mode]=tk.StringVar()
        entry=ttk.Entry(btns,textvariable=self.filter_vars[mode],width=23);entry.pack(side="left",padx=2)
        entry.bind("<Return>",lambda e:self.filter(mode));ttk.Button(btns,text="Найти",command=lambda:self.filter(mode)).pack(side="left",padx=2)
        ttk.Button(btns,text="Сброс",command=lambda mode=mode:(self.filter_vars[mode].set(""),self.filter(mode))).pack(side="left",padx=2)
        self.pages[mode]=0;self.page_labels[mode]=tk.StringVar(value="0 строк")
        if mode=="summary":
            self.next_buttons[mode]=ttk.Button(btns,text="→",command=lambda:self.move_page(mode,1));self.next_buttons[mode].pack(side="right")
            ttk.Label(btns,textvariable=self.page_labels[mode]).pack(side="right",padx=5)
            self.prev_buttons[mode]=ttk.Button(btns,text="←",command=lambda:self.move_page(mode,-1));self.prev_buttons[mode].pack(side="right")
        else:
            self.toggle_button=ttk.Button(btns,text="Свернуть",command=self.toggle_tree);self.toggle_button.pack(side="right",padx=3)
            ttk.Label(btns,textvariable=self.page_labels[mode]).pack(side="right",padx=5)
        area=ttk.Frame(tab);area.pack(fill="both",expand=True)
        # Native expandable tree; no CAD thumbnails or heavy image rendering.
        detail=mode=="details"
        shown_headers=(headers[1:] if detail else headers)+SERVICE_HEADERS
        shown_widths=(widths[1:] if detail else widths)+[290,190]
        tree=ttk.Treeview(area,columns=tuple(str(i) for i in range(len(shown_headers))),show="tree headings" if detail else "headings",selectmode="extended",style="BOM.Treeview");self.trees[mode]=tree
        tree.configure(displaycolumns=tuple(tree["columns"][:-2]))
        st=ttk.Style(self.root)
        st.configure("BOM.Treeview",background="#FFFFFF",fieldbackground="#FFFFFF",foreground="#16273A",rowheight=28,borderwidth=1)
        st.configure("BOM.Treeview.Heading",background="#DDE6F0",foreground="#193A59",relief="flat",padding=(5,7))
        st.map("BOM.Treeview",background=[("selected","#C9DDF5")],foreground=[("selected","#102A43")])
        self.configure_palette(tree)
        tree.tag_configure("branch",font=self.theme.fonts["heading"])
        if detail:
            tree.heading("#0",text=headers[0]);tree.column("#0",width=widths[0],minwidth=120,stretch=False)
            tree.bind("<<TreeviewOpen>>",self.open_branch)
            tree.bind("<<TreeviewClose>>",self.close_branch)
        for i,(h,w) in enumerate(zip(shown_headers,shown_widths)):
            tree.heading(str(i),text=h);tree.column(str(i),width=w,minwidth=55,stretch=False,anchor="center" if h in ("Кол-во","Ед.","Уровень") else "w")
        x=ttk.Scrollbar(area,orient="horizontal",command=tree.xview);y=ttk.Scrollbar(area,orient="vertical",command=tree.yview)
        tree.configure(xscrollcommand=x.set,yscrollcommand=y.set);x.pack(side="bottom",fill="x");y.pack(side="right",fill="y");tree.pack(fill="both",expand=True)
        tree.bind("<Double-1>",lambda e:self.double_click(mode,e))
        info="Главная сборка → подсборки → компоненты. Одинаковые детали и компоненты внутри одной подсборки объединены. Кол-во в ветви — на одну родительскую сборку. Раскройте стрелку слева." if mode=="details" else "Суммарное количество с учётом заданного количества родительских сборок. Подсборки, представленные составными частями, и главная сборка как самостоятельные позиции не включаются."
        ttk.Label(tab,text=info,wraplength=1200).pack(anchor="w",pady=5)
    def column_flags(self):return bool(self.show_control.get()),bool(self.show_kind.get())
    def apply_columns(self):
        control,kind=self.column_flags()
        for tree in self.trees.values():
            cols=list(tree["columns"]);visible=cols[:-2]
            if control:visible.append(cols[-2])
            if kind:visible.append(cols[-1])
            tree.configure(displaycolumns=visible)
    def items(self,mode):
        return [] if self.model is None else self.model.tree_rows if mode=="details" else self.model.summary
    def filter(self,mode):
        self.pages[mode]=0;self.refresh(mode)
    def move_page(self,mode,step):
        self.pages[mode]+=step;self.refresh(mode)
    def refresh(self,mode):
        if mode=="details":
            self.refresh_tree();return
        tree=self.trees[mode];tree.delete(*tree.get_children())
        items=self.items(mode);q=self.filter_vars[mode].get().strip().casefold();flags=self.column_flags()
        indices=[i for i,r in enumerate(items) if not q or q in " ".join(str(v) for v in r.values(*flags)).casefold()]
        self.filtered[mode]=indices
        last=max(0,(len(indices)-1)//PAGE_SIZE);p=min(max(0,self.pages[mode]),last);self.pages[mode]=p
        for row_no,i in enumerate(indices[p*PAGE_SIZE:(p+1)*PAGE_SIZE]):
            iid=str(i);tree.insert("","end",iid=iid,values=[str(v) for v in items[i].values(True,True)]);tree.item(iid,tags=(tag(items[i].data.section),))
        self.page_labels[mode].set(f"{p+1}/{last+1} | {len(indices)} строк")
        self.prev_buttons[mode].configure(state="normal" if p>0 else "disabled")
        self.next_buttons[mode].configure(state="normal" if p<last else "disabled")
    def refresh_tree(self,collapsed=False):
        self.expand_generation+=1
        tree=self.trees["details"];tree.delete(*tree.get_children())
        items=self.items("details");self.tree_index={r.node_id:i for i,r in enumerate(items)}
        self.tree_children=defaultdict(list)
        q=self.filter_vars["details"].get().strip().casefold();flags=self.column_flags()
        if q:
            matches={r.node_id for r in items if q in " ".join(str(v) for v in r.values(*flags)).casefold()}
            keep={()}
            for node in matches:
                for depth in range(len(node)+1):keep.add(node[:depth])
        else:
            matches=set();keep=set(self.tree_index)
        for i,r in enumerate(items):
            if r.node_id and r.node_id in keep:self.tree_children[r.parent_id].append(i)
        self.page_labels["details"].set(f"{len(matches)} совп. / {len(items)}" if q else f"{len(items)} строк")
        self.toggle_button.configure(text="Развернуть" if collapsed else "Свернуть",state="normal" if items else "disabled")
        if not items:return
        self.insert_node(0,"")
        if collapsed:return
        self.populate_branch("0")
        tree.item("0",open=True)
        if q:
            # Open only paths needed to see hits; preserve real parent relationships.
            for i,r in enumerate(items):
                if r.node_id in keep and self.tree_children.get(r.node_id):
                    iid=str(i)
                    if tree.exists(iid):
                        self.populate_branch(iid);tree.item(iid,open=True)
    def insert_node(self,index,parent):
        tree=self.trees["details"];r=self.items("details")[index]
        vals=r.values(True,True);iid=str(index)
        tree.insert(parent,"end",iid=iid,text=str(vals[0]),values=[str(v) for v in vals[1:]],tags=(tag(r.data.section),"branch") if r.has_children or index==0 else (tag(r.data.section),))
        if self.tree_children.get(r.node_id):tree.insert(iid,"end",iid="placeholder:"+iid,text="…")
    def populate_branch(self,iid):
        tree=self.trees["details"]
        placeholder="placeholder:"+iid
        if not tree.exists(placeholder):return
        tree.delete(placeholder)
        r=self.items("details")[int(iid)]
        for i in self.tree_children.get(r.node_id,()):self.insert_node(i,iid)
    def open_branch(self,event):
        iid=event.widget.focus()
        if iid and iid.isdigit():self.populate_branch(iid)
        if iid=="0":self.toggle_button.configure(text="Свернуть")
    def close_branch(self,event):
        if event.widget.focus()=="0":self.toggle_button.configure(text="Развернуть")
    def toggle_tree(self):
        tree=self.trees["details"]
        if not tree.exists("0"):return
        if tree.item("0","open"):
            self.refresh_tree(collapsed=True)
            return
        # Expand in batches. A second click or changing the filter cancels the pending expansion.
        self.expand_generation+=1;generation=self.expand_generation
        self.toggle_button.configure(text="Свернуть")
        self.populate_branch("0");tree.item("0",open=True)
        branch_indices=iter(i for i,r in enumerate(self.items("details")) if i and self.tree_children.get(r.node_id))
        def step():
            if generation!=self.expand_generation:return
            for _ in range(150):
                i=next(branch_indices,None)
                if i is None:return
                iid=str(i)
                if tree.exists(iid):
                    self.populate_branch(iid);tree.item(iid,open=True)
            self.root.after(1,step)
        step()
    def configure_palette(self,tree):
        for section,color in self.palette.items():
            tree.tag_configure(tag(section),background=color or "#FFFFFF",foreground="#202D34")
    def apply_palette(self,new):
        save_palette(new,self.palette_path)
        self.palette=load_palette(self.palette_path)
        for tree in self.trees.values():self.configure_palette(tree)
    def palette_dialog(self):
        t=tk.Toplevel(self.root);t.title("Цвета разделов BOM");t.transient(self.root);t.grab_set();t.resizable(False,False)
        frame=ttk.Frame(t,padding=16);frame.pack(fill="both",expand=True)
        ttk.Label(frame,text="Цвета разделов",font=self.theme.fonts["panel"]).grid(row=0,column=0,columnspan=2,sticky="w")
        ttk.Label(frame,text="По умолчанию строки без заливки. Выберите цвет для нужного раздела; яркие цвета смягчаются. Цвета действуют и в Excel.",wraplength=390).grid(row=1,column=0,columnspan=2,sticky="w",pady=(4,12))
        draft=self.palette.copy();buttons={}
        def update_swatch(section):
            color=draft[section] or "#FFFFFF"
            buttons[section].configure(bg=color,activebackground=color,text=draft[section] or "Без цвета")
        def pick(section):
            _,hexcolor=colorchooser.askcolor(color=draft[section] or SUGGESTED[section],title=section,parent=t)
            if hexcolor:
                draft[section]=soft_color(hexcolor);update_swatch(section)
        def clear(section):
            draft[section]=None;update_swatch(section)
        for row,section in enumerate(DEFAULTS,2):
            ttk.Label(frame,text=section).grid(row=row,column=0,sticky="w",padx=(0,24),pady=3)
            btn=tk.Button(frame,width=13,text=draft[section] or "Без цвета",bg=draft[section] or "#FFFFFF",fg="#202D34",activebackground=draft[section] or "#FFFFFF",relief="flat",command=lambda section=section:pick(section))
            btn.grid(row=row,column=1,sticky="e",pady=3);buttons[section]=btn
            ttk.Button(frame,text="×",width=3,command=lambda section=section:clear(section)).grid(row=row,column=2,padx=(6,0))
        def reset():
            draft.clear();draft.update(normalize())
            for section in buttons:update_swatch(section)
        def apply():
            try:self.apply_palette(draft);t.destroy()
            except OSError as e:messagebox.showerror("Цвета групп",str(e),parent=t)
        bottom=ttk.Frame(frame);bottom.grid(row=len(DEFAULTS)+2,column=0,columnspan=3,sticky="ew",pady=(12,0))
        ttk.Button(bottom,text="По умолчанию",command=reset).pack(side="left")
        ttk.Button(bottom,text="Отмена",command=t.destroy).pack(side="right",padx=3)
        ttk.Button(bottom,text="Применить",style="Primary.TButton",command=apply).pack(side="right")
    def refresh_all(self):
        for mode in ("details","summary"):self.refresh(mode)
    def double_click(self,mode,event):
        tree=self.trees[mode]
        if tree.identify_region(event.x,event.y)=="cell" and tree.identify_column(event.x)==("#3" if mode=="details" else "#1"):
            iid=tree.identify_row(event.y)
            if iid:tree.selection_set(iid);self.edit(mode)
    def edit(self,mode):
        if self.busy or self.model is None:return
        selected=[self.items(mode)[int(i)] for i in self.trees[mode].selection() if i.isdigit() and self.items(mode)[int(i)].members]
        if not selected:
            messagebox.showinfo("Редактирование","Выберите одну или несколько строк.",parent=self.root);return
        ids={i for row in selected for i in row.members}
        t=tk.Toplevel(self.root);t.title("Раздел спецификации");t.transient(self.root);t.grab_set();t.resizable(False,False)
        frame=ttk.Frame(t,padding=15);frame.pack(fill="both",expand=True)
        text=f"Выбрано строк: {len(selected)}. Будет изменён раздел у {len(ids)} учтённых экземпляров." 
        ttk.Label(frame,text=text,wraplength=410).pack(anchor="w",pady=5)
        ttk.Label(frame,text="Только в таблицах BOM. Документы КОМПАСа не изменяются.",wraplength=410).pack(anchor="w",pady=3)
        choices=list(dict.fromkeys([*SECTIONS,*(r.data.section for r in self.model.summary)]))
        value=tk.StringVar(value=selected[0].data.section)
        field=ttk.Combobox(frame,textvariable=value,values=choices,width=42);field.pack(fill="x",pady=8);field.focus_set()
        def apply():
            try:
                n=self.model.change_section(ids,value.get())
                self.dirty=self.dirty or bool(n)
                self.record_summary()
                self.refresh_all();self.set_busy(False)
                self.status.set(f"Раздел обновлён у {n} экземпляров. Сводная BOM пересчитана.")
                t.destroy()
            except ValueError as e:messagebox.showerror("Раздел",str(e),parent=t)
        bottom=ttk.Frame(frame);bottom.pack(fill="x")
        ttk.Button(bottom,text="Отмена",command=t.destroy).pack(side="right",padx=3)
        ttk.Button(bottom,text="Применить",style="Primary.TButton",command=apply).pack(side="right")
        field.bind("<Return>",lambda e:apply())
    def record_summary(self):
        if self.model is not None:
            self.summary["Строк состава"]=len(self.model.tree_rows)
            self.summary["Уникальных строк BOM"]=len(self.model.summary)
            self.summary["Строк BOM с замечаниями"]=sum(bool(r.warnings) for r in self.model.summary)
    def set_busy(self,on,scan=False):
        self.busy=on;self.scan_button.configure(state="disabled" if on else "normal")
        for mode in ("details","summary"):
            state="normal" if not on and self.items(mode) else "disabled"
            self.update_buttons[mode].configure(state="disabled" if on else "normal")
            self.export_buttons[mode].configure(state=state);self.edit_buttons[mode].configure(state=state)
        self.stop_button.configure(state="normal" if on and scan else "disabled")
    def scan(self,expected_path=None):
        if self.busy:return
        if self.dirty and expected_path is None and not messagebox.askyesno("Обновить состав","Обновление заново прочитает свойства из КОМПАС-3D. Ручные изменения разделов в BOM будут сброшены. Продолжить?",parent=self.root):return
        self.cancel.clear()
        for mode in ("details","summary"):self.filter_vars[mode].set("");self.pages[mode]=0
        self.set_busy(True,True)
        include=self.include.get();explode=self.explode.get();self.status.set("Читаю состав на всех уровнях. Не редактируйте сборку до завершения.")
        def run():
            initialized=False
            try:
                import pythoncom
                pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED);initialized=True
                from bom_kompas import Reader
                rows,a,path,seconds=Reader().read(expected_path,lambda n:self.messages.put(("progress",n)),self.cancel.is_set,include,explode)
                model=BOMModel(a.captures,a.root)
                issues=a.issues+["Учитываются доступные вставки компонентов, включая массивы и копии. Ручные записи спецификации без 3D-вставок не включены."]
                summary={"Сборка":Path(path).name,"Считано экземпляров":a.scanned,"Исключено по параметрам":a.excluded,"Время анализа, с":round(seconds,3),"Прочитано файлов подсборок":a.source_reads,"Дата":datetime.now().isoformat(timespec="seconds")}
                self.messages.put(("done",(model,issues,summary)))
            except Exception as e:self.messages.put(("error",(str(e),traceback.format_exc())))
            finally:
                if initialized:pythoncom.CoUninitialize()
        threading.Thread(target=run,daemon=True).start()
    def stop(self):self.cancel.set();self.status.set("Отменяю анализ после текущего вызова КОМПАС.")
    def save(self,mode,target=None):
        if self.busy or not self.items(mode):return
        name=default_filename(mode,self.model.root,fallback=str(self.summary.get("Сборка","Главная сборка")))
        path=target or filedialog.asksaveasfilename(parent=self.root,defaultextension=".xlsx",filetypes=[("Excel","*.xlsx")],initialfile=name)
        if not path:return
        self.set_busy(True);self.status.set("Создаю файл Excel со всеми строками, независимо от фильтра...")
        rows=self.items(mode)
        writer=export_tree if mode=="details" else export
        palette=self.palette.copy();control,kind=self.column_flags()
        def run():
            try:self.messages.put(("saved",str(writer(path,rows,self.issues,self.summary,palette,control,kind))))
            except Exception as e:self.messages.put(("error",(str(e),traceback.format_exc())))
        threading.Thread(target=run,daemon=True).start()
    def poll(self):
        try:
            while True:
                kind,val=self.messages.get_nowait()
                if kind=="progress":self.status.set(f"Обработано экземпляров: {val:,}".replace(","," "))
                elif kind=="done":
                    self.model,self.issues,self.summary=val
                    self.dirty=False
                    self.record_summary();self.refresh_all()
                    self.status.set(f"Дерево: {len(self.model.tree_rows)} строк (с главной сборкой) | Сводный состав: {len(self.model.summary)} строк | Время: {self.summary['Время анализа, с']} с")
                    self.set_busy(False)
                elif kind=="saved":self.status.set("Excel сохранён: "+val);self.set_busy(False)
                elif kind=="error":
                    self.errors.append(val[1]);self.status.set("Операция не завершена: "+val[0]);self.set_busy(False);messagebox.showerror("BOM Manager",val[0],parent=self.root)
        except queue.Empty:pass
        self.root.after(80,self.poll)
    def logs(self):
        t=tk.Toplevel(self.root);t.title("Журнал BOM Manager");t.geometry("900x550")
        txt=tk.Text(t,wrap="word");txt.pack(fill="both",expand=True)
        details=[]
        if self.model is not None:
            for r in self.model.tree_rows:
                if r.data.warning:details.append(f"{r.data.designation} {r.data.name} [{r.data.section}; {r.data.kind}]: {r.data.warning}")
            for r in self.model.summary:
                for warning in sorted(r.warnings):
                    if warning not in r.data.warning:details.append(f"{r.data.designation} {r.data.name}: {warning}")
        txt.insert("1.0","\n".join(self.errors+self.issues+[f"{k}: {v}" for k,v in self.summary.items()]+["","Контроль данных:"]+details))
        txt.configure(state="disabled")
if __name__=="__main__":
    sys.coinit_flags=2
    root=tk.Tk();App(root);root.mainloop()
