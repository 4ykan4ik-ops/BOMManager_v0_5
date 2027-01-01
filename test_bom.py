import unittest
from decimal import Decimal
from pathlib import Path
import tempfile,xml.etree.ElementTree as ET,zipfile
from bom_core import Occurrence,Aggregator,Capture,BOMModel,HEADERS,DETAIL_HEADERS,classify,standard_from_text,section_value
from export_xlsx import export,export_details

class BOMTests(unittest.TestCase):
    def test_blank_section(self):
        self.assertEqual(classify(None)[0],"Детали")
    def test_complex_section(self):
        self.assertEqual(classify('<document value="Стандартные изделия" type="string"/>')[0],"Стандартные изделия")
    def test_unknown_section(self):
        self.assertEqual(classify("Специальный раздел")[0],"Специальный раздел")
        self.assertEqual(classify("987")[0],"Не определён")
        with self.assertRaises(ValueError):section_value("<document><node/></document>")
    def test_group_count_and_metadata_conflict(self):
        a=Aggregator()
        for _ in range(5):a.add(Occurrence("Детали","A-1","Test",source="a.m3d"))
        a.add(Occurrence("Детали","A-1","Test",material="different",source="b.m3d"))
        rows=a.finish()
        self.assertEqual(sorted(r.quantity for r in rows),[1,5])
        self.assertTrue(all(r.warnings for r in rows))
    def test_missing_identity_sources(self):
        a=Aggregator()
        for path in ["a.m3d","b.m3d","a.m3d"]:a.add(Occurrence("Детали","","Test",source=path))
        self.assertEqual(sorted(r.quantity for r in a.finish()),[1,2])
    def test_standard_extraction(self):
        self.assertEqual(standard_from_text("TEST ГОСТ Р 1234-2020","ISO 1000"),"ГОСТ Р 1234-2020; ISO 1000")
        self.assertEqual(standard_from_text("name"),"")
    def test_material_units(self):
        a=Aggregator()
        for qty,unit in [(Decimal("1.5"),"м"),(Decimal("2.2"),"м"),(Decimal(1),"шт.")]:
            a.add(Occurrence("Материалы","","Test",unit=unit,quantity=qty))
        self.assertEqual(sorted(r.quantity for r in a.finish()),[Decimal(1),Decimal("3.7")])
    def test_export(self):
        a=Aggregator();a.add(Occurrence("Детали","=1+1","Test <>&",quantity=Decimal(2)))
        with tempfile.TemporaryDirectory() as td:
            path=export(Path(td)/"test.xlsx",a.finish(),["test"],{"count":1})
            with zipfile.ZipFile(path) as z:
                self.assertIsNone(z.testzip())
                for n in z.namelist():
                    if n.endswith((".xml",".rels")):ET.fromstring(z.read(n))
                ns={"s":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
                sh=ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
                self.assertEqual(sh.find(".//s:c[@r='E2']/s:v",ns).text,"2")
                self.assertEqual(sh.find(".//s:c[@r='B2']/s:is/s:t",ns).text,"=1+1")
                self.assertIsNone(sh.find(".//s:f",ns))
    def test_nested_views_and_edits(self):
        part=Occurrence("Детали","TEST-01","Fixture")
        module=Occurrence("Сборочные единицы","TEST-2","Module")
        caps=[Capture((),"Root",1,module),Capture((),"Root",1,module),
              Capture((1,),"Root / module [1]",2,part),Capture((1,),"Root / module [1]",2,part),
              Capture((2,),"Root / module [2]",2,part)]
        model=BOMModel(caps)
        self.assertEqual(len(model.details),3)
        self.assertEqual(next(r for r in model.summary if r.data.designation=="TEST-01").quantity,3)
        direct=next(r for r in model.details if r.parent_id==(1,))
        self.assertEqual(direct.row.quantity,2)
        model.change_section(direct.members,"Прочие изделия")
        self.assertEqual(next(r for r in model.summary if r.data.section=="Прочие изделия").quantity,2)
        self.assertEqual(next(r for r in model.summary if r.data.section=="Детали").quantity,1)
        summary=next(r for r in model.summary if r.data.section=="Детали")
        model.change_section(summary.members,"Прочие изделия")
        self.assertEqual(next(r for r in model.summary if r.data.section=="Прочие изделия").quantity,3)
        self.assertEqual(len(model.details),3)
        self.assertEqual(sum(r.quantity for r in model.summary),5)
    def test_separate_exports(self):
        model=BOMModel([Capture((),"Root",1,Occurrence("Детали","TEST","Fixture"))])
        self.assertNotIn("Материал",HEADERS);self.assertNotIn("Исполнение / вариант",HEADERS);self.assertNotIn("Вставок",HEADERS)
        with tempfile.TemporaryDirectory() as td:
            paths=[export(Path(td)/"summary.xlsx",model.summary,[],{}),export_details(Path(td)/"detail.xlsx",model.details,[],{})]
            for p in paths:
                with zipfile.ZipFile(p) as z:
                    self.assertIsNone(z.testzip())
                    for n in z.namelist():
                        if n.endswith((".xml",".rels")):ET.fromstring(z.read(n))
            with zipfile.ZipFile(paths[1]) as z:
                ns={"s":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
                root=ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
                self.assertEqual(root.find(".//s:c[@r='G2']/s:v",ns).text,"1")
                self.assertEqual(root.find(".//s:c[@r='B2']/s:is/s:t",ns).text,"Root")
    def test_tree_occurrences_and_outline(self):
        from bom_core import TREE_HEADERS
        from export_xlsx import export_tree
        root=Occurrence("Сборочные единицы","TEST-00","Главная сборка")
        module=Occurrence("Сборочные единицы","TEST-01","Подсборка")
        leaf=Occurrence("Детали","TEST-02","Деталь")
        caps=[Capture((),"Root",1,module,(2,)),Capture((),"Root",1,module,(5,)),
              Capture((2,),"A",2,leaf,(2,3)),Capture((2,),"A",2,leaf,(2,4)),
              Capture((5,),"B",2,leaf,(5,1))]
        m=BOMModel(caps,root)
        self.assertEqual([r.node_id for r in m.tree_rows],[(),(2,),(2,3),(5,),(5,1)])
        self.assertEqual([r.has_children for r in m.tree_rows],[True,True,False,True,False])
        self.assertEqual(sum(r.quantity for r in m.summary),5)
        self.assertNotIn("TEST-00",[r.data.designation for r in m.summary])
        m.change_section(m.tree_rows[2].members,"Прочие изделия")
        self.assertEqual(m.tree_rows[2].data.section,"Прочие изделия")
        self.assertEqual(m.tree_rows[2].data.quantity,2)
        self.assertEqual(m.tree_rows[4].data.section,"Детали")
        with tempfile.TemporaryDirectory() as td:
            path=export_tree(Path(td)/"tree.xlsx",m.tree_rows,[],{})
            with zipfile.ZipFile(path) as z:
                self.assertIsNone(z.testzip())
                for n in z.namelist():
                    if n.endswith((".xml",".rels")):ET.fromstring(z.read(n))
                ns={"s":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
                sh=ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
                self.assertEqual(sh.find("s:sheetPr/s:outlinePr",ns).get("summaryBelow"),"0")
                self.assertEqual([n.get("outlineLevel","0") for n in sh.findall("s:sheetData/s:row",ns)],["0","0","1","2","1","2"])
                self.assertEqual(sh.find(".//s:c[@r='B2']/s:is/s:t",ns).text,"TEST-00")
                self.assertEqual(sh.find(".//s:c[@r='F4']/s:v",ns).text,"2")
                self.assertNotIn("Имя файла",TREE_HEADERS)
    def test_deep_outline(self):
        from export_xlsx import export_tree
        root=Occurrence("Детали","ROOT","Root")
        caps=[Capture((1,)*i,"Parent",i+1,root,(1,)*(i+1)) for i in range(10)]
        m=BOMModel(caps,root)
        self.assertEqual(m.tree_rows[-1].level,10)
        with tempfile.TemporaryDirectory() as td:
            path=export_tree(Path(td)/"deep.xlsx",m.tree_rows,[],{})
            with zipfile.ZipFile(path) as z:
                ns={"s":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
                sh=ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
                last=sh.findall("s:sheetData/s:row",ns)[-1]
                self.assertEqual(last.get("outlineLevel"),"7")
                self.assertEqual(last.find("s:c[@r='A12']/s:v",ns).text,"10")
    def test_quantity_and_type_fallback(self):
        from bom_core import parse_quantity
        self.assertEqual(parse_quantity("3")[0],Decimal(3))
        self.assertEqual(parse_quantity("0,35 м")[:2],(Decimal("0.35"),"м"))
        self.assertEqual(parse_quantity("2,5","кг")[:2],(Decimal("2.5"),"кг"))
        self.assertEqual(classify("",False)[0],"Сборочные единицы")
        self.assertEqual(classify("",True,True)[0],"Стандартные изделия")
        self.assertEqual(classify("Прочие изделия",True,True)[0],"Прочие изделия")
        self.assertEqual(classify("1234",True,True)[0],"Стандартные изделия")
        self.assertEqual(classify('<document><section code="42" name="Стандартные изделия"/></document>')[0],"Стандартные изделия")
        self.assertEqual(classify('<document><data><value>Прочие изделия</value></data></document>')[0],"Прочие изделия")
        with self.assertRaises(ValueError):parse_quantity("unknown")
    def test_quantity_multiplier_and_revealed(self):
        root=Occurrence("Сборочные единицы","ROOT","Root",kind="Главная сборка")
        parent=Occurrence("Сборочные единицы","M","Module",quantity=Decimal(2),kind="Сборочная единица")
        revealed=Occurrence("Сборочные единицы","R","Revealed",quantity=Decimal(3),kind="Подсборка (составными частями)")
        detail=Occurrence("Детали","D","Detail",quantity=Decimal(2),kind="Деталь")
        model=BOMModel([Capture((),"Root",1,parent,(1,)),
                        Capture((1,),"Module",2,revealed,(1,1),False),
                        Capture((1,1),"Revealed",3,detail,(1,1,1)),
                        Capture((1,1),"Revealed",3,detail,(1,1,2))],root)
        self.assertEqual(model.tree_rows[-1].data.quantity,4)
        self.assertEqual(len(model.tree_rows),4)
        self.assertEqual(next(r.quantity for r in model.summary if r.data.designation=="D"),24)
        self.assertNotIn("R",[r.data.designation for r in model.summary])
        self.assertEqual(model.tree_rows[-1].members,(2,3))
    def test_group_same_name_without_designation_conservative(self):
        def o(source,token):
            return Occurrence("Детали","","Equal name",source=source,token=token)
        caps=[Capture((),"Root",1,o("same.m3d","one"),(1,)),
              Capture((),"Root",1,o("same.m3d","two"),(2,)),
              Capture((),"Root",1,o("other.m3d","three"),(3,))]
        m=BOMModel(caps)
        self.assertEqual(sorted(r.data.quantity for r in m.tree_rows[1:]),[1,2])
    def test_clean_headers_color_and_filename(self):
        from app import default_filename
        from export_xlsx import export_tree
        from bom_core import TREE_HEADERS
        from palette import normalize,save_palette,load_palette
        from datetime import datetime
        root=Occurrence("Сборочные единицы","TEST/01","Assembly: generic",kind="Главная сборка")
        leaf=Occurrence("Детали","X","Component",kind="Деталь",warning="internal diagnostic")
        m=BOMModel([Capture((),"Root",1,leaf,(1,))],root)
        self.assertEqual(TREE_HEADERS[0],"Уровень")
        for h in ("Контроль","Тип объекта"):
            self.assertNotIn(h,TREE_HEADERS);self.assertNotIn(h,HEADERS)
        name=default_filename("details",root,datetime(2026,12,30,12,7,11))
        self.assertEqual(name,"Состав по сборкам - TEST_01 Assembly_ generic - 2026-12-30_12-07-11.xlsx")
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/"palette.json"
            colors=normalize({"Детали":"#FF0000"})
            save_palette(colors,p)
            self.assertEqual(load_palette(p),colors)
            self.assertNotEqual(colors["Детали"],"#FF0000")
            f=export_tree(Path(tmp)/"tree.xlsx",m.tree_rows,["internal diagnostic"],{},colors)
            with zipfile.ZipFile(f) as z:
                ns={"s":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
                wb=ET.fromstring(z.read("xl/workbook.xml"))
                self.assertEqual(len(wb.findall("s:sheets/s:sheet",ns)),1)
                sh=ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
                self.assertEqual(sh.find(".//s:c[@r='A1']/s:is/s:t",ns).text,"Уровень")
                self.assertEqual(sh.find(".//s:c[@r='A3']/s:v",ns).text,"1")
                self.assertNotIn(b"internal diagnostic",z.read("xl/worksheets/sheet1.xml"))
                styles=ET.fromstring(z.read("xl/styles.xml"))
                cell=sh.find(".//s:c[@r='B3']",ns)
                xf=styles.find("s:cellXfs",ns)[int(cell.get("s"))]
                fill=styles.find("s:fills",ns)[int(xf.get("fillId"))]
                self.assertEqual(fill.find("s:patternFill/s:fgColor",ns).get("rgb"),"FF"+colors["Детали"][1:])
    def test_numbered_section(self):
        from types import SimpleNamespace
        from bom_kompas import Reader
        class Sections:
            Count=2
            def Item(self,index):return [SimpleNamespace(Number=42,Name="Детали"),SimpleNamespace(Number=99,Name="Стандартные изделия")][index]
        r=Reader.__new__(Reader);r.style_cache={}
        doc=SimpleNamespace(PathName="test",SpecificationDescriptions=SimpleNamespace(Active=SimpleNamespace(SpecificationStyle=SimpleNamespace(Sections=Sections()))))
        raw=section_value('<document><section number="42"/></document>')
        self.assertEqual(raw,"42")
        self.assertEqual(r.resolve_code(raw,doc),"Детали")
        self.assertEqual(r.resolve_code("99",doc),"Стандартные изделия")
        self.assertEqual(r.resolve_code("999",doc),"999")
    def test_opt_in_palette_and_optional_columns(self):
        from bom_core import TREE_HEADERS,visible_headers
        from palette import normalize,save_palette,load_palette
        from export_xlsx import export_tree
        root=Occurrence("Сборочные единицы","ROOT","Test root",kind="Главная сборка")
        leaf=Occurrence("Детали","ITEM","Test",warning="Fixture warning",kind="Деталь")
        model=BOMModel([Capture((),"Root",1,leaf,(1,))],root)
        self.assertTrue(all(x is None for x in normalize().values()))
        with tempfile.TemporaryDirectory() as td:
            p=Path(td)/"palette.json"
            self.assertTrue(all(x is None for x in load_palette(p).values()))
            save_palette({"Детали":"#F1DFCB"},p);self.assertIsNotNone(load_palette(p)["Детали"])
            self.assertIsNone(load_palette(p)["Сборочные единицы"])
            save_palette(normalize(),p)
            self.assertTrue(all(x is None for x in load_palette(p).values()))
            ns={"s":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
            for control,kind in ((False,False),(True,False),(False,True),(True,True)):
                for mode,writer,rows,base in (("tree",export_tree,model.tree_rows,TREE_HEADERS),("summary",export,model.summary,HEADERS)):
                    f=writer(Path(td)/f"{mode}_{control}_{kind}.xlsx",rows,[],{},None,control,kind)
                    with zipfile.ZipFile(f) as z:
                        self.assertIsNone(z.testzip())
                        sh=ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
                        hdr=[c.find("s:is/s:t",ns).text for c in sh.find("s:sheetData/s:row",ns)]
                        self.assertEqual(hdr,visible_headers(base,control,kind))
                        values=[c.find("s:is/s:t",ns).text for c in sh.findall(".//s:sheetData/s:row/s:c",ns) if c.find("s:is/s:t",ns) is not None]
                        self.assertEqual("Fixture warning" in values,control)
                        self.assertEqual("Деталь" in values,kind)
                        styles=ET.fromstring(z.read("xl/styles.xml"))
                        cell=sh.find(".//s:c[@r='B2']",ns)
                        xf=styles.find("s:cellXfs",ns)[int(cell.get("s"))]
                        self.assertEqual(xf.get("fillId"),"0")
    def test_invalid_quantity(self):
        with self.assertRaises(ValueError):Aggregator().add(Occurrence("Детали","","x",quantity=Decimal(0)))

if __name__=="__main__":unittest.main()
