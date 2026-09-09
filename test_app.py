"""Проверки приложения. Все тестовые книги и изображения создаются в памяти."""
import importlib.util
import sys
import unittest
from io import BytesIO
from pathlib import Path
from unittest.mock import patch
from xml.etree import ElementTree as ET
from zipfile import ZipFile, ZIP_DEFLATED

from PIL import Image
from openpyxl import load_workbook
from streamlit.testing.v1 import AppTest

APP_PATH = Path(__file__).resolve().parents[1] / "app.py"
spec = importlib.util.spec_from_file_location("tested_app", APP_PATH)
app = importlib.util.module_from_spec(spec)
sys.modules[spec.name] = app
spec.loader.exec_module(app)


def png(number=0):
    buffer = BytesIO()
    Image.new("RGB", (376, 122), (number % 256, 30, 60)).save(buffer, format="PNG")
    return buffer.getvalue()


def picture_zip(numbers):
    buffer = BytesIO()
    with ZipFile(buffer, "w", ZIP_DEFLATED) as archive:
        archive.writestr("__MACOSX/._hidden.png", b"ignored")
        archive.writestr("notes.txt", b"ignored")
        for number in numbers:
            # Как у пользователя: PNG внутри файла с расширением .jpg.
            archive.writestr(f"barcode_{number}.jpg", png(number))
    return buffer.getvalue()


def repack(data, edits):
    buffer = BytesIO()
    with ZipFile(BytesIO(data)) as source, ZipFile(buffer, "w", ZIP_DEFLATED) as output:
        for name in source.namelist():
            output.writestr(name, edits.get(name, source.read(name)))
    return buffer.getvalue()


def template():
    s, r, p, ct = (app.NS[k] for k in ("s", "r", "p", "ct"))
    markers = {1: 1, 14: 1, 16: 2, 29: 2, 31: 3, 44: 3, 46: 4, 59: 4}
    rows = []
    for row in range(1, 60):
        value = f'<c r="A{row}" t="n"><v>{markers[row]}</v></c>' if row in markers else ""
        if row == 2:
            value += '<c r="F2"><f>SUM(1,2)</f><v>3</v></c>'
        rows.append(f'<row r="{row}" ht="42" customHeight="1">{value}</row>')
    parts = {
        "[Content_Types].xml": f'<Types xmlns="{ct}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="{app.MIME_XLSX}.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>',
        "_rels/.rels": f'<Relationships xmlns="{p}"><Relationship Id="rId1" Type="{r}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        "xl/workbook.xml": f'<workbook xmlns="{s}" xmlns:r="{r}"><sheets><sheet name="Лист" sheetId="1" r:id="rId1"/></sheets></workbook>',
        "xl/_rels/workbook.xml.rels": f'<Relationships xmlns="{p}"><Relationship Id="rId1" Type="{r}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{r}/styles" Target="styles.xml"/></Relationships>',
        "xl/styles.xml": f'<styleSheet xmlns="{s}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf fontId="0" fillId="0" borderId="0" numFmtId="0"/></cellStyleXfs><cellXfs count="1"><xf fontId="0" fillId="0" borderId="0" numFmtId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>',
        "xl/worksheets/sheet1.xml": f'<worksheet xmlns="{s}" xmlns:r="{r}"><dimension ref="A1:F59"/><sheetFormatPr defaultRowHeight="15"/><cols><col min="1" max="1" width="9.109375"/><col min="2" max="5" width="29.6640625" customWidth="1"/></cols><sheetData>{"".join(rows)}</sheetData><pageSetup scale="98"/></worksheet>',
    }
    buffer = BytesIO()
    with ZipFile(buffer, "w", ZIP_DEFLATED) as archive:
        for name, value in parts.items():
            archive.writestr(name, value.encode())
    return buffer.getvalue()


class CoreTests(unittest.TestCase):
    def setUp(self):
        self.template = template()

    def run_app(self, **kwargs):
        return app.process(self.template, "Лист", **kwargs)

    def edit_sheet(self, before, after):
        with ZipFile(BytesIO(self.template)) as z:
            raw = z.read("xl/worksheets/sheet1.xml")
        self.template = repack(self.template, {"xl/worksheets/sheet1.xml": raw.replace(before, after)})

    def test_marker_pairs_and_ranges(self):
        _, blocks, _ = app.Template(self.template).inspect("Лист")
        self.assertEqual([(b.marker, b.address) for b in blocks], [(1, "B2:E13"), (2, "B17:E28"), (3, "B32:E43"), (4, "B47:E58")])

    def test_both_sources_geometry_and_byte_preservation_without_disk(self):
        zipped = picture_zip(range(1, 49))
        discount = png(250)
        progress = []
        # Запрещены даже скрытые временные файлы openpyxl.
        with patch("builtins.open", side_effect=AssertionError("Disk IO forbidden")), patch("io.open", side_effect=AssertionError("Disk IO forbidden")):
            result, stats, mapping, notices = self.run_app(barcode_zip=zipped, discount_data=discount,
                selected_headers=[1, 16], progress=lambda value, _text: progress.append(value))
        self.assertEqual(len(mapping), 96)
        self.assertFalse(notices)
        self.assertEqual(progress, sorted(progress))
        self.assertEqual(progress[-1], 1)
        self.assertTrue(all(s["Осталось картинок"] == 0 for s in stats))
        with ZipFile(BytesIO(self.template)) as source, ZipFile(BytesIO(result)) as output:
            self.assertIsNone(output.testzip())
            for name in source.namelist():
                if name not in {"xl/worksheets/sheet1.xml", "[Content_Types].xml"}:
                    self.assertEqual(source.read(name), output.read(name), name)
            raw = output.read("xl/worksheets/sheet1.xml")
            import re
            without_drawing = re.sub(rb'<drawing xmlns="[^"]+" xmlns:r="[^"]+" r:id="[^"]+"/>', b"", raw)
            self.assertEqual(source.read("xl/worksheets/sheet1.xml"), without_drawing)
            anchors = ET.fromstring(output.read("xl/drawings/drawing1.xml"))
            self.assertEqual(len(anchors), 96)
            discount_ext = []
            for anchor in anchors:
                origin = anchor.find("d:from", app.NS)
                row, col = int(origin.find("d:row", app.NS).text), int(origin.find("d:col", app.NS).text)
                self.assertIn(col, [1, 2, 3, 4])
                extent = anchor.find("d:ext", app.NS)
                cx, cy = int(extent.get("cx")), int(extent.get("cy"))
                x, y = int(origin.find("d:colOff", app.NS).text), int(origin.find("d:rowOff", app.NS).text)
                self.assertLessEqual(abs(2*x+cx-163*12700), 1)
                self.assertLessEqual(abs(2*y+cy-42*12700), 1)
                if row >= 16:
                    self.assertEqual((cx, cy), (1800000, 360000))
                else:
                    discount_ext.append((cx, cy))
            self.assertEqual(set(discount_ext), {(2057400, 514349)})
            embedded = [output.read(n) for n in output.namelist() if n.startswith("xl/media/")]
            self.assertIn(discount, embedded)
            self.assertIn(png(48), embedded)
            self.assertEqual(len(embedded), 49)
        book = load_workbook(BytesIO(result))
        self.assertEqual(len(book["Лист"]._images), 96)
        self.assertEqual(book["Лист"]["F2"].value, "=SUM(1,2)")
        book.close()

    def test_natural_order_and_partial_block(self):
        _, stats, mapping, _ = self.run_app(barcode_zip=picture_zip([1, 10, 2]), selected_headers=[16])
        self.assertEqual([(m["Картинка"], m["Ячейка"]) for m in mapping], [("barcode_1.jpg", "B17"), ("barcode_2.jpg", "C17"), ("barcode_10.jpg", "D17")])
        self.assertEqual(stats[0]["Пустых мест"], 45)

    def test_zip_order_and_excess(self):
        _, stats, mapping, _ = self.run_app(barcode_zip=picture_zip([50, 49] + list(range(1, 49))), selected_headers=[16], natural=False)
        self.assertEqual(mapping[0]["Картинка"], "barcode_50.jpg")
        self.assertEqual(stats[0]["Вставлено"], 48)
        self.assertEqual(stats[0]["Осталось картинок"], 2)

    def test_discount_zip_uses_only_odd_blocks(self):
        _, stats, mapping, _ = self.run_app(discount_data=picture_zip(range(1, 51)), discount_repeat=False)
        self.assertEqual(mapping[47]["Ячейка"], "E13")
        self.assertEqual(mapping[48]["Ячейка"], "B32")
        self.assertEqual(mapping[-1]["Ячейка"], "C32")
        self.assertEqual(stats[0]["Вставлено"], 50)

    def test_filled_template_is_rejected_not_cleared(self):
        self.edit_sheet(b"</worksheet>", b'<drawing r:id="rId9"/></worksheet>')
        with self.assertRaisesRegex(app.InputError, "чистый шаблон"):
            self.run_app(barcode_zip=picture_zip([1]))

    def test_merged_cell_rejected(self):
        self.edit_sheet(b"<pageSetup", b'<mergeCells count="1"><mergeCell ref="B17:C17"/></mergeCells><pageSetup')
        with self.assertRaisesRegex(app.InputError, "объединённая"):
            self.run_app(barcode_zip=picture_zip([1]))

    def test_small_cell_rejected_no_resize(self):
        self.edit_sheet(b'<row r="17" ht="42"', b'<row r="17" ht="15"')
        with self.assertRaisesRegex(app.InputError, "не помещается"):
            self.run_app(barcode_zip=picture_zip([1]))

    def test_hidden_cell_rejected(self):
        self.edit_sheet(b'<row r="17"', b'<row r="17" hidden="1"')
        with self.assertRaisesRegex(app.InputError, "скрыта"):
            self.run_app(barcode_zip=picture_zip([1]))

    def test_formula_marker_rejected(self):
        self.edit_sheet(b'<c r="A16" t="n"><v>2</v></c>', b'<c r="A16"><f>1+1</f><v>2</v></c>')
        with self.assertRaisesRegex(app.InputError, "формула"):
            self.run_app(barcode_zip=picture_zip([1]))

    def test_overlap_rejected(self):
        self.edit_sheet(b'<row r="5" ht="42" customHeight="1"></row>', b'<row r="5" ht="42" customHeight="1"><c r="A5"><v>2</v></c></row>')
        with self.assertRaisesRegex(app.InputError, "внутрь блока"):
            self.run_app(barcode_zip=picture_zip([1]))

    def test_unknown_width_needs_explicit_measurement(self):
        self.edit_sheet(b'width="29.6640625"', b'width="20"')
        with self.assertRaisesRegex(app.InputError, "отличается"):
            self.run_app(barcode_zip=picture_zip([1]))
        result = self.run_app(barcode_zip=picture_zip([1]), manual_cm={2: 5.75})
        self.assertEqual(len(result[2]), 1)

    def test_corrupt_image_and_empty_zip_rejected(self):
        with self.assertRaisesRegex(app.InputError, "прочитать картинку"):
            self.run_app(discount_data=b"not an image")
        with self.assertRaisesRegex(app.InputError, "нет поддерживаемых"):
            self.run_app(barcode_zip=picture_zip([]))

    def test_input_limits_and_dtd(self):
        with patch.object(app, "MAX_UPLOAD", 2):
            with self.assertRaises(app.InputError):
                app.Template(self.template)
        with self.assertRaisesRegex(app.InputError, "DTD"):
            app.xml(b'<!DOCTYPE x [<!ENTITY a "xx">]><x/>')

    def test_discount_original_aspect_optional(self):
        asset = app.read_image(png(), "x.png")
        _, _, cx, cy = app.place("discount", (2070100, 533400), asset, discount_original=True)
        self.assertLessEqual(abs(cx*asset.height-cy*asset.width), max(asset.width, asset.height))

    def test_insert_drawing_before_root_ext_not_nested_ext(self):
        raw = ('<worksheet xmlns="'+app.NS['s']+'"><sheetData><row><extLst/></row></sheetData><extLst/></worksheet>').encode()
        result = app.add_sheet_drawing(raw, "rId1")
        root = app.xml(result)
        self.assertEqual([e.tag.rsplit("}", 1)[-1] for e in root], ["sheetData", "drawing", "extLst"])


class Uploaded(BytesIO):
    def __init__(self, data, name):
        super().__init__(data)
        self.name = name


class BatchTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.codes = picture_zip(range(1, 1001))
        cls.discounts = {rate: (f"discount_{rate}.png", png(rate)) for rate in app.DISCOUNT_ORDER}
        cls.progress = []
        with patch("builtins.open", side_effect=AssertionError("Disk IO forbidden")), patch("io.open", side_effect=AssertionError("Disk IO forbidden")):
            cls.result, cls.stats, cls.mapping, cls.notices = app.process_batch(cls.codes, cls.discounts,
                progress=lambda value, _text: cls.progress.append(value))

    def test_1000_codes_and_250_of_each_discount_in_order(self):
        codes = [m for m in self.mapping if m["Тип"] == "Штрихкод"]
        discounts = [m for m in self.mapping if m["Тип"] == "Скидка"]
        self.assertEqual(len(codes), 1000)
        self.assertEqual(len(discounts), 1000)
        self.assertEqual([m["Картинка"] for m in codes], [f"barcode_{i}.jpg" for i in range(1, 1001)])
        self.assertEqual([m["Порядковый номер"] for m in codes], list(range(1, 1001)))
        self.assertEqual([m["Скидка"] for m in discounts], [f"{r}%" for r in (45, 55, 50, 67) for _ in range(250)])
        self.assertEqual(self.progress, sorted(self.progress))
        self.assertEqual(self.progress[-1], 1)
        self.assertFalse(self.notices)

    def test_group_boundaries_have_38_empty_slots_and_new_page(self):
        for page in range(1, 49):
            actual = [m for m in self.mapping if m["Страница"] == page]
            expected_count = 10 if (page - 1) % 12 in (10, 11) else 48
            self.assertEqual(len(actual), expected_count)
            self.assertEqual(len({m["Скидка"] for m in actual}), 1)
            self.assertEqual(actual[0]["Ячейка"], f"B{(page-1)*15+2}")
            self.assertEqual(actual[-1]["Ячейка"], f"C{(page-1)*15+4}" if expected_count == 10 else f"E{(page-1)*15+13}")
        for index, page in [(251, 14), (501, 26), (751, 38), (1000, 48)]:
            item = next(m for m in self.mapping if m["Тип"] == "Штрихкод" and m["Порядковый номер"] == index)
            self.assertEqual(item["Страница"], page)

    def test_48_print_pages_dimensions_markers_and_original_styles(self):
        with ZipFile(BytesIO(self.result)) as output:
            self.assertIsNone(output.testzip())
            root = app.xml(output.read('xl/worksheets/sheet1.xml'))
            breaks = root.find('s:rowBreaks', app.NS)
            self.assertEqual([int(b.get('id')) for b in breaks], list(range(15, 720, 15)))
            source = app.Template(app.embedded_template())
            original = app.xml(source.parts['xl/worksheets/sheet1.xml'])
            for element in ('cols', 'pageMargins', 'pageSetup', 'printOptions'):
                self.assertEqual(ET.tostring(original.find('s:'+element, app.NS)), ET.tostring(root.find('s:'+element, app.NS)))
            self.assertEqual(output.read('xl/styles.xml'), source.parts['xl/styles.xml'])
            first_rows = original.findall('s:sheetData/s:row', app.NS)[:30]
            for i, row in enumerate(root.findall('s:sheetData/s:row', app.NS)):
                old = first_rows[i % 30]
                self.assertEqual({k:v for k,v in row.attrib.items() if k!='r'}, {k:v for k,v in old.attrib.items() if k!='r'})
                self.assertEqual([c.get('s') for c in row], [c.get('s') for c in old])
            self.assertEqual(len(app.xml(output.read('xl/drawings/drawing1.xml'))), 2000)
            names = app.xml(output.read('xl/workbook.xml')).find('s:definedNames', app.NS)
            self.assertEqual(next(n.text for n in names if n.get('name') == '_xlnm.Print_Area'), "'Лист'!$A$1:$F$720")
        book = load_workbook(BytesIO(self.result), read_only=True)
        try:
            sheet = book['Лист']
            blocks, notices = app.find_blocks(sheet)
            self.assertEqual([b.marker for b in blocks], list(range(1, 49)))
            self.assertFalse(notices)
        finally:
            book.close()

    def test_variable_counts_keep_every_code_and_match_discounts(self):
        for count in (1, 250, 251, 300, 999, 1001):
            with self.subTest(count=count):
                _, stats, mapping, _ = app.process_batch(picture_zip(range(count)), self.discounts)
                self.assertEqual(len(mapping), 2*count)
                self.assertEqual(sum(s['Штрихкодов'] for s in stats), count)
                self.assertEqual(stats[-1]['Штрихкодов'], count % 250 or 250)
                expected_pages = sum(2*((min(250,count-start)+47)//48) for start in range(0,count,250))
                self.assertEqual(max(m['Страница'] for m in mapping), expected_pages)

    def test_four_archives_with_repeated_names_are_kept_in_upload_order(self):
        data = picture_zip(range(1,251))
        archives = [(f'part_{i}.zip',data) for i in (4,2,3,1)]
        _, stats, mapping, _ = app.process_batch(archives, self.discounts)
        codes = [m for m in mapping if m['Тип'] == 'Штрихкод']
        self.assertEqual(len(codes),1000)
        self.assertEqual([m['Архив штрихкода'] for m in codes], [name for name,_ in archives for _ in range(250)])
        self.assertEqual([m['Картинка'] for m in codes], [f'barcode_{i}.jpg' for _ in range(4) for i in range(1,251)])
        self.assertEqual(len(stats),4)

    def test_small_batch_requires_only_selected_discount(self):
        _, stats, mapping, _ = app.process_batch(picture_zip(range(250)), {55:self.discounts[55]}, group_discounts=[55])
        self.assertEqual(len(mapping),500)
        self.assertEqual(stats,[{'Скидка':'55%','Штрихкодов':250,'Картинок скидки':250,'Страницы':'1–12'}])
        with self.assertRaisesRegex(app.InputError,'Выберите скидку'):
            app.process_batch(self.codes,self.discounts,group_discounts=[45])

    def test_empty_archives_are_reported(self):
        with self.assertRaisesRegex(app.InputError,'хотя бы один'):
            app.process_batch([],self.discounts)

    def test_arbitrary_discount_images_and_percentages(self):
        _,stats,mapping,_=app.process_batch(picture_zip(range(300)),
            {'first':('sale_30.png',png(30)), 'second':('gift_any_text.png',png(42))},
            group_discounts=['first','second'])
        self.assertEqual([(s['Скидка'],s['Штрихкодов']) for s in stats], [('sale_30.png',250),('gift_any_text.png',50)])
        self.assertEqual(len(mapping),600)
        _,stats,_,_=app.process_batch(picture_zip(range(1)),{35:('35.png',png(35))},group_discounts=[35])
        self.assertEqual(stats[0]['Скидка'],'35%')

    def test_missing_or_bad_discount_rejected(self):
        with self.assertRaisesRegex(app.InputError, "нужных скидок"):
            app.process_batch(self.codes, {45: self.discounts[45]})
        bad = dict(self.discounts)
        bad[55] = ('bad.png', b'invalid')
        with self.assertRaisesRegex(app.InputError, "прочитать картинку"):
            app.process_batch(self.codes, bad)


class UITests(unittest.TestCase):
    def test_embedded_template_is_clean_and_complete(self):
        data = app.embedded_template()
        self.assertEqual(len(data), 160139)
        workbook = app.Template(data)
        _, blocks, notices = workbook.inspect("Лист")
        self.assertEqual([b.marker for b in blocks], list(range(1, 12)))
        self.assertEqual(notices, [])

    def test_start_screen_and_disabled_process(self):
        at = AppTest.from_file(str(APP_PATH), default_timeout=20).run()
        self.assertEqual(len(at.exception), 0)
        self.assertTrue(at.button[0].disabled)
        self.assertEqual(len(at.checkbox), 0)

    def test_process_download_and_settings_invalidate_result(self):
        uploads = {
            "barcode_upload": [Uploaded(picture_zip(range(1, 1001)), "codes.zip")],
            **{f"discount_group_{i}": Uploaded(png(rate), f"discount_{rate}.png") for i,rate in enumerate(app.DISCOUNT_ORDER)},
        }
        with patch("streamlit.file_uploader", side_effect=lambda *a, **kw: uploads.get(kw["key"])):
            at = AppTest.from_file(str(APP_PATH), default_timeout=20).run()
            self.assertEqual(len(at.exception), 0)
            self.assertFalse(at.button[0].disabled)
            at.button[0].click().run()
            self.assertEqual(len(at.exception), 0)
            self.assertEqual(len(at.success), 1)
            self.assertEqual(at.session_state["result"][0], "Макет_1000_штрихкодов_и_скидки_v2.xlsx")
            self.assertTrue(at.session_state["result"][1][0].startswith(b"PK"))
            at.selectbox(key="file_order").select("В порядке записи в ZIP").run()
            self.assertEqual(len(at.exception), 0)
            self.assertNotIn("result", at.session_state)

    def test_250_codes_with_one_discount_can_be_processed(self):
        uploads = {"barcode_upload": [Uploaded(picture_zip(range(250)), "codes.zip")],
                   "discount_group_0": Uploaded(png(30), "30.png")}
        with patch("streamlit.file_uploader", side_effect=lambda *a, **kw: uploads.get(kw["key"])):
            at = AppTest.from_file(str(APP_PATH), default_timeout=20).run()
            at.button[0].click().run()
            self.assertEqual(len(at.exception), 0)
            self.assertEqual(len(at.error),0)
            self.assertIn("250 штрихкодов, 250 скидок, 12 страниц", at.success[0].value)
            self.assertEqual(at.session_state['result'][0],'Макет_250_штрихкодов_и_скидки_v2.xlsx')
            uploads.pop('discount_group_0')
            at.selectbox(key='file_order').select('В порядке записи в ZIP').run()
            self.assertNotIn('result',at.session_state)
            self.assertTrue(at.button[0].disabled)

    def test_four_uploaded_archives_enable_full_batch(self):
        uploads = {"barcode_upload": [Uploaded(picture_zip(range(250)), f"part_{i}.zip") for i in range(4)],
                   **{f"discount_group_{i}": Uploaded(png(r), f"{r}.png") for i,r in enumerate(app.DISCOUNT_ORDER)}}
        with patch("streamlit.file_uploader", side_effect=lambda *a, **kw: uploads.get(kw['key'])):
            at = AppTest.from_file(str(APP_PATH),default_timeout=20).run()
            self.assertEqual(len(at.exception),0)
            self.assertFalse(at.button[0].disabled)
            self.assertIn('Найдено штрихкодов: 1000',at.info[0].value)


if __name__ == "__main__":
    unittest.main(verbosity=2)
