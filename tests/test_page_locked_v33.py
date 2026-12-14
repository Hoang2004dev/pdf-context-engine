import json, tempfile, unittest
from pathlib import Path
from threading import Barrier
from unittest.mock import patch
import pymupdf
from cli_engine import Runner, DEFAULT, RunError
from page_locked import STATS_NAME, digest, extract_valid, table, verify_excel, merge_folder, merge_verified, output_files
from scripts.local_ocr import Line, PageText
from openpyxl import load_workbook

def row(p, status='read'):
    return dict(page=p,status=status,number='',date='',summary=f'Trang {p}' if status=='read' else '',author='',folio='',codes='')


def workbook_rows(path):
    workbook = load_workbook(path, read_only=True)
    try:
        return list(workbook.active.iter_rows(min_row=5, max_col=8, values_only=True))
    finally:
        workbook.close()

class PageLock(unittest.TestCase):
    def test_crops_verify_only_candidate_names_and_keep_source_ids(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / 'input'
            source.mkdir()
            pdf = source / 'crops.pdf'
            with pymupdf.open() as doc:
                for p in range(1, 6):
                    page = doc.new_page(width=250, height=350)
                    if p != 5:
                        page.insert_text((40, 40), f'Summary {p}')
                doc.save(pdf)

            runs = []
            output = root / 'output'
            runner = Runner({**DEFAULT, 'source': 'crops', 'provider': 'codex',
                             'route': 'van-ban-di', 'input_root': str(source),
                             'output_root': str(output), 'merge': False}, base=root/'state')

            def fake(tag, images, prompt, schema, validator):
                runs.append(tag)
                if 'ảnh ghép' in tag:
                    self.assertEqual(len(images), 2)
                    self.assertNotIn('Thân bài:', prompt)
                    items = [{**row(p), 'folio': f'0{p}', 'followup': followup}
                             for p, followup in [(4, 'full'), (3, 'names'), (2, 'names'), (1, 'none')]]
                elif 'Vision bổ sung tên' in tag:
                    self.assertEqual(len(images), 2)
                    self.assertIn('"2":"Trang 2"', prompt)
                    self.assertIn('Thiếu tiêu đề:', prompt)
                    self.assertNotIn('Nguyen from OCR', prompt)
                    return validator({'rows': [{**row(4), 'summary': 'Đọc lại toàn trang'}],
                                      'names': [{'page': 2, 'addition': 'đối với Nguyễn Văn A',
                                                 'needs_full': False}]})
                else:
                    self.fail(tag)
                return validator({'rows': items})

            with patch('page_locked.CachedOCR') as engine, patch.object(runner, 'retry', side_effect=fake):
                engine.return_value.read_pages.return_value = iter([
                    (2, PageText((Line('họ tên Nguyen from OCR', .99, .2, .5),))),
                    (3, PageText((Line('nội dung báo cáo chung', .99, .2, .5),))),
                ])
                runner.process(pdf)
                engine.return_value.read_pages.assert_called_once_with(pdf, [2, 3], runner.stop)

            self.assertEqual(len(runs), 2)
            files = output_files(output, 'crops')
            rows = workbook_rows(files.excel)
            self.assertEqual([r[0] for r in rows], [1, 2, 3, 4, 5])
            self.assertEqual([r[3] for r in rows], [
                'Trang 1', 'Trang 2 đối với Nguyễn Văn A', 'Trang 3', 'Đọc lại toàn trang', None])
            self.assertEqual(rows[1][5], '02')
            self.assertEqual(json.loads(files.marker.read_text(encoding='utf-8'))['source_mode'], 'crops')

    def test_crops_carry_budget_remainder_across_render_windows(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / 'input'
            source.mkdir()
            pdf = source / 'crops.pdf'
            with pymupdf.open() as doc:
                for _ in range(6):
                    doc.new_page()
                doc.save(pdf)

            def sheets(pdf, ids, folder, dpi, quality, profile, stop, *, body_spans):
                for p in ids:
                    path = root / f'{p}.jpg'
                    path.write_bytes(b' ' * 10)
                    yield ([p], path), set(), set()

            batches = []

            def reply(tag, images, prompt, schema, validator):
                ids = [int(path.stem) for path in images]
                batches.append(ids)
                return validator({'rows': [{**row(p), 'followup': 'none'} for p in ids]})

            runner = Runner({**DEFAULT, 'source': 'crops', 'provider': 'codex', 'batch_pages': 4,
                             'route': 'van-ban-di', 'input_root': str(source),
                             'output_root': str(root/'output'), 'merge': False}, base=root/'state')
            with patch('page_locked.regions.render_sheets', side_effect=sheets), \
                    patch('page_locked.CODEX_IMAGE_BUDGET', 30), patch.object(runner, 'retry', side_effect=reply):
                runner.process(pdf)
            self.assertEqual(batches, [[1, 2, 3], [4, 5, 6]])

    def test_ocr_sends_text_only_and_preserves_unreadable_and_blank_pages(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / 'input'
            source.mkdir()
            pdf = source / 'ocr.pdf'
            with pymupdf.open() as doc:
                for _ in range(3):
                    doc.new_page()
                doc.save(pdf)
            out = root / 'output'
            runner = Runner({**DEFAULT, 'source': 'ocr', 'provider': 'codex',
                             'input_root': str(source), 'output_root': str(out),
                             'route': 'van-ban-di', 'merge': False}, base=root/'state')
            observations = {
                1: PageText((Line('Báo cáo tình hình quý I', .99, .2, .12),)),
                2: PageText((), blank=True),
                3: PageText(()),
            }

            def read_pages(pdf, ids, stop):
                return ((page, observations[page]) for page in ids)

            def fake(tag, images, prompt, schema, validator):
                self.assertEqual(images, [])
                self.assertIn('Báo cáo tình hình quý I', prompt)
                return validator({'rows': [{**row(1), 'summary': 'Báo cáo tình hình quý I',
                                            'number': '123/BC-UBND'}]})

            with patch('page_locked.CachedOCR') as ocr, patch.object(runner, 'retry', side_effect=fake) as request:
                ocr.return_value.read_pages.side_effect = read_pages
                runner.process(pdf)
                request.assert_called_once()
            files = output_files(out, 'ocr')
            rows = workbook_rows(files.excel)
            self.assertEqual([cells[3] for cells in rows],
                             ['Báo cáo tình hình quý I', None, '[không rõ]'])
            self.assertEqual(rows[0][1], '[không rõ]')
            self.assertEqual(json.loads(files.marker.read_text(encoding='utf-8'))['source_mode'], 'ocr')

    def test_duplicates_and_order(self):
        self.assertEqual(set(extract_valid({'rows':[row(4),row(2),row(2),row(1),row(99)]},{1,2,3,4},route='tu-phap')),{1,4})
    def test_blank_and_missing_slots(self):
        rows=table({1:row(1),3:row(3,'blank')},3,'van-ban-di')
        self.assertEqual([r[0] for r in rows],['1','2','3']); self.assertEqual(rows[1][3],'[không rõ]'); self.assertEqual(rows[2][3],'')

    def test_codex_limits_concurrent_pages_across_calls(self):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp)
            inp=root/'input'
            inp.mkdir()
            pdf=inp/'a.pdf'
            with pymupdf.open() as doc:
                for _ in range(24):
                    doc.new_page(width=200,height=200)
                doc.save(pdf)
            dispatches=[]
            def emit(kind,message):
                if kind=='log' and 'trang đang xử lý' in message:
                    dispatches.append(int(message.rsplit(' | ',1)[1].split('/')[0]))

            config={**DEFAULT,'input_root':str(inp),'output_root':str(root/'out'),
                    'provider':'codex','route':'van-ban-di','workers':6,'batch_pages':4,'merge':False}
            r=Runner(config,emit=emit,base=root/'state')
            first_twenty=Barrier(5,timeout=10)
            def fake(tag,images,prompt,schema,validator):
                ids=[int(path.name.split('_')[2]) for path in images]
                if ids[0]<=20:
                    first_twenty.wait()
                return validator({'rows':[row(p) for p in reversed(ids)]})

            with patch.object(r,'retry',side_effect=fake) as retry:
                r.process(pdf)
            self.assertEqual(retry.call_count,6)
            self.assertEqual(dispatches[:5],[4,8,12,16,20])
            self.assertEqual(max(dispatches),20)
            verify_excel(output_files(root/'out','a').excel,
                         table({p:row(p) for p in range(1,25)},24,'van-ban-di'))

    def test_pipeline(self):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp); inp=root/'input'; inp.mkdir(); pdf=inp/'a.pdf'; doc=pymupdf.open()
            for _ in range(5): doc.new_page(width=200,height=200)
            doc.save(pdf); doc.close()
            r=Runner({**DEFAULT,'input_root':str(inp),'output_root':str(root/'out'),'route':'van-ban-di','batch_pages':5,'merge':False},base=root/'state')
            calls=[]
            def fake(tag,images,prompt,schema,validator):
                ids=[int(p.name.split('_')[2]) for p in images]; calls.append(ids)
                data=[row(i) for i in reversed(ids) if i!=3 or len(ids)==1]
                return validator({'rows':data})
            with patch.object(r,'retry',side_effect=fake),patch.object(r,'recover',side_effect=fake):
                target=r.process(pdf); self.assertEqual(calls,[[1,2,3,4,5],[3]])
                self.assertEqual(r.process(pdf),target); self.assertEqual(len(calls),2)
            batch=root/'out'
            files=output_files(batch,'a')
            self.assertEqual(target,batch/'excel'/'a.xlsx')
            self.assertTrue((batch/'json'/'a.page-lock.json').is_file())
            self.assertEqual(files.excel,batch/'excel'/'a.xlsx')
            verify_excel(files.excel,table({i:row(i) for i in range(1,6)},5,'van-ban-di'))
            # The nested publication takes priority over a duplicate old marker.
            output_files(batch,'a',flat=True).marker.write_text('{}',encoding='utf-8')
            self.assertEqual(merge_verified(batch)[str(batch)][0],1)
            self.assertTrue((batch/'Tong.xlsx').is_file())
            wb=load_workbook(files.excel); wb.active['A6']=9; wb.save(files.excel); wb.close()
            with self.assertRaises(ValueError): merge_folder(batch)

    def test_direct_excel_leaves_column_g_empty_for_both_routes(self):
        for route in ('tu-phap','van-ban-di'):
            with self.subTest(route=route), tempfile.TemporaryDirectory() as tmp:
                root=Path(tmp); inp=root/'input'; inp.mkdir(); pdf=inp/'a.pdf'; out=root/'out'
                with pymupdf.open() as doc:
                    for _ in range(5):
                        doc.new_page(width=200,height=200)
                    doc.save(pdf)
                r=Runner({**DEFAULT,'input_root':str(inp),'output_root':str(out),'route':route,'merge':False},base=root/'state')
                codes='1,2' if route=='tu-phap' else ''
                data=[
                    {**row(1,'unreadable'),'date':'[không rõ]'},
                    {**row(2),'date':'12/08/2025'},
                    {**row(3),'codes':codes},
                    row(4,'blank'),
                    row(5),
                ]

                def fake(tag,images,prompt,schema,validator):
                    fields=schema['properties']['rows']['items']['required']
                    self.assertTrue({'notes','document_type','review_level'}.isdisjoint(fields))
                    self.assertNotIn('notes',r.vision_prompt(prompt))
                    return validator({'rows':data[::-1]})

                with patch.object(r,'retry',side_effect=fake) as retry:
                    excel=r.process(pdf)
                    self.assertEqual(r.process(pdf),excel)
                    retry.assert_called_once()
                files=output_files(out,'a')
                meta=json.loads(files.marker.read_text(encoding='utf-8'))
                self.assertTrue({'review_pages','tsv_sha256'}.isdisjoint(meta))
                self.assertEqual({p for p in out.rglob('*') if p.is_file()}, {files.excel,files.marker})
                self.assertEqual(merge_folder(out)[0],1)
                for path in (files.excel,out/'Tong.xlsx'):
                    rows=workbook_rows(path)
                    self.assertEqual([cells[6] for cells in rows],[None]*5)
                    self.assertEqual(rows[0][2],'[không rõ]')
                    self.assertEqual(rows[1][2],'12/08/2025')
                    self.assertEqual(rows[2][7],codes or None)

    def test_skip_legacy_excel_after_prompt_change(self):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp); inp=root/'input'; inp.mkdir(); pdf=inp/'a.pdf'
            with pymupdf.open() as doc:
                doc.new_page(); doc.save(pdf)
            config={**DEFAULT,'provider':'codex','input_root':str(inp),'output_root':str(root/'out'),'merge':False}
            r=Runner(config,base=root/'state')
            with patch.object(r,'retry',side_effect=['tu-phap',{1:row(1)}]):
                r.process(pdf)

            batch=root/'out'
            legacy=output_files(batch,'a',flat=True)
            for source,dest in zip(output_files(batch,'a'),legacy):
                source.rename(dest)
            excel,marker=legacy
            wb=load_workbook(excel)
            wb.active['F5']=None
            wb.active['G5']='ảnh mờ'
            wb.save(excel)
            wb.close()
            meta=json.loads(marker.read_text(encoding='utf-8'))
            for key in ('route','author','excel_folio_ranges'):
                del meta[key]
            meta['xlsx_sha256']=digest(excel)
            meta['version']='page-lock-v1'
            meta['tsv_sha256']='0'*64
            marker.write_text(json.dumps(meta),encoding='utf-8')

            read_text=Path.read_text
            def revised_prompt(path,*args,**kwargs):
                content=read_text(path,*args,**kwargs)
                return content+'\nQuy tắc cập nhật.' if path.name=='tu_phap.txt' else content
            r=Runner(config,base=root/'state')
            with patch.object(Path,'read_text',revised_prompt), patch.object(r,'retry') as retry:
                self.assertEqual(r.process(pdf),excel)
                retry.assert_not_called()
            self.assertEqual(digest(excel),meta['xlsx_sha256'])
            self.assertEqual(merge_folder(excel.parent)[0],1)
            self.assertEqual(workbook_rows(excel)[0][6],'ảnh mờ')
            self.assertIsNone(workbook_rows(batch/'Tong.xlsx')[0][6])

    def test_batch_stats_update_after_each_file(self):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp); inp=root/'input'; batch='group'; (inp/batch).mkdir(parents=True)
            first=inp/batch/'1-10.pdf'; second=inp/batch/'1-2.pdf'
            for pdf,page_count in ((first,2),(second,1)):
                with pymupdf.open() as doc:
                    for _ in range(page_count): doc.new_page()
                    doc.save(pdf)
            out=root/'out'; report=out/batch/STATS_NAME
            r=Runner({**DEFAULT,'input_root':str(inp),'output_root':str(out),'route':'van-ban-di','merge':False},base=root/'state')
            responses=[{1:row(1),2:row(2)},{1:row(1)}]
            with patch('cli_engine.executable'), patch.object(r,'retry',side_effect=responses) as retry:
                r.run([first])
                self.assertEqual(report.read_text(encoding='utf-8'),'1-10: 2\n1 file, 2 dòng\n')
                output_files(out/batch,'1-9').excel.write_text('bản dở dang',encoding='utf-8')
                r.run([second])
                expected='1-2: 1\n1-10: 2\n2 file, 3 dòng\n'
                self.assertEqual(report.read_text(encoding='utf-8'),expected)
                report.unlink()
                r.run([first])
                self.assertEqual(report.read_text(encoding='utf-8'),expected)
                self.assertEqual(retry.call_count,2)

    def test_merge_uses_mirrored_source_after_moving_from_windows(self):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp); inp=root/'input'; out=root/'out'; group='hồ sơ'
            pdf=inp/group/'01.PDF'; pdf.parent.mkdir(parents=True)
            with pymupdf.open() as doc:
                doc.new_page(); doc.save(pdf)
            r=Runner({**DEFAULT,'input_root':str(inp),'output_root':str(out),'route':'tu-phap'},base=root/'state')
            with patch.object(r,'retry',return_value={1:row(1)}):
                r.process(pdf)

            files=output_files(out/group,'01')
            meta=json.loads(files.marker.read_text(encoding='utf-8'))
            meta['source_pdf']=r'Z:\old\input\hồ sơ\01.PDF'
            files.marker.write_text(json.dumps(meta),encoding='utf-8')
            with patch('cli_engine.executable'), patch.object(r,'retry') as retry:
                r.run([pdf])
                retry.assert_not_called()
            tong=out/group/'Tong.xlsx'
            self.assertTrue(tong.is_file())
            self.assertEqual(merge_verified(out,input_root=inp)[str(out/group)][0],1)
            self.assertEqual(json.loads(files.marker.read_text(encoding='utf-8')),meta)

            with pymupdf.open(pdf) as doc:
                doc.set_metadata({'title':'PDF thay đổi'}); doc.saveIncr()
            with self.assertRaisesRegex(ValueError,'PDF nguồn đã thay đổi'):
                merge_verified(out,input_root=inp)

    def test_named_subject_is_exported_without_modifying_pdf(self):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp); inp=root/'input'; inp.mkdir(); pdf=inp/'a.pdf'
            with pymupdf.open() as doc:
                page=doc.new_page(width=280,height=400)
                page.set_cropbox(pymupdf.Rect(10,20,270,380))
                page.insert_text((35,65),'Nguyen Van An')
                page.set_rotation(90)
                doc.new_page()
                doc.save(pdf)
            original=digest(pdf); out=root/'out'
            r=Runner({**DEFAULT,'input_root':str(inp),'output_root':str(out),'route':'van-ban-di','merge':False},base=root/'state')
            first={**row(1),'summary':'Quyết định khen thưởng Nguyen Van An'}
            second=row(2,'blank')

            def fake(tag,images,prompt,schema,validator):
                self.assertEqual(set(schema['properties']['rows']['items']['properties']),
                                 set(first)-{'codes'})
                self.assertNotIn('name_boxes',prompt)
                return validator({'rows':[{key: value for key, value in item.items() if key != 'codes'}
                                          for item in (first,second)]})

            with patch.object(r,'retry',side_effect=fake) as retry:
                r.process(pdf)
                self.assertEqual(digest(pdf),original)
                r.process(pdf)
                retry.assert_called_once()
            self.assertEqual(digest(pdf),original)
            self.assertEqual(list(inp.iterdir()),[pdf])
            self.assertFalse((out/'pdf').exists())
            files=output_files(out,'a')
            verify_excel(files.excel,table({1:first,2:second},2,'van-ban-di'))
            meta=json.loads(files.marker.read_text(encoding='utf-8'))
            self.assertEqual(meta['source_sha256'],original)
            self.assertNotIn('source_pdf_sha256',meta)
            checkpoint=r.base/'page_locked_v33'/original/meta['signature']/'000001.json'
            checkpoint_row=json.loads(checkpoint.read_text(encoding='utf-8'))
            self.assertEqual(checkpoint_row,first)
            self.assertEqual(merge_folder(out)[0],1)

            lower_dpi_output = root / 'out_150'
            lower_dpi_runner = Runner({**r.c, 'dpi': 150, 'output_root': str(lower_dpi_output)}, base=r.base)
            with patch.object(lower_dpi_runner, 'retry', side_effect=fake) as retry:
                lower_dpi_runner.process(pdf)
                retry.assert_called_once()
                self.assertTrue(all('_150_' in path.name for path in retry.call_args.args[1]))
            lower_dpi_files = output_files(lower_dpi_output, 'a')
            lower_dpi_meta = json.loads(lower_dpi_files.marker.read_text(encoding='utf-8'))
            self.assertNotEqual(lower_dpi_meta['signature'], meta['signature'])
            verify_excel(files.excel,table({1:first,2:second},2,'van-ban-di'))

    def test_completed_legacy_marker_uses_saved_source_checksum(self):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp); inp=root/'input'; inp.mkdir(); pdf=inp/'a.pdf'; out=root/'out'
            with pymupdf.open() as doc:
                doc.new_page(); doc.save(pdf)
            r=Runner({**DEFAULT,'input_root':str(inp),'output_root':str(out),'route':'tu-phap','merge':False},base=root/'state')
            item={**row(1,'unreadable'),'summary':'[không rõ]'}
            with patch.object(r,'retry',return_value={1:item}):
                target=r.process(pdf)

            marker=output_files(out,'a').marker
            meta=json.loads(marker.read_text(encoding='utf-8'))
            checkpoint=r.base/'page_locked_v33'/meta['source_sha256']/meta['signature']/'000001.json'
            checkpoint.write_text(json.dumps({**item,'notes':'ghi chú cũ','name_regions':[]}),encoding='utf-8')
            with pymupdf.open(pdf) as doc:
                doc.set_metadata({'title':'PDF đã xử lý bằng phiên bản trước'})
                doc.saveIncr()
            current_hash=digest(pdf)
            self.assertNotEqual(current_hash,meta['source_sha256'])
            meta['source_pdf_sha256']=current_hash
            marker.write_text(json.dumps(meta),encoding='utf-8')
            with patch.object(r,'retry') as retry:
                self.assertEqual(r.process(pdf),target)
                retry.assert_not_called()
            self.assertEqual(merge_folder(out)[0],1)
            self.assertEqual(digest(pdf),current_hash)

    def test_partial_retains_position(self):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp); inp=root/'input'; inp.mkdir(); pdf=inp/'b.pdf'; doc=pymupdf.open()
            for _ in range(3): doc.new_page(width=200,height=200)
            doc.save(pdf); doc.close()
            r=Runner({**DEFAULT,'input_root':str(inp),'output_root':str(root/'out'),'route':'van-ban-di','merge':False},base=root/'state')
            first={**row(1),'notes':'Trang có nhiều chữ viết tay.'}
            def fake(tag,images,prompt,schema,validator): return validator({'rows':[first,row(3)]})
            with patch.object(r,'retry',side_effect=fake),patch.object(r,'recover',side_effect=fake):
                with self.assertRaises(RunError): r.process(pdf)
            self.assertFalse((root/'out'/'excel'/'b.xlsx').exists()); partial=next((root/'state'/'partial_v33').rglob('excel/*.xlsx'))
            verify_excel(partial,table({1:first,3:row(3)},3,'van-ban-di'))
            metadata=next(partial.parent.parent.glob('json/*.json'))
            self.assertEqual(json.loads(metadata.read_text(encoding='utf-8'))['missing'],[2])
            self.assertEqual({p for p in (root/'state'/'partial_v33').rglob('*') if p.is_file()}, {partial,metadata})
