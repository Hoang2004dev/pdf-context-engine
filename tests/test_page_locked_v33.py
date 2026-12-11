import json, tempfile, unittest
from pathlib import Path
from threading import Barrier
from unittest.mock import patch
import pymupdf
from cli_engine import Runner, DEFAULT, RunError
from page_locked import STATS_NAME, digest, extract_valid, table, verify_excel, merge_folder, merge_verified, output_files
from openpyxl import load_workbook

def row(p, status='read'):
    return dict(page=p,status=status,number='',date='',summary=f'Trang {p}' if status=='read' else '',author='',folio='',notes='',codes='')

class PageLock(unittest.TestCase):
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
            self.assertEqual(target,batch/'tsv'/'a.tsv')
            self.assertTrue((batch/'json'/'a.page-lock.json').is_file())
            self.assertEqual(files.excel,batch/'excel'/'a.xlsx')
            verify_excel(files.excel,table({i:row(i) for i in range(1,6)},5,'van-ban-di'))
            # The nested publication takes priority over a duplicate old marker.
            output_files(batch,'a',flat=True).marker.write_text('{}',encoding='utf-8')
            self.assertEqual(merge_verified(batch)[str(batch)][0],1)
            self.assertTrue((batch/'Tong.xlsx').is_file())
            wb=load_workbook(files.excel); wb.active['A6']=9; wb.save(files.excel); wb.close()
            with self.assertRaises(ValueError): merge_folder(batch)

    def test_review_notes_in_tsv_and_workbooks_for_both_routes(self):
        for route in ('tu-phap','van-ban-di'):
            with self.subTest(route=route), tempfile.TemporaryDirectory() as tmp:
                root=Path(tmp); inp=root/'input'; inp.mkdir(); pdf=inp/'a.pdf'; out=root/'out'
                with pymupdf.open() as doc:
                    for _ in range(5):
                        doc.new_page(width=200,height=200)
                    doc.save(pdf)
                r=Runner({**DEFAULT,'input_root':str(inp),'output_root':str(out),'route':route,'merge':False},base=root/'state')
                uncertain='C (ngày) dễ nhầm do nét mờ.'
                handwritten='Trang có nhiều chữ viết tay.'
                codes='1,2' if route=='tu-phap' else ''
                data=[
                    {**row(1,'unreadable'),'date':'[không rõ]'},
                    {**row(2),'date':'12/08/2025','notes':uncertain},
                    {**row(3),'notes':handwritten,'codes':codes},
                    row(4,'blank'),
                    row(5),
                ]

                def fake(tag,images,prompt,schema,validator):
                    self.assertIn('notes',schema['properties']['rows']['items']['required'])
                    self.assertIn('notes=G',prompt)
                    self.assertIn('nhiều chữ viết tay',r.vision_prompt(prompt))
                    self.assertNotIn('G Ghi chú ngắn gọn cho người soát',prompt)
                    return validator({'rows':data[::-1]})

                with patch.object(r,'retry',side_effect=fake) as retry:
                    tsv=r.process(pdf)
                    self.assertEqual(r.process(pdf),tsv)
                    retry.assert_called_once()
                expected=['ngày không rõ','ngày mờ','nhiều chữ viết tay','','']
                tsv_rows=[line.split('\t') for line in tsv.read_text(encoding='utf-8').splitlines()[1:]]
                self.assertEqual([cells[6] for cells in tsv_rows],expected)
                self.assertEqual(tsv_rows[0][2],'[không rõ]')
                self.assertEqual(tsv_rows[1][2],'12/08/2025')
                self.assertEqual(tsv_rows[2][7],codes)
                files=output_files(out,'a')
                self.assertEqual(json.loads(files.marker.read_text(encoding='utf-8'))['review_pages'],[1,2,3])
                self.assertEqual(merge_folder(out)[0],1)
                for path in (files.excel,out/'Tong.xlsx'):
                    wb=load_workbook(path,read_only=True)
                    try:
                        self.assertEqual([wb.active[f'G{i}'].value for i in range(5,10)],
                                         [note or None for note in expected])
                    finally:
                        wb.close()

    def test_skip_legacy_excel_after_prompt_change(self):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp); inp=root/'input'; inp.mkdir(); pdf=inp/'a.pdf'
            with pymupdf.open() as doc:
                doc.new_page(); doc.save(pdf)
            config={**DEFAULT,'provider':'codex','input_root':str(inp),'output_root':str(root/'out'),'merge':False}
            r=Runner(config,base=root/'state')
            with patch.object(r,'retry',side_effect=['tu-phap',{1:row(1)}]):
                target=r.process(pdf)

            batch=root/'out'
            legacy=output_files(batch,'a',flat=True)
            for source,dest in zip(output_files(batch,'a'),legacy):
                source.rename(dest)
            target,excel,marker=legacy
            wb=load_workbook(excel); wb.active['F5'].value=None; wb.save(excel); wb.close()
            meta=json.loads(marker.read_text(encoding='utf-8'))
            for key in ('route','author','excel_folio_ranges'):
                del meta[key]
            meta['xlsx_sha256']=digest(excel)
            marker.write_text(json.dumps(meta),encoding='utf-8')

            read_text=Path.read_text
            def revised_prompt(path,*args,**kwargs):
                content=read_text(path,*args,**kwargs)
                return content+'\nQuy tắc cập nhật.' if path.name=='tu_phap.txt' else content
            r=Runner(config,base=root/'state')
            with patch.object(Path,'read_text',revised_prompt), patch.object(r,'retry') as retry:
                self.assertEqual(r.process(pdf),target)
                retry.assert_not_called()
            self.assertEqual(digest(excel),meta['xlsx_sha256'])
            self.assertEqual(merge_folder(target.parent)[0],1)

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
                output_files(out/batch,'1-9').tsv.write_text('bản dở dang',encoding='utf-8')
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
            first={**row(1),'summary':'Quyết định về việc khen thưởng Nguyen Van An'}
            second=row(2,'blank')

            def fake(tag,images,prompt,schema,validator):
                self.assertEqual(set(schema['properties']['rows']['items']['properties']),
                                 set(first)|{'document_type','review_level'})
                self.assertNotIn('name_boxes',prompt)
                return validator({'rows':[first,second]})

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
            self.assertRegex(checkpoint_row.pop('image_sha256'),r'^[0-9a-f]{64}$')
            self.assertEqual(checkpoint_row,first)
            self.assertEqual(merge_folder(out)[0],1)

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
            legacy_row={k:v for k,v in item.items() if k!='notes'}
            checkpoint.write_text(json.dumps({**legacy_row,'name_regions':[]}),encoding='utf-8')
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
            verify_excel(partial,table({1:{**first,'notes':'nhiều chữ viết tay'},3:row(3)},3,'van-ban-di'))
