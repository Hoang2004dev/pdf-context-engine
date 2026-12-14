import json
from pathlib import Path
import sys
import tempfile
import threading
import unittest
from unittest.mock import patch

import pymupdf
from openpyxl import load_workbook

from cli_engine import DEFAULT, InvalidPayload, Paused, RunError, Runner, Stream, check_connection, model_candidates, models_catalog, validate
from page_locked import digest, output_files
from scripts import antigravity


class CodexRuntimeTests(unittest.TestCase):
    def test_doctor_and_extraction_use_the_project_runtime(self):
        fake_codex = r"""
import json
import os
from pathlib import Path
import sys

runtime = Path(os.environ['CODEX_HOME'])
assert runtime.is_dir()
assert runtime.name == '.codex_runtime'
args = sys.argv[1:]
if args == ['login', 'status']:
    print('Logged in using ChatGPT')
else:
    assert args[:4] == ['--ask-for-approval', 'never', 'exec', '--json']
    assert args[args.index('--sandbox') + 1] == 'read-only'
    assert '--ignore-user-config' in args
    assert {args[i+1] for i, arg in enumerate(args) if arg == '--disable'} == {'shell_tool', 'multi_agent', 'multi_agent_v2'}
    assert not (Path.cwd() / 'RUN_RULES.md').exists()
    prefix = 'model_instructions_file='
    settings = [arg[len(prefix):] for arg in args if arg.startswith(prefix)]
    instructions = Path(json.loads(settings[0]))
    assert instructions.parent == Path.cwd()
    assert 'Do not use tools.' in instructions.read_text(encoding='utf-8')
    prompt = sys.stdin.read()
    assert 'synthetic prompt' in prompt
    image = args[args.index('--image') + 1]
    assert Path(image).is_file()
    assert image not in prompt
    (runtime / 'test_marker').touch()
    Path('answer.json').write_text('{"ok": true}', encoding='utf-8')
    print(json.dumps({'type': 'turn.completed', 'usage': {'input_tokens': 1, 'output_tokens': 1}}))
"""
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            config = {**DEFAULT, 'provider': 'codex'}
            runner = Runner(config, base=root / 'state')
            runner.runtime_rules = 'Test rules'
            image = root / 'PDF_PAGE_000001_180_88.jpg'
            image.write_bytes(b'fake attachment for the test CLI')
            command = [sys.executable, '-c', fake_codex]
            with patch('cli_engine.ROOT', root), patch('cli_engine.executable', return_value=command):
                self.assertEqual(check_connection(config), 'Logged in using ChatGPT')
                self.assertEqual(runner.invoke('test', [image], 'synthetic prompt', {}, lambda value: value),
                                 {'ok': True})
            self.assertTrue((root / '.codex_runtime' / 'test_marker').is_file())

    def test_tool_event_aborts_at_start(self):
        stream = Stream()
        with self.assertRaises(InvalidPayload):
            stream.feed(json.dumps({'type':'item.started','item':{'type':'mcp_tool_call'}}))

    def test_run_limit_is_checked_before_sending_any_pdf(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            runner = Runner({**DEFAULT, 'provider':'codex', 'input_root':str(root/'input')},
                            base=root/'state')
            paths = [str(root/'input'/f'{i}.pdf') for i in range(21)]
            with patch('cli_engine.executable'), patch.object(runner, 'process') as process:
                with self.assertRaisesRegex(RunError, 'tối đa 20 PDF'):
                    runner.run(paths)
            process.assert_not_called()


FAKE_AGY = r"""
import base64
from io import BytesIO
import json
from pathlib import Path
import sys

from PIL import Image

mode, *args = sys.argv[1:]
if args == ['models']:
    assert not Path('README.md').exists()
    print('gemini-test-model')
    sys.exit()

assert args == ['acp', '--sandbox', '--include-default-customizations=false', '--agent', 'pdf-page-lock']
workspace = Path.cwd()
agent = workspace / '.agents' / 'agents' / 'pdf-page-lock.md'
assert 'tools: []' in agent.read_text(encoding='utf-8')
assert set(workspace.iterdir()) == {workspace / '.agents'}

def request(method):
    message = json.loads(input())
    assert message['method'] == method, message['method']
    return message['id'], message['params']

def send(message):
    print(json.dumps(dict(jsonrpc='2.0', **message)), flush=True)

def update(kind, **fields):
    send(dict(method='session/update', params={
        'sessionId': 'test-session', 'update': dict(sessionUpdate=kind, **fields),
    }))

first, params = request('initialize')
assert params == {'protocolVersion': 1, 'clientCapabilities': {}}
send(dict(id=first, result={'protocolVersion': 1, 'agentCapabilities': {'promptCapabilities': {'image': True}}}))
second, params = request('session/new')
assert Path(params['cwd']) == workspace and params['mcpServers'] == []
if mode == 'auth':
    send(dict(id=second, error={'code': -32000, 'message': 'Authentication required'}))
    sys.stdin.read()
    sys.exit()
send(dict(id=second, result={
    'sessionId': 'test-session', 'configOptions': [
        {'id': 'test-model-option', 'category': 'model', 'options': [
            {'value': 'gemini-test-model', 'name': 'Antigravity Test Model'},
        ]},
    ],
}))

if mode == 'pipeline':
    model_request, params = request('session/set_config_option')
    assert params == {'sessionId': 'test-session', 'configId': 'test-model-option', 'value': 'gemini-test-model'}
    send(dict(id=model_request, result={}))

turn, params = request('session/prompt')
text, *images = params['prompt']
assert text['type'] == 'text'
assert 'JSON schema:' in text['text']
assert 'danh_sach_noi_bo.pdf' not in text['text']
assert str(workspace) not in text['text']
if mode == 'tool':
    update('tool_call', toolCallId='forbidden')
    sys.stdin.read()
    sys.exit()
schema = json.loads(text['text'].split('\nJSON schema: ', 1)[1])
assert 'codes' not in schema['properties']['rows']['items']['properties']
assert len(images) == 3
for index, image in enumerate(images, 1):
    assert set(image) == {'type', 'mimeType', 'data'}
    assert image['type'] == 'image' and image['mimeType'] == 'image/png'
    if mode == 'pipeline':
        with Image.open(BytesIO(base64.b64decode(image['data'], validate=True))) as page:
            # Different source page sizes prove Python attached every image in physical order.
            assert page.height == (150 + 20 * index) * 5 // 2 + 52, page.height
rows = [] if mode == 'empty' else [
    dict(page=index, status='read', number=str(index), date='', summary='Trang ' + str(index),
         author='', folio='')
    for index in (2, 3, 1)
]
body = '```json\n' + json.dumps({'rows': rows}) + '\n```'
update('agent_message_chunk', content={'type': 'text', 'text': body[:20]})
update('agent_message_chunk', content={'type': 'text', 'text': body[20:]})
send(dict(id=turn, result={'stopReason': 'end_turn'}))
assert sys.stdin.read() == ''
"""


class AntigravityTests(unittest.TestCase):
    def test_default_and_legacy_settings(self):
        config=validate({'cli':'codex','model':'old-codex-model'})
        self.assertEqual(config['provider'],'antigravity')
        self.assertEqual((config['agy_cli'],config['agy_model']),('agy',''))
        self.assertEqual(config['model'],'old-codex-model')
        migrated=validate({'provider':'gemini','gemini_model':'old-model'})
        self.assertEqual(migrated['provider'],'antigravity')
        self.assertNotIn('gemini_model',migrated)
        self.assertEqual(validate({'provider':'codex'})['provider'],'codex')

    def test_page_lock_through_acp_and_resume(self):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp); inp=root/'input'; inp.mkdir()
            pdf=inp/'danh_sach_noi_bo.pdf'
            with pymupdf.open() as doc:
                for i in range(1,4):
                    page=doc.new_page(width=200,height=150+20*i)
                    page.insert_text((30,30),f'Trang {i}')
                doc.save(pdf)
            before=digest(pdf)
            config={**DEFAULT,'input_root':str(inp),'output_root':str(root/'output'),
                    'route':'van-ban-di','agy_model':'Antigravity Test Model'}
            cmd=[sys.executable,'-c',FAKE_AGY,'pipeline']
            with patch('cli_engine.executable',return_value=cmd):
                result=Runner(config,base=root/'state').run([pdf])
                self.assertEqual((result['completed'],result['failures'],result['calls']),(1,0,1))
                resumed=Runner(config,base=root/'state').run([pdf])
                self.assertEqual((resumed['skipped'],resumed['calls']),(1,0))
            files=output_files(root/'output',pdf.stem)
            meta=json.loads(files.marker.read_text(encoding='utf-8'))
            self.assertEqual((meta['provider'],meta['source_sha256']),('antigravity',before))
            self.assertEqual(digest(pdf),before)
            book=load_workbook(files.excel,read_only=True)
            try:
                rows=list(book.active.iter_rows(min_row=5,max_col=8,values_only=True))
                self.assertEqual([row[0] for row in rows],[1,2,3])
                self.assertTrue(all(row[6] is None for row in rows))
            finally:
                book.close()
            self.assertTrue((root/'output'/'Thong_ke.txt').is_file())
            self.assertFalse((root/'output'/'BAO-CAO-RA-SOAT.md').exists())
            self.assertFalse(list((root/'state').glob('review_queue.*')))

    def test_authentication_pauses_and_tool_result_is_rejected(self):
        for mode, expected in [('auth',Paused),('tool',InvalidPayload)]:
            with self.subTest(mode=mode), tempfile.TemporaryDirectory() as tmp:
                cmd=[sys.executable,'-c',FAKE_AGY,mode]
                with patch('cli_engine.executable',return_value=cmd):
                    with self.assertRaises(expected):
                        Runner(DEFAULT,base=Path(tmp)).retry('test',[],'Ảnh',{},lambda v:v)

    def test_models_uses_antigravity_account_cli(self):
        cmd=[sys.executable,'-c',FAKE_AGY,'models']
        with patch('cli_engine.executable',return_value=cmd):
            self.assertEqual(models_catalog(DEFAULT),'gemini-test-model')

    def test_model_candidates_accepts_catalog_with_display_names(self):
        catalog = 'gemini-test-model\tGemini Test Model\nother-model\ngemini-test-model\tGemini'
        self.assertEqual(model_candidates(catalog), ['gemini-test-model', 'other-model'])

    def make_document(self, root, count):
        source = root / 'input'
        source.mkdir()
        pdf = source / 'sample.pdf'
        with pymupdf.open() as doc:
            for index in range(count):
                page = doc.new_page(width=200, height=200)
                page.insert_text((30, 30), f'Trang {index + 1}')
            doc.save(pdf)
        config = {**DEFAULT, 'input_root': str(source), 'output_root': str(root / 'output'),
                  'route': 'van-ban-di', 'merge': False}
        return pdf, config

    def page_answers(self, ids):
        return {'rows': [
            dict(page=index, status='read', number=str(index), date='', summary='Trang',
                 author='', folio='', codes='')
            for index in ids
        ]}

    def test_exhausted_batch_is_not_resent_after_resume(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            pdf, config = self.make_document(root, 3)
            state = root / 'state'
            command = [sys.executable, '-c', FAKE_AGY]
            with patch('cli_engine.executable', return_value=[*command, 'empty']):
                first = Runner(config, base=state).run([pdf])
                resumed = Runner(config, base=state).run([pdf])

            self.assertEqual((first['calls'], first['failures'], first['pages']), (2, 1, 0))
            self.assertEqual((resumed['calls'], resumed['failures'], resumed['pages']), (0, 1, 0))
            self.assertFalse(output_files(Path(config['output_root']), pdf.stem).marker.exists())
            partial = next((state / 'partial_v33').rglob('*_CHUA_HOAN_THANH.json'))
            self.assertEqual(json.loads(partial.read_text(encoding='utf-8'))['missing'], [1, 2, 3])
            records = [json.loads(line) for line in (state / 'usage.jsonl').read_text(encoding='utf-8').splitlines()]
            self.assertEqual([(record['recovery'], record['status']) for record in records],
                             [(False, 'ERROR'), (True, 'ERROR')])

            with patch('cli_engine.executable', return_value=[*command, 'valid']):
                retried = Runner({**config, 'retry_review': True}, base=state).run([pdf])
            self.assertEqual((retried['calls'], retried['completed'], retried['pages']), (1, 1, 3))

    def test_image_budget_splits_batches_and_recovery_only_gets_missing_id(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            pdf, config = self.make_document(root, 12)
            calls = []
            missing = {2, 5, 6}

            def invoke(tag, images, prompt, schema, validator):
                ids = [int(p.name.split('_')[2]) for p in images]
                calls.append(ids)
                if set(ids) == missing:
                    self.assertIn('ID bắt buộc: 2,5-6.', prompt)
                    return validator(self.page_answers(ids))
                self.assertIn(f'ID bắt buộc: {ids[0]}-{ids[-1]}.', prompt)
                return validator(self.page_answers(p for p in ids if p not in missing))

            runner = Runner({**config, 'batch_pages': 4}, base=root / 'state')
            with patch('cli_engine.executable') as executable, \
                    patch.object(antigravity, 'inline_image_size', return_value=9_000_000), \
                    patch.object(runner, 'invoke', side_effect=invoke):
                self.assertEqual(runner.run([pdf])['completed'], 1)
            self.assertEqual(calls, [[1, 2, 3], [4, 5, 6], [7, 8, 9], [10, 11, 12], [2, 5, 6]])
            executable.assert_called_once_with(runner.c)
            self.assertEqual(runner.c['provider'], 'antigravity')

    def test_quota_pauses_without_switching_provider(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            pdf, config = self.make_document(root, 3)
            for provider in ('antigravity', 'codex'):
                runner = Runner({**config, 'provider': provider, 'quota_retries': 0}, base=root / 'state')
                with patch('cli_engine.executable') as executable, patch.object(
                    runner, 'invoke', side_effect=RunError('HTTP 429: quota')
                ) as invoke:
                    self.assertTrue(runner.run([pdf])['paused'])
                executable.assert_called_once_with(runner.c)
                invoke.assert_called_once()

    def test_same_pdf_has_independent_checkpoints_and_publications(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            pdf, config = self.make_document(root, 1)
            signatures = []
            for provider in ('antigravity', 'codex'):
                output = root / provider
                runner = Runner({**config, 'provider': provider, 'output_root': str(output)}, base=root / 'state')
                with patch.object(runner, 'invoke', side_effect=lambda tag, images, prompt, schema, validate:
                                  validate(self.page_answers([1]))) as invoke:
                    runner.process(pdf)
                invoke.assert_called_once()
                image, = invoke.call_args.args[1]
                self.assertEqual(image.suffix, '.jpg' if provider == 'codex' else '.png')
                marker = output_files(output, pdf.stem).marker
                meta = json.loads(marker.read_text(encoding='utf-8'))
                self.assertEqual(meta['provider'], provider)
                signatures.append(meta['signature'])
            self.assertNotEqual(*signatures)
            existing = Runner({**config, 'provider': 'codex', 'output_root': str(root / 'antigravity')},
                              base=root / 'state')
            with self.assertRaisesRegex(RunError, 'chọn thư mục output riêng'):
                existing.process(pdf)

    def test_idle_worker_keeps_running_and_completed_page_is_checkpointed(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            pdf, config = self.make_document(root, 3)
            third_started = threading.Event()
            cache = root / 'state' / 'page_locked_v33' / digest(pdf)
            observed = []

            def invoke(tag, images, prompt, schema, validator):
                page = int(images[0].name.split('_')[2])
                if page == 1:
                    observed.append(third_started.wait(3))
                elif page == 3:
                    observed.append(any(cache.glob('*/000002.json')))
                    third_started.set()
                return validator(self.page_answers([page]))

            runner = Runner({**config, 'batch_pages': 1, 'workers': 2}, base=root / 'state')
            with patch('cli_engine.executable'), patch.object(runner, 'invoke', side_effect=invoke):
                self.assertEqual(runner.run([pdf])['completed'], 1)
            self.assertEqual(observed, [True, True])
