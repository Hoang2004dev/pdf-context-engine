"""Attach page images to one isolated Antigravity ACP turn."""

import base64
import json
import re


IMAGE_TYPES = {'.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.png': 'image/png'}
AGENT_NAME = 'pdf-page-lock'
# Keep room for the prompt and JSON framing below the 30 MB inline media limit.
INLINE_IMAGE_BUDGET = 28_000_000


def inline_image_size(path):
    return 4 * ((path.stat().st_size + 2) // 3)


class ProtocolError(Exception):
    pass


class ToolUseError(ProtocolError):
    pass


def command(executable, work, *, text_source=False):
    agent = work / '.agents' / 'agents' / f'{AGENT_NAME}.md'
    agent.parent.mkdir(parents=True)
    source = 'the supplied OCR text' if text_source else 'the attached images'
    agent.write_text(
        '---\n'
        f'name: {AGENT_NAME}\n'
        f'description: Extract data from {source} and return JSON.\n'
        'tools: []\n'
        'mainAgent: true\n'
        'subagent: false\n'
        'commandExecutionPolicy: "off"\n'
        '---\n'
        f'Read only {source}. Return the requested JSON and never use tools.\n',
        encoding='utf-8',
    )
    return [*executable, 'acp', '--sandbox', '--include-default-customizations=false', '--agent', AGENT_NAME]


class Stream:
    def __init__(self, send, work, model, task, schema, images):
        self.send = send
        self.work = work
        self.model = model
        self.task = task + '\nJSON schema: ' + json.dumps(schema, ensure_ascii=False, separators=(',', ':'))
        self.images = images
        self.thread_id = ''
        self.errors = []
        self.chunks = []
        self.stop_reason = None
        self.pending = None
        self.request_id = 0

    def request(self, method, **params):
        self.request_id += 1
        self.pending = method
        self.send(json.dumps({'jsonrpc': '2.0', 'id': self.request_id, 'method': method, 'params': params}) + '\n')

    def start(self):
        self.request('initialize', protocolVersion=1, clientCapabilities={})

    def prompt(self):
        content = [{'type': 'text', 'text': self.task}]
        for path in self.images:
            mime = IMAGE_TYPES.get(path.suffix.lower())
            if not mime:
                raise ProtocolError('Antigravity cần ảnh JPEG hoặc PNG trong Page Lock.')
            content.append({'type': 'image', 'mimeType': mime, 'data': base64.b64encode(path.read_bytes()).decode('ascii')})
        self.request('session/prompt', sessionId=self.thread_id, prompt=content)

    def set_model(self, session):
        option = next((item for item in session.get('configOptions') or []
                       if item.get('category') == 'model' or item.get('id') == 'model'), None)
        if option:
            choices = [choice for item in option.get('options', []) for choice in item.get('options', [item])]
            model_id = next((choice['value'] for choice in choices
                             if self.model in (choice.get('value'), choice.get('name'))), self.model)
            self.request('session/set_config_option', sessionId=self.thread_id, configId=option['id'], value=model_id)
        else:
            self.request('session/set_model', sessionId=self.thread_id, modelId=self.model)

    def feed(self, line):
        try:
            message = json.loads(line)
        except ValueError:
            return None
        if not isinstance(message, dict):
            return None
        method = message.get('method')
        if method:
            if 'id' in message:
                raise ToolUseError('Antigravity đã yêu cầu công cụ ngoài Page Lock.')
            params = message.get('params', {})
            if method == 'session/update' and params.get('sessionId') == self.thread_id:
                update = params.get('update', {})
                kind = update.get('sessionUpdate')
                if kind in ('tool_call', 'tool_call_update'):
                    raise ToolUseError('Antigravity đã gọi công cụ ngoài Page Lock.')
                if kind == 'agent_message_chunk':
                    content = update.get('content', {})
                    if content.get('type') == 'text':
                        self.chunks.append(content['text'])
            return None
        if self.pending is None or message.get('id') != self.request_id:
            return None
        current, self.pending = self.pending, None
        if error := message.get('error'):
            detail = error.get('message', '') if isinstance(error, dict) else str(error)
            if isinstance(error, dict) and error.get('code') == -32000:
                detail = f'Authentication Antigravity: chạy agy và đăng nhập Google. {detail}'
            if current in ('session/set_config_option', 'session/set_model'):
                detail = f'Invalid model Antigravity ({self.model}): {detail}'
            raise ProtocolError(detail or f'Antigravity lỗi tại {current}.')
        result = message.get('result', {})
        if current == 'initialize':
            capabilities = result.get('agentCapabilities', {}).get('promptCapabilities', {})
            if result.get('protocolVersion') != 1:
                raise ProtocolError('Antigravity CLI không hỗ trợ phiên bản ACP yêu cầu.')
            if self.images and not capabilities.get('image'):
                raise ProtocolError('Phiên bản Antigravity CLI không hỗ trợ ảnh qua ACP. Cập nhật agy.')
            self.request('session/new', cwd=str(self.work), mcpServers=[])
        elif current == 'session/new':
            self.thread_id = result['sessionId']
            if self.model:
                self.set_model(result)
            else:
                self.prompt()
        elif current == 'session/prompt':
            self.stop_reason = result.get('stopReason', 'unknown')
            return 'turn.completed'
        else:
            self.prompt()
        return None

    def usage(self):
        # ACP usage updates describe the context window, not billable tokens per turn.
        return {}

    def payload(self, final=None):
        if self.stop_reason != 'end_turn':
            raise ValueError(f'Antigravity chưa hoàn thành JSON ({self.stop_reason or "không có trạng thái kết thúc"}).')
        raw = ''.join(self.chunks).strip()
        if fenced := re.fullmatch(r'```(?:json)?\s*([\s\S]+?)\s*```', raw, re.IGNORECASE):
            raw = fenced[1]
        value = json.loads(raw)
        if not isinstance(value, dict):
            raise ValueError('JSON phải là object')
        return value
