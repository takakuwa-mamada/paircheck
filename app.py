"""PairCheck — local-only FastAPI app. Run with python app.py."""
import base64
import json
import threading
import webbrowser
from pathlib import Path

import uvicorn
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import HTMLResponse, Response
from starlette.middleware.trustedhost import TrustedHostMiddleware

from engine import MAX_BYTES, extract, read_table, reconcile
from reports import report, sample_files, sample_result

BASE = Path(__file__).resolve().parent
app = FastAPI(docs_url=None, redoc_url=None, openapi_url=None)
app.add_middleware(TrustedHostMiddleware, allowed_hosts=['127.0.0.1','localhost','testserver'])
samples = sample_files()
example = sample_result(samples)


def payload(result):
    return {'data': result, 'book': base64.b64encode(report(result)).decode('ascii')}


def render(offline):
    bundle = {**payload(example), 'offline': offline,
              'inputs': {k:base64.b64encode(v).decode('ascii') for k,v in samples.items()}}
    return (BASE / 'index.html').read_text(encoding='utf-8').replace(
        '__BUNDLE__', json.dumps(bundle,ensure_ascii=False).replace('<',r'\u003c'))


@app.get('/', response_class=HTMLResponse)
def home():
    return render(False)


@app.get('/favicon.ico')
def icon():
    return Response(status_code=204)


def load(file):
    try:
        return read_table(file.filename or '', file.file.read(MAX_BYTES+1))
    except ValueError as exc:
        # Only display messages raised by our validation code.
        if type(exc) is ValueError and str(exc).endswith('。'):
            raise HTTPException(422, str(exc)) from None
        raise HTTPException(422, 'ファイルの内容と形式を確認してください。') from None
    except Exception:
        raise HTTPException(422, 'ファイルが読めません。暗号化、破損、拡張子を確認してください。') from None


@app.post('/columns')
def columns(file: UploadFile = File(...)):
    keys, rows = load(file)
    return dict(columns=keys, count=len(rows))


@app.post('/match')
def match(invoice: UploadFile=File(...), receipt: UploadFile=File(...),
          key0: str=Form(...), price0: str=Form(...), label0: str=Form(''),
          key1: str=Form(...), price1: str=Form(...), label1: str=Form('')):
    try:
        left = extract(load(invoice), key0, price0, label0)
        right = extract(load(receipt), key1, price1, label1)
        return payload(reconcile(left,right))
    except ValueError as exc:
        raise HTTPException(422,str(exc)) from None


def build_demo():
    (BASE / 'samples').mkdir(exist_ok=True)
    for filename, data in samples.items():
        (BASE / 'samples' / filename).write_bytes(data)
    (BASE / 'report.xlsx').write_bytes(report(example))
    (BASE / 'PairCheck.html').write_text(render(True), encoding='utf-8')


if __name__ == '__main__':
    import sys
    if '--build' in sys.argv:
        build_demo()
    else:
        if '--no-browser' not in sys.argv:
            threading.Timer(1.5, lambda: webbrowser.open('http://127.0.0.1:8765')).start()
        uvicorn.run(app, host='127.0.0.1', port=8765, access_log=False)
