import json
import sys
import app

client = app.app.test_client()

print("Testing parse...")
with open("20151004快歌指引(NEW) (1).docx", "rb") as f:
    res = client.post('/parse', data={'file': f})
    data = res.get_json()

if res.status_code != 200:
    print(res.get_data())
    sys.exit(1)

songs = data['songs']
slides = data['slides']

print("Testing regenerate...")
res = client.post('/regenerate', json={'songs': songs})
if res.status_code != 200:
    print(res.get_data(as_text=True))
    sys.exit(1)

slides = res.get_json()['slides']

print("Testing export-docx...")
res = client.post('/export-docx', json={'songs': songs})
if res.status_code != 200:
    print(res.get_data(as_text=True)[:500])
    sys.exit(1)

print("Testing convert-json...")
res = client.post('/convert-json', json={'slides': slides, 'template': 'lime'})
if res.status_code != 200:
    print(res.get_data(as_text=True)[:500])
    sys.exit(1)

print("ALL PASSED")
