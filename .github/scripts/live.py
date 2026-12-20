"""Write live.json: is the Achalan Academy channel live on YouTube right now?"""
import json, os, subprocess
CH = 'UChUCLc8gA_HmsMLyrggrB8A'
out = {'live': False}
try:
    r = subprocess.run(['yt-dlp', '-J', '--no-warnings', '--skip-download',
                        f'https://www.youtube.com/channel/{CH}/live'],
                       capture_output=True, text=True, timeout=120)
    d = json.loads(r.stdout or '{}')
    if d.get('is_live') or d.get('live_status') == 'is_live':
        out = {'live': True, 'id': d.get('id'), 'title': d.get('title')}
except Exception as e:
    print('check failed', e)
old = {}
if os.path.exists('live.json'):
    try: old = json.load(open('live.json', encoding='utf-8'))
    except Exception: pass
if (old.get('live'), old.get('id')) != (out.get('live'), out.get('id')):
    json.dump(out, open('live.json', 'w', encoding='utf-8'), ensure_ascii=False)
    print('changed', out)
else:
    print('unchanged', out)
