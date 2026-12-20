"""Collect every video of the Achalan Academy YouTube channel into videos.json.

Uses yt-dlp's flat listing (no API key). Falls back to the channel RSS feed
(latest 15 only) and never shrinks an existing list on a failed run.
"""
import json, os, subprocess, sys, urllib.request, xml.etree.ElementTree as ET

CH = 'UChUCLc8gA_HmsMLyrggrB8A'
OUT = 'videos.json'


def flat(tab):
    url = f'https://www.youtube.com/channel/{CH}/{tab}'
    try:
        r = subprocess.run(['yt-dlp', '--flat-playlist', '-J', '--no-warnings', url],
                           capture_output=True, text=True, timeout=600)
        data = json.loads(r.stdout or '{}')
    except Exception as e:  # network / parse problems
        print('yt-dlp failed for', tab, e, file=sys.stderr)
        return []
    out = []
    for e in data.get('entries') or []:
        if e.get('id') and e.get('title') and e.get('title') not in ('[Private video]', '[Deleted video]'):
            out.append({'id': e['id'], 'title': e['title'], 'kind': 'live' if tab == 'streams' else 'video'})
    print(tab, len(out))
    return out


def rss():
    ns = {'a': 'http://www.w3.org/2005/Atom', 'yt': 'http://www.youtube.com/xml/schemas/2015'}
    try:
        x = urllib.request.urlopen(f'https://www.youtube.com/feeds/videos.xml?channel_id={CH}', timeout=30).read()
    except Exception as e:
        print('rss failed', e, file=sys.stderr)
        return []
    root = ET.fromstring(x)
    return [{'id': en.find('yt:videoId', ns).text, 'title': en.find('a:title', ns).text,
             'date': en.find('a:published', ns).text[:10], 'kind': 'video'}
            for en in root.findall('a:entry', ns)]


old = []
if os.path.exists(OUT):
    try:
        old = json.load(open(OUT, encoding='utf-8')).get('videos', [])
    except Exception:
        old = []

items = flat('videos') + flat('streams')
dates = {v['id']: v.get('date') for v in rss()}
if not items:  # yt-dlp blocked: keep old list, add any new RSS items on top
    known = {v['id'] for v in old}
    items = [v for v in rss() if v['id'] not in known] + old

seen, merged = set(), []
olddates = {v['id']: v.get('date') for v in old}
for v in items:
    if v['id'] in seen:
        continue
    seen.add(v['id'])
    d = dates.get(v['id']) or olddates.get(v['id']) or v.get('date')
    if d:
        v['date'] = d
    merged.append(v)

if len(merged) < len(old) * 0.8:
    print('suspiciously short list, keeping old one', len(merged), len(old))
    sys.exit(0)

json.dump({'channel': CH, 'videos': merged}, open(OUT, 'w', encoding='utf-8'), ensure_ascii=False, indent=0)
print('wrote', len(merged))
