"""Run the skill examples offline. Never call Microsoft Graph."""
import base64, json, os, re, subprocess, tempfile
from pathlib import Path

root = Path(__file__).resolve().parents[1]
skill = (root / 'skills/microsoft365/SKILL.md').read_text()
assert len(skill.splitlines()[2].encode()) <= 500
assert skill.count(chr(96)*3) % 2 == 0
blocks = re.findall(chr(96)*3 + r'bash\n(.*?)\n' + chr(96)*3, skill, re.S)
mail, = [b for b in blocks if 'attachment.json' in b]
teams, = [b for b in blocks if 'teams.json' in b]
for block in blocks:
    subprocess.run(['bash','-n'], input=block, text=True, check=True)
print(len(blocks), 'shell blocks parsed')
with tempfile.TemporaryDirectory() as tmp:
    folder = Path(tmp)
    source = folder / 'caffè 1.pdf'
    source.write_bytes(bytes(range(256)))
    current = folder / 'current.json'
    env = dict(PATH=os.environ['PATH'], TASK_DIR=tmp, FILE=str(source), DRAFT_ID='abc',
               FILE_NAME=source.name, FILE_URL='https://example.sharepoint.com/a.pdf', MESSAGE='<x> & caffè')
    def run(block, ok=True, **extra):
        stub = 'm365_cli() { printf "%s\n" "$@" > "$TASK_DIR/call"; }\n'
        result = subprocess.run(['bash','-c',stub+block], env={**env, **extra}, capture_output=True)
        assert (result.returncode == 0) == ok, result.stderr
    call = folder / 'call'
    current.write_text(json.dumps(dict(id='abc',isDraft=True,body={'content':'<blockquote>Original</blockquote>'})))
    original = current.read_bytes()
    run(mail)
    assert call.read_text().splitlines() == ['request','--method','post','--url','@graph/me/messages/abc/attachments','--content-type','application/json','--body','@'+tmp+'/attachment.json','--output','none']
    data = json.loads((folder/'attachment.json').read_text())
    assert data['name'] == source.name and base64.b64decode(data['contentBytes']) == source.read_bytes()
    assert current.read_bytes() == original
    call.unlink()
    run(mail,False,DRAFT_ID='wrong')
    assert not call.exists()
    source.write_bytes(bytes(3*1024**2))
    run(mail,False)
    assert not call.exists()
    source.write_bytes(b'a')
    current.write_text(json.dumps(dict(id='abc',isDraft=False)))
    run(mail,False)
    assert not call.exists()
    print('Outlook: payload, endpoint, draft ID, size boundary and non-draft checks passed')
    run(teams)
    msg = json.loads((folder/'teams.json').read_text())
    ref, = msg['attachments']
    assert ref['contentType']=='reference' and ref['contentUrl']==env['FILE_URL']
    assert msg['body']['content'] == '&lt;x&gt; &amp; caffè <attachment id="'+ref['id']+'"></attachment>'
    run(teams,False,FILE_URL='http://example.org')
    run(teams,False,FILE_URL='https://user@example.org')
    print('Teams: reference, HTML escaping and URL checks passed')
