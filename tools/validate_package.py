"""Static checks for the skill directory and an optional installation archive."""
import argparse
from pathlib import Path
import re
from zipfile import ZipFile

import yaml

parser = argparse.ArgumentParser(description=__doc__)
parser.add_argument("--archive", type=Path, help="installation ZIP to compare against the skill folder")
args = parser.parse_args()
ROOT = Path(__file__).resolve().parents[1]
SKILL = ROOT / 'coursemeld'
text = (SKILL / 'SKILL.md').read_text(encoding='utf-8')
assert text.startswith('---\n')
_, front, body = text.split('---', 2)
class UniqueLoader(yaml.SafeLoader):
    pass

def mapping(loader, node, deep=False):
    result = {}
    for key_node, val_node in node.value:
        key = loader.construct_object(key_node, deep=deep)
        assert key not in result, f'Duplicate YAML key: {key}'
        result[key] = loader.construct_object(val_node, deep=deep)
    return result
UniqueLoader.add_constructor(yaml.resolver.BaseResolver.DEFAULT_MAPPING_TAG, mapping)
m = yaml.load(front, Loader=UniqueLoader)
assert set(m) <= {'name','description','license','compatibility','metadata','allowed-tools'}
assert m['name'] == SKILL.name and re.fullmatch(r'[a-z0-9]+(?:-[a-z0-9]+)*',m['name']) and len(m['name']) <= 64
assert 0 < len(m['description']) <= 1024 and len(m['compatibility']) <= 500
assert all(isinstance(k,str) and isinstance(v,str) for k,v in m['metadata'].items())
assert (ROOT/'LICENSE').read_bytes() == (SKILL/'LICENSE').read_bytes()
assert len(body.splitlines()) < 500
for p in SKILL.rglob('*.md'):
    t = p.read_text(encoding='utf-8')
    for ref in re.findall(r'\]\(([^)]+)\)',t):
        if '://' not in ref and not ref.startswith('#'):
            assert (p.parent/ref.split('#')[0]).is_file(), (p,ref)
    for ref in re.findall(r'`((?:references|assets|scripts)/[\w.-]+\.(?:md|py))`', t):
        assert (SKILL/ref).is_file(), (p,ref)
route = (SKILL/'references/delegation.md').read_text(encoding='utf-8')
for p in (SKILL/'references').glob('prompt-*.md'):
    assert p.name in route, f'Unrouted prompt: {p.name}'
print('PASS: metadata, unique YAML keys, license equality, relative links, prompt routing')

if args.archive:
    expected = {
        path.relative_to(ROOT).as_posix(): path.read_bytes()
        for path in SKILL.rglob("*")
        if path.is_file() and "__pycache__" not in path.parts
    }
    with ZipFile(args.archive) as archive:
        names = [entry.filename for entry in archive.infolist() if not entry.is_dir()]
        assert len(names) == len(set(names)), "Duplicate members in installation archive"
        assert set(names) == set(expected), (
            f"Installation archive has unexpected files: {sorted(set(names) - expected.keys())}; "
            f"missing files: {sorted(expected.keys() - set(names))}"
        )
        assert archive.testzip() is None, "Invalid CRC in installation archive"
        for name, original in expected.items():
            assert archive.read(name) == original, f"Unexpected file contents: {name}"
    print(f"PASS: installation archive matches all {len(expected)} skill files")
