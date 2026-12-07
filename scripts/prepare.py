"""Archive and read back each subtitle; keep an on-disk source map for editing."""
import argparse
import hashlib
import json
import re
import subprocess
import tempfile
from pathlib import Path

VIDEO = {'.mp4', '.mkv', '.mov', '.avi', '.webm', '.m4v', '.flv', '.ts', '.wmv'}
STAMP = r'\d{1,3}:[0-5]\d:[0-5]\d[,.]\d{1,3}'
TIME = re.compile(rf'^({STAMP})\s*-->\s*({STAMP})(?:\s+.*)?$')


def read(path):
    return json.loads(Path(path).read_text(encoding='utf-8-sig'))


def write(path, data):
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=path.parent, mode='w', encoding='utf8', delete=False) as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    Path(f.name).replace(path)


def digest(data):
    return hashlib.sha256(data).hexdigest()


def seconds(stamp):
    h, m, s = stamp.replace(',', '.').split(':')
    return int(h)*3600 + int(m)*60 + float(s)


def parse(text):
    cues, warnings = [], []
    for n, block in enumerate(re.split(r'\n[ \t]*\n+', text.replace('\r\n', '\n').replace('\r', '\n').strip()), 1):
        lines = block.splitlines()
        if not lines:
            continue
        number = lines.pop(0).strip() if lines[0].strip().isdigit() else None
        timing = TIME.fullmatch(lines[0].strip()) if lines else None
        if not timing:
            raise ValueError(f'第 {n} 段缺少可读时间码：{block[:100]}')
        start, end = timing.groups()
        body = '\n'.join(lines[1:]).strip()
        if number != str(n):
            warnings.append(f'第 {n} 段源序号为 {number}，内部引用按文件顺序。')
        if not body or seconds(start) > seconds(end):
            warnings.append(f'第 {n} 段空文本或起止时间倒置，请复核。')
        cues.append(dict(n=n, source_number=number, start=start, end=end, text=body))
    if not cues:
        raise ValueError('空 SRT')
    return cues, warnings


def archive(text, f, work, key):
    parts = [text[i:i+60000] for i in range(0, len(text), 60000)] or ['']
    refs = [f'srt_{key}_{i}' for i in range(1, len(parts)+1)]
    records = [dict(ref_id=ref, session_id=key, source_path=str(f), seq=i,
                    content=part, source_type='doc') for i, (ref, part) in enumerate(zip(refs, parts), 1)]
    payload = '\n'.join(json.dumps(rec, ensure_ascii=False) for rec in records)
    def run(*args, stdin=None):
        p = subprocess.run(['lbm', *args], input=stdin, capture_output=True, encoding='utf8')
        if p.returncode:
            raise RuntimeError(p.stderr or p.stdout)
        return p.stdout
    run('ingest', '--vault', str(work), '--ns', 'kb', '--jsonl', '-', '--json', stdin=payload)
    pieces = []
    for ref in refs:
        result = json.loads(run('recall', '--vault', str(work), '--no-lookup', '--json', ref))
        items = [item for seg in result['segments'] for item in seg['items'] if item['ref_id'] == ref]
        pieces.append(items[0]['content'])
    recalled = ''.join(pieces)
    if recalled != text:
        raise ValueError(f'LBM 回读内容与解码后的原文不一致：{f}')
    return refs, recalled


def natural(path):
    return [int(v) if v.isdigit() else v.casefold() for v in re.split(r'(\d+)', str(path))]


def prepare(source, work, encoding):
    source, work = source.resolve(), work.resolve()
    root = source.parent if source.is_file() else source
    if root == work or root.is_relative_to(work):
        raise ValueError('工作目录须与输入目录分开，且不能是输入目录的上级。')
    files = [source] if source.is_file() else sorted(
        (p for p in root.rglob('*') if p.is_file() and p.suffix.lower()=='.srt' and not p.is_relative_to(work)), key=natural)
    if not files or any(f.suffix.lower() != '.srt' for f in files):
        raise ValueError('未找到 SRT')
    work.mkdir(parents=True, exist_ok=True)
    manifest = work/'manifest.json'
    if manifest.exists() and read(manifest)['source'] != str(source):
        raise ValueError('此工作目录已绑定其他输入。')
    if not (work/'.lbm').exists():
        subprocess.run(['lbm','init','--dir',str(work),'--no-inherit','--no-templates'],check=True)
    lectures, warnings, errors = [], [], []
    numbers = {}
    for f in files:
        rel = str(f.relative_to(root))
        num = re.match(r'^(\d+)', f.stem)
        if num:
            numbers.setdefault((str(f.parent), int(num[1])), []).append(f.name)
        try:
            raw = f.read_bytes()
            source_hash = digest(raw)
            codec = encoding or ('utf-16' if raw.startswith((b'\xff\xfe',b'\xfe\xff')) else 'utf-8-sig')
            content = raw.decode(codec)
            key = digest((str(f)+'\0'+source_hash+'\0'+codec).encode())[:28]
            channel = work/'lectures'/key
            channel.mkdir(parents=True, exist_ok=True)
            cue_path = channel/'cues.json'
            refs, recalled = archive(content, f, work, key)
            cues, notices = parse(recalled)
            write(cue_path, cues)
            (channel/'reading.txt').write_text('\n'.join(f"[{c['n']}] {c['text']}" for c in cues),encoding='utf8')
            videos = sorted(str(x) for x in f.parent.iterdir() if x.is_file() and x.stem.casefold()==f.stem.casefold() and x.suffix.lower() in VIDEO)
            if len(videos)!=1:
                notices.append('仅据字幕：无同名视频' if not videos else '多个同名视频，请按来源选择')
            warnings.extend(f'{rel}：{msg}' for msg in notices)
            lectures.append(dict(key=key,title=f.stem,subtitle=str(f),videos=videos,refs=refs,sha256=source_hash,count=len(cues)))
        except (UnicodeError,ValueError,OSError,RuntimeError) as error:
            errors.append(dict(subtitle=str(f),error=str(error)))
    for (_, i), names in numbers.items():
        if len(names)>1:
            warnings.append(f'讲次 {i} 重复：{names}')
    for parent in sorted({parent for parent,_ in numbers}):
        nums=sorted(n for p,n in numbers if p==parent)
        for a,b in zip(nums,nums[1:]):
            if b>a+1:
                warnings.append(f'{parent}：{a} 至 {b} 之间有编号间隔，请核对。')
    write(manifest, dict(source=str(source),lectures=lectures,warnings=warnings,errors=errors))
    print(f'{len(lectures)} 讲，{sum(x["count"] for x in lectures)} 段。{manifest}')
    for msg in warnings:
        print(msg)
    if errors:
        for err in errors:
            print(f"{err['subtitle']}：{err['error']}")
        raise SystemExit(2)


if __name__ == '__main__':
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('source',type=Path)
    p.add_argument('work',type=Path)
    p.add_argument('--encoding', help='无 BOM 默认为 UTF-8，可指定 gb18030 等编码')
    a=p.parse_args()
    prepare(a.source,a.work,a.encoding)

