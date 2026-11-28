# PDFの読み込み：テキストを抜き、文字の少ないページ（画像のLP）だけを縦に並べた画像にまとめる
# 使い方: python3 pdf_text.py 出力フォルダ PDF_01=ファイル1.pdf PDF_02=ファイル2.pdf ...
# 出力: <ID>.txt（全文）／<ID>_pages.tsv（ページごとの文字数）／<ID>_img<n>.jpg（文字の少ないページを5枚ずつ横に並べた画像）
#       一覧.tsv（ID・ファイル名・タイトル・ページ数・文字数・画像で読むページ）
import sys, os, subprocess, glob
from PIL import Image

MIN_CHARS = 120   # これ未満のページは画像として読む
DPI = 60          # 画像の解像度（読める最小限）

def run(*a):
    return subprocess.run(a, capture_output=True, text=True).stdout

out = sys.argv[1]; os.makedirs(out, exist_ok=True)
rows = []
for arg in sys.argv[2:]:
    pid, path = arg.split('=', 1)
    info = run('pdfinfo', path)
    pages = int(next((l.split()[-1] for l in info.splitlines() if l.startswith('Pages:')), '0'))
    title = next((l.split(':', 1)[1].strip() for l in info.splitlines() if l.startswith('Title:')), '')
    open(f'{out}/{pid}.txt', 'w').write(run('pdftotext', path, '-'))
    counts = [len(run('pdftotext', '-f', str(p), '-l', str(p), path, '-').strip()) for p in range(1, pages + 1)]
    with open(f'{out}/{pid}_pages.tsv', 'w') as f:
        f.write('ページ\t文字数\n'); f.writelines(f'{i+1}\t{c}\n' for i, c in enumerate(counts))
    low = [i + 1 for i, c in enumerate(counts) if c < MIN_CHARS]
    ims = []
    for p in low:
        stem = f'{out}/_{pid}_{p}'
        subprocess.run(['pdftoppm', '-r', str(DPI), '-jpeg', '-jpegopt', 'quality=70', '-f', str(p), '-l', str(p), '-singlefile', path, stem])
        if os.path.exists(stem + '.jpg'): ims.append(Image.open(stem + '.jpg'))
    for k in range(0, len(ims), 5):
        g = ims[k:k + 5]; W = sum(i.width for i in g); H = max(i.height for i in g)
        c = Image.new('RGB', (W, H), 'white'); x = 0
        for i in g: c.paste(i, (x, 0)); x += i.width
        c.save(f'{out}/{pid}_img{k//5 + 1}.jpg', quality=70)
    for f_ in glob.glob(f'{out}/_{pid}_*.jpg'): os.remove(f_)
    rows.append((pid, os.path.basename(path), title, pages, sum(counts), ','.join(map(str, low)) or '—'))
with open(f'{out}/一覧.tsv', 'w') as f:
    f.write('PDF_ID\tファイル名\tタイトル\tページ数\t文字数\t画像で読むページ\n')
    for r in rows: f.write('\t'.join(map(str, r)) + '\n')
for r in rows: print('\t'.join(map(str, r)))
