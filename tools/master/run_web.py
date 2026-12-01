#!/usr/bin/env python3
"""Update master dari file yang diupload lewat /admin (dipanggil oleh .github/workflows/build.yml).

  MASTER_HOME=<folder store>  python3 tools/master/run_web.py --inbox <folder> [--month N] [--force]

<folder store> berisi data/*.csv.gz dan config/*.json (diunduh dari R2, bukan dari repo).
<folder inbox> berisi file upload (nama tetap per slot): rilis.xlsx, so.xlsx, tactical.xlsx, snop.xlsx, monitoring.xlsx, gudang.xlsx, kapal.xlsx.
Urutan: Target (jika tactical+snop+monitoring ada) -> tulis 01_TARGET.xlsx -> Rilis -> SO -> rapikan.
Target harus lebih dulu: proporsi ekspeditur SO dibaca dari 01_TARGET.xlsx. Berhenti di langkah pertama yang gagal.
Slot yang tidak diupload dilewati; tanpa satu pun slot, hanya menulis ulang 01_TARGET.xlsx (untuk build ulang / rollback).
"""
import argparse, datetime as dt, os, subprocess, sys
from pathlib import Path
HERE = Path(__file__).resolve().parent

def run(args, env):
    print('\n$', ' '.join(str(x) for x in args), flush=True)
    return subprocess.call([sys.executable, '-I'] + [str(x) for x in args], cwd=HERE, env=env) == 0

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--inbox', required=True); ap.add_argument('--month', type=int); ap.add_argument('--force', action='store_true')
    a = ap.parse_args()
    opt = Path(a.inbox) / '_options.json'
    if opt.exists():
        import json; o = json.load(open(opt))
        a.month = a.month or (int(o['month']) if o.get('month') else None); a.force = a.force or bool(o.get('force'))
    home = os.environ.get('MASTER_HOME')
    if not home or not (Path(home) / 'data' / 'rilis.csv.gz').exists():
        print('GAGAL: store master (MASTER_HOME/data/rilis.csv.gz) tidak ada. Muat master awal lewat halaman admin dulu.'); sys.exit(1)
    for d in ('logs', 'data/backup'): (Path(home) / d).mkdir(parents=True, exist_ok=True)
    cfg = HERE / 'settings.json'   # config in the repo wins over the R2 copy (plant map etc.)
    if cfg.exists():
        (Path(home) / 'config').mkdir(parents=True, exist_ok=True); (Path(home) / 'config' / 'settings.json').write_bytes(cfg.read_bytes())
    env = dict(os.environ)
    inbox = Path(a.inbox); f = {k: inbox / (k + '.xlsx') for k in ('rilis', 'so', 'tactical', 'snop', 'monitoring', 'gudang', 'kapal', 'kontrak')}
    have = {k: p.exists() for k, p in f.items()}
    part = [k for k in ('tactical', 'snop', 'monitoring') if have[k]]
    no_tact = have['snop'] and have['monitoring'] and not have['tactical']   # Tactical-less month: SNOP + monitoring only
    snop_only = part == ['snop']   # SNOP alone: refresh only the per-brand target (target_brand.csv.gz)
    if part and len(part) < 3 and not no_tact and not snop_only:
        print('GAGAL: Target butuh SNOP dan Monitoring (Tactical opsional); yang ada baru:', ', '.join(part)); sys.exit(1)
    mn = a.month or dt.datetime.now().month
    mt = mn
    if no_tact and not a.month:   # the target month is the first month in the SNOP file from this month on (never rewrite an earlier month)
        import openpyxl
        NM_ = {'Januari': 1, 'Februari': 2, 'Maret': 3, 'April': 4, 'Mei': 5, 'Juni': 6, 'Juli': 7, 'Agustus': 8, 'September': 9, 'Oktober': 10, 'November': 11, 'Desember': 12}
        wb_ = openpyxl.load_workbook(f['snop'], read_only=True, data_only=True)
        if 'Rincian' in wb_.sheetnames:
            it = wb_['Rincian'].iter_rows(values_only=True); h = list(next(it)); pi = h.index('Periode')
            ms = sorted({NM_.get(r[pi]) for r in it if NM_.get(r[pi])})
        else:   # new 'Kirim Retail' format (sheet TD): one month, the current one
            ms = [mn]
        later = [m for m in ms if m >= mn]
        if not later:
            print('GAGAL: SNOP tanpa Tactical tidak memuat bulan', mn, 'atau sesudahnya; bulan di file:', ms); sys.exit(1)
        mt = later[0]
    fr = ['--force'] if a.force else []
    steps = []
    if snop_only:
        steps.append(('target_brand', ['update_target.py', 'brand', '--snop', f['snop']]))
    elif part:
        steps.append(('target', ['update_target.py', 'target', '--month', mt, '--tactical', f['tactical'] if have['tactical'] else '-', '--snop', f['snop'], '--monitoring', f['monitoring']]))
    steps.append(('target_xlsx', ['update_target.py', 'views']))
    if have['rilis']: steps.append(('rilis', ['update_master.py', 'rilis', '--input', f['rilis']] + fr))
    if have['so']: steps.append(('so', ['update_master.py', 'so', '--input', f['so']] + fr))
    steps.append(('rapikan', ['update_master.py', 'rapikan']))
    if have['gudang']: steps.append(('gudang', ['update_gudang.py', '--input', f['gudang']]))
    if have['kapal']: steps.append(('kapal', ['update_kapal.py', '--input', f['kapal']]))
    if have['kontrak']: steps.append(('kontrak', ['update_kontrak.py', '--input', f['kontrak']]))
    print('Rencana:', ' -> '.join(n for n, _ in steps), '| bulan target:', mt, '(tanpa Tactical)' if no_tact else '')
    for n, args in steps:
        if not run(args, env):
            print('\nBERHENTI di langkah', n, '- data store tidak dipublikasikan.'); sys.exit(1)
    run(['geocode_gudang.py'], env)   # best effort: a failed lookup never blocks the data update
    print('\nSELESAI (master)')
if __name__ == '__main__': main()
