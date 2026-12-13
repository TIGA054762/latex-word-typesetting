"""Bounded concurrency. One isolated XeLaTeX job directory per input."""
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
import argparse,json,time,os
from layout import build
def free_mb():
    if os.name!='nt':return None
    import ctypes
    class Memory(ctypes.Structure):
        _fields_=[('length',ctypes.c_uint32),('load',ctypes.c_uint32)]+[(k,ctypes.c_uint64) for k in
                  ('total','available','page','free_page','virtual','free_virtual','extended')]
    info=Memory()
    info.length=ctypes.sizeof(info)
    if ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(info)):
        return info.available//1048576

def worker_limit(count,requested,available):
    # Avoid launching several XeLaTeX processes under memory pressure.
    cap=4 if available is None or available>=3072 else (2 if available>=1024 else 1)
    return min(count,requested,os.cpu_count() or 1,cap)
def batch(jobs,workers=2):
    if not jobs or workers<1:raise ValueError('No jobs or invalid worker count')
    folders=[Path(j['folder']).resolve() for j in jobs]
    if len(set(folders))!=len(jobs) or any(p.exists() for p in folders):
        raise ValueError('Each job needs its own new folder')
    def run(j):
        start=time.perf_counter()
        result=build(**j)
        return dict(seconds=time.perf_counter()-start,folder=str(j['folder']),**result['measure'])
    available=free_mb()
    limit=worker_limit(len(jobs),workers,available)
    print('Available MiB:',available,'workers:',limit,flush=True)
    with ThreadPoolExecutor(max_workers=limit) as pool:
        return list(pool.map(run,jobs))
if __name__=='__main__':
    parser=argparse.ArgumentParser()
    parser.add_argument('jobs',type=Path)
    parser.add_argument('--workers',type=int,default=2)
    args=parser.parse_args()
    print(json.dumps(batch(json.loads(args.jobs.read_text('utf-8-sig')),args.workers),ensure_ascii=False))
