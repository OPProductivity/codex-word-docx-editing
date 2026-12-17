"""Closed document gates for legacy package writers. Never automate Word here."""
import os,ctypes as ct,hashlib,uuid,contextlib
from pathlib import Path
from ctypes import wintypes as wt
expected={}
def unique_tmp(path):
    return Path(path).with_name(uuid.uuid4().hex+'.tmp.docx')
def exclusive_digest(path):
    if path.is_symlink():raise RuntimeError('Refuse linked output')
    if not path.exists():return None
    if os.name!='nt':return hashlib.sha256(path.read_bytes()).digest()
    import msvcrt
    for name in ('~$'+path.name[2:],'~$'+path.name):
        if path.with_name(name).exists():raise RuntimeError('Word owner file present. Use fresh output.')
    k=ct.WinDLL('kernel32',use_last_error=True)
    k.CreateFileW.restype=wt.HANDLE
    h=k.CreateFileW(str(path),wt.DWORD(0xC0000000),0,None,3,0,None)
    if h==ct.c_void_p(-1).value:raise ct.WinError(ct.get_last_error())
    with os.fdopen(msvcrt.open_osfhandle(h,os.O_BINARY|os.O_RDONLY),'rb') as f:
        return hashlib.sha256(f.read()).digest()
def prepare(out):
    path=Path(out).absolute()
    expected[path]=exclusive_digest(path)
@contextlib.contextmanager
def publication_lock():
    if os.name!='nt':
        yield
        return
    k=ct.WinDLL('kernel32',use_last_error=True)
    k.CreateMutexW.restype=wt.HANDLE
    h=wt.HANDLE(k.CreateMutexW(None,False,r'Global\CodexWordLiveV1'))
    if not h:raise ct.WinError(ct.get_last_error())
    try:
        if k.WaitForSingleObject(h,0)!=0:raise RuntimeError('Word writer busy or abandoned')
        try:yield
        finally:k.ReleaseMutex(h)
    finally:k.CloseHandle(h)
def publish(tmp,out):
    out=out.absolute()
    with publication_lock():
        if out not in expected or exclusive_digest(out)!=expected[out]:
            raise RuntimeError('Destination changed or unverified')
        if expected[out] is None:
            if os.name=='nt':os.rename(tmp,out)
            else:
                os.link(tmp,out)
                tmp.unlink()
        else:
            if os.name=='nt':
                k=ct.WinDLL('kernel32',use_last_error=True)
                bak=out.with_name(out.stem+'.rollback-'+uuid.uuid4().hex+out.suffix)
                if not k.ReplaceFileW(str(out),str(tmp.absolute()),str(bak),0,None,None):
                    raise ct.WinError(ct.get_last_error())
                print('rollback='+str(bak))
            else:os.replace(tmp,out)
