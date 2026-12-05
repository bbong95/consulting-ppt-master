"""Exclusive local run lease; no automatic stale lease removal after a crash.
Prevents concurrent cooperating pipeline writers. Not a defense against a malicious
filesystem administrator or unsupported network filesystem locking semantics.
"""
from contextlib import contextmanager
from pathlib import Path
import os, json, secrets, time

from apex_platform import is_reparse_link

@contextmanager
def run_lock(root):
    raw=Path(root)
    if is_reparse_link(raw):raise ValueError('run root symbolic link rejected')
    root=raw.resolve();root.parent.mkdir(parents=True,exist_ok=True)
    if root.exists() and not root.is_dir():raise ValueError('run root is not a directory')
    lock=root.with_name('.'+root.name+'.apex-run.lock')
    try:fd=os.open(lock,os.O_WRONLY|os.O_CREAT|os.O_EXCL|getattr(os,'O_NOFOLLOW',0),0o600)
    except FileExistsError as e:raise ValueError('run already locked or stale lease exists; do not remove until owner has stopped') from e
    try:
        payload={'schema':'apex-local-run-lease-v1','run':str(root),'pid':os.getpid(),'created_ns':time.time_ns(),'nonce':secrets.token_hex(32)}
        data=json.dumps(payload,sort_keys=True).encode();n=os.write(fd,data)
        if n!=len(data):raise OSError('short lease write')
        os.fsync(fd);original=os.fstat(fd)
        yield root
    finally:
        should_unlink=False
        try:
            current=lock.lstat();written=os.fstat(fd)
            should_unlink=not is_reparse_link(lock) and (current.st_dev,current.st_ino)==(written.st_dev,written.st_ino)
        finally:
            os.close(fd)
        if should_unlink:
            lock.unlink(missing_ok=True)
