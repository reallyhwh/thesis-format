"""Safely publish newly generated DOCX files without replacing existing paths."""

import errno
import os
from contextlib import contextmanager
from pathlib import Path
from tempfile import TemporaryDirectory


def new_docx_path(output, *inputs):
    requested = Path(output).expanduser()
    destination = requested.resolve()
    if destination.suffix.lower() != ".docx":
        raise ValueError(f"输出文件必须使用 .docx 扩展名：{requested}")
    if any(destination == Path(source).expanduser().resolve() for source in inputs if source is not None):
        raise ValueError(f"输出文件不能与输入文件相同：{requested}")
    if requested.is_symlink() or destination.exists():
        raise FileExistsError(f"输出文件已存在，请使用新的路径：{requested}")
    return destination


def _publish(staged, destination):
    if os.name == "nt":
        # Windows rename is atomic and refuses an existing destination.
        staged.rename(destination)
        return
    try:
        # On POSIX, rename could replace a file created after validation.
        os.link(staged, destination)
    except OSError as exc:
        if exc.errno not in {errno.ENOTSUP, errno.EPERM, errno.EXDEV, errno.ENOSYS}:
            raise
        raise OSError(f"目标文件系统不支持安全另存，请换用本地磁盘：{destination}") from exc


@contextmanager
def stage_docx(output, *inputs):
    destination = new_docx_path(output, *inputs)
    destination.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(prefix=".thesis-", dir=destination.parent) as directory:
        staged = Path(directory) / destination.name
        yield staged
        _publish(staged, destination)
