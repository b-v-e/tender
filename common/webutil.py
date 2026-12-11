# -*- coding: utf-8 -*-
"""Общие помощники веб-сервисов: безопасное имя загрузки, лимит размера, проверка HTTP Basic."""
import base64
import hmac
import os
import re

MAX_UPLOAD_MB = int(os.environ.get("MAX_UPLOAD_MB", "50"))
ALLOWED_EXT = (".xlsx", ".xlsm")


class UploadError(ValueError):
    pass


def safe_name(filename):
    """Имя файла без каталогов и служебных символов: никаких ../ и абсолютных путей."""
    name = os.path.basename((filename or "").replace("\\", "/")).strip()
    name = re.sub(r'[\x00-\x1f<>:"/\\|?*]', "_", name).lstrip(".")
    return (name or "file.xlsx")[:180]


async def save_upload(file, dest_dir, prefix):
    """Сохраняет UploadFile в dest_dir/<prefix>_<имя>, читая кусками и проверяя лимит размера.
    → (путь, безопасное имя). UploadError — если тип или размер не подходят."""
    name = safe_name(file.filename)
    if not name.lower().endswith(ALLOWED_EXT):
        raise UploadError("Нужен файл Excel (.xlsx или .xlsm).")
    path = os.path.join(dest_dir, f"{prefix}_{name}")
    limit = MAX_UPLOAD_MB * 1024 * 1024
    size = 0
    try:
        with open(path, "wb") as f:
            while True:
                chunk = await file.read(1024 * 1024)
                if not chunk:
                    break
                size += len(chunk)
                if size > limit:
                    raise UploadError(f"Файл больше {MAX_UPLOAD_MB} МБ.")
                f.write(chunk)
    except UploadError:
        os.remove(path)
        raise
    return path, name


def basic_ok(header, password):
    """Проверка заголовка Authorization: Basic (логин любой) за постоянное время."""
    if not header.startswith("Basic "):
        return False
    try:
        supplied = base64.b64decode(header[6:]).decode().split(":", 1)[1]
    except Exception:
        return False
    return hmac.compare_digest(supplied.encode(), password.encode())
