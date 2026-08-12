import os
import uuid

from werkzeug.utils import secure_filename


def allowed_file(filename, extensions):
    return "." in filename and filename.rsplit(".", 1)[1].lower() in extensions


def save_upload(file_storage, upload_folder):
    filename = secure_filename(file_storage.filename)
    ext = filename.rsplit(".", 1)[1].lower()
    unique_name = f"{uuid.uuid4().hex}.{ext}"
    path = os.path.join(upload_folder, unique_name)
    file_storage.save(path)
    return path


def output_path_for(upload_path, output_folder, ext):
    base = os.path.splitext(os.path.basename(upload_path))[0]
    return os.path.join(output_folder, f"{base}.{ext}")


def unique_download_name(original_filename, ext):
    base = os.path.splitext(secure_filename(original_filename))[0] or "converted"
    suffix = uuid.uuid4().hex[:8]
    return f"{base}_{suffix}.{ext}"
