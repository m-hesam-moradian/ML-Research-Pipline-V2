import os
import zipfile

zip_path = r'task/BMM-EI. No.219.zip'
folder_path = r'task/BMM-EI. No.219'

if os.path.exists(zip_path):
    os.remove(zip_path)

with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zipf:
    for root, dirs, files in os.walk(folder_path):
        for file in files:
            full_path = os.path.join(root, file)
            rel_path = os.path.relpath(full_path, folder_path)
            zipf.write(full_path, rel_path)

print(f"Successfully created {zip_path} ({os.path.getsize(zip_path)} bytes)")
