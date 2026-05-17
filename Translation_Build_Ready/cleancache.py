import shutil
import win32com.client.gencache

genpy_dir = win32com.client.gencache.GetGeneratePath()
print(f"Lösche win32com gen_py Cache: {genpy_dir}")
shutil.rmtree(genpy_dir)
print("Cache wurde erfolgreich gelöscht.")
