# KARMARINE Is Giris Otomasyonu

Bu proje Windows uzerinde calisan Tkinter tabanli personel evrak otomasyonudur.

## Lokal Calistirma

```powershell
python -m pip install -r requirements.txt
python karmarine_oto.py
```

## EXE Build (Lokal)

```powershell
pyinstaller --noconfirm --clean KarmarinePersonel.spec
```

Uretilen dosya: `dist/KarmarinePersonel.exe`

## GitHub Actions ile Tag -> Release EXE

Workflow: `.github/workflows/release-exe.yml`

Tag push edildiginde otomatik olarak:
1. Dependencies kurulur
2. PyInstaller ile exe build edilir
3. GitHub Release olusturulur
4. EXE release asset olarak yuklenir

Tag ornegi:

```powershell
git tag v1.0.0
git push origin v1.0.0
```

## Not

Repoya gereksiz dosyalar alinmaz. `build/`, `dist/`, `__pycache__/`, `*.log` vb. `.gitignore` ile disarida tutulur.
