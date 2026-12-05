---
description: Guardrail Drive D, standar Pure OOXML tanpa floating container, dan disiplin sitasi DOI live untuk biu-draft-studio.
---

# Aturan Workspace `biu-draft-studio`

1. **Proteksi Drive C**: Seluruh `.venv`, `.pip-cache`, `.tmp`, sampel, aset, template, dan output `.docx` wajib disimpan di `D:\tools\biu`. Saat menjalankan `pip`, selalu arahkan `PIP_CACHE_DIR=D:\tools\biu\.pip-cache`, `TEMP=D:\tools\biu\.tmp`, dan `TMP=D:\tools\biu\.tmp`.
2. **Standar Pure OOXML**: Setiap file `.docx` yang dihasilkan atau dimodifikasi wajib lolos audit `python biu.py verify <file.docx>` dengan `0` `<w:txbxContent>`, `0` `<wp:anchor>`, `0` `<v:shape>`, `0` `<w:framePr>`, ukuran A4 (`21.0 x 29.7 cm`), dan margin `4-3-3-3 cm`.
3. **Disiplin Sitasi Ilmiah Nyata**: Draf akademik tidak boleh mengarang referensi fiktif; seluruh sitasi wajib bersumber dari pipeline `OpenAlex + Crossref` dengan `verified_doi=True` dan sinkron 100% antara teks dan `DAFTAR PUSTAKA`.
4. **Verifikasi Sebelum Selesai**: Jalankan `D:\tools\biu\.venv\Scripts\pytest.exe -v` setelah perubahan kode.
