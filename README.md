---
title: BIU Draft Studio
emoji: 📄
colorFrom: green
colorTo: gray
sdk: docker
app_port: 7860
pinned: false
---

# BIU Draft Studio

Local-first & cloud-ready academic template deconstructor, live literature harvester (OpenAlex + Crossref), and BYOK `.docx` report auto-drafter.

## Core Capabilities

1. **PDF Pure Template Engine (`src/deconstructor/`)**
   - Audits PDF paper sizes, margins, typography hierarchy, embedded format callouts, and `Catatan Tambahan`.
   - Normalizes all sections to uniform **A4 (21.0 x 29.7 cm)** with **4-3-3-3 cm** margins.
   - Extracts inline logos (`<wp:inline>`) with zero floating containers (`0` `<w:txbxContent>`, `0` `<wp:anchor>`, `0` `<v:shape>`, `0` `<w:framePr>`).
   - Generates dual-mode native `.docx` templates (`*_HUMAN.docx` and `*_JINJA.docx`).

2. **Live Citation Engine (`src/citation_live/`)**
   - Searches **OpenAlex API** (reconstructing inverted-index abstracts) and verifies DOIs via **Crossref API** with zero API keys.
   - Enforces publication age window (default: last 10 years) and minimum DOI-verified sources (default: 5).
   - Formats in-text citations `(Penulis, Tahun)` and alphabetical Indonesian `DAFTAR PUSTAKA` with hanging indent and italicized journal titles, verifying 100% citation sync.

3. **Auto-Drafting Engine (`src/drafter/`)**
   - Supports BYOK LLM (`gemini` default, `openai`-compatible, `groq`) via browser session or `.env`, plus structured live-abstract synthesis fallback when no API key is provided.
   - Parses free-text or CSV `data_pengamatan` across all 14 FISTAN soil physics parameters (`BD`, `PD`, `Porositas`, `KA lapang`, `KA kapasitas lapang`, `Pasir/Debu/Liat`, `Ks`, `von Post`, `Kadar serat`, `Kadar abu/BO`, `DMR`, `Emerson`) into native tables and targeted discussion paragraphs.

---

## Quick Start (Lokal & Instant Share)

```powershell
# Jalankan Web Studio lokal (http://127.0.0.1:8080)
D:\tools\biu\.venv\Scripts\python.exe D:\tools\biu\biu.py serve

# Atau jalankan + buka Cloudflare Quick Tunnel untuk uji coba teman jarak jauh
.\start_share_local.ps1 -Passcode "tester123"
```

### Contoh Input `data_pengamatan` (Teks Bebas atau CSV)

Teks bebas:
```text
Tanah mineral kasar: BD 1.48, PD 2.65, Porositas 44.15, KA lapang 18.2, Kapasitas lapang 29.4, Pasir 68, Debu 20, Liat 12, Ks 8.4;
Tanah gambut: BD 0.22, PD 1.45, Porositas 84.83, KA lapang 210.5, Kapasitas lapang 265.0, von Post H4, Kadar serat 55, Kadar abu 8.5
```

Atau tempel / unggah `.csv`:
```csv
jenis_tanah,bd,pd,ka_lapang,ka_kapasitas_lapang,pasir,debu,liat,ks,von_post,kadar_serat
Tanah mineral kasar,1.48,2.65,18.2,29.4,68,20,12,8.4,,
Tanah gambut,0.22,1.45,210.5,265.0,,,,12.5,H4,55
```

---

## Deploy Gratis / Minimal Budget (GitHub + HF Spaces / Railway)

### Opsi 1: Hugging Face Spaces (Docker, Gratis Rp 0, 16 GB RAM)
1. Push repository ini ke GitHub (`templates_out/FORMAT_FISTAN_*`, `samples/FORMAT LAPORAN AKHIR FISTAN.pdf`, dan `assets/FORMAT_FISTAN_logo.jpeg` ikut tersimpan karena di-whitelist di `.gitignore`).
2. **Auto-deploy dari GitHub Actions (`.github/workflows/sync_hf_space.yml`)**: Tambahkan `HF_TOKEN` (Write token dari `huggingface.co/settings/tokens`) di GitHub Repo **Settings -> Secrets and variables -> Actions**, lalu jalankan workflow **Sync to Hugging Face Spaces** (atau push ke `main`).
3. **Atau deploy langsung via script**:
   ```powershell
   $env:HF_TOKEN = "hf_..."
   pip install huggingface_hub
   python scripts/deploy_hf_space.py
   ```
4. `Dockerfile` otomatis memakai user non-root UID 1000 dan port `7860`.
5. (Opsional) Tambahkan secret `APP_PASSCODE` di Space Settings (atau ikut otomatis tersinkron saat memakai `scripts/deploy_hf_space.py`).

### Opsi 2: Railway (`railway.toml`)
1. Hubungkan repo GitHub ke Railway.
2. `railway.toml` otomatis menjalankan `uvicorn src.web.app:app --host 0.0.0.0 --port $PORT` dengan healthcheck `/health`.
3. (Opsional) Set environment variable `APP_PASSCODE` di dashboard Railway.

---

## CLI & Verifikasi

```powershell
D:\tools\biu\.venv\Scripts\python.exe D:\tools\biu\biu.py deconstruct "D:\tools\biu\samples\FORMAT LAPORAN AKHIR FISTAN.pdf" --stem FORMAT_FISTAN
D:\tools\biu\.venv\Scripts\python.exe D:\tools\biu\biu.py harvest "soil bulk density, particle density, soil porosity"
D:\tools\biu\.venv\Scripts\python.exe D:\tools\biu\biu.py verify "D:\tools\biu\outputs\BENCHMARK_FISTAN_DRAFT.docx"
D:\tools\biu\.venv\Scripts\pytest.exe -v
```
