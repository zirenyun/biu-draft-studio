"""Structured Methods & Procedures builder (keyless deterministic parser + optional BYOK LLM structurer)."""

from __future__ import annotations

import io
import json
import re
from pathlib import Path
from typing import Any

import pymupdf
from docx import Document
from docxtpl import RichText

from .llm_client import LLMConfig, generate_text
from .vision_ocr import _call_vision_llm, _prepare_jpeg_base64, analyze_image_quality

ITALIC_SCIENTIFIC_TERMS: tuple[str, ...] = tuple(
    sorted(
        [
            "Munsell Soil Color Chart",
            "undisturbed soil sample",
            "hydraulic conductivity",
            "irreversible drying",
            "particle density",
            "soil porosity",
            "soil structure",
            "soil texture",
            "field capacity",
            "bulk density",
            "ring sample",
            "von Post",
            "slaking",
            "in situ",
            "ex situ",
            "Munsell",
            "Stokes",
        ],
        key=len,
        reverse=True,
    )
)

DEFAULT_FISTAN_BAHAN: list[str] = [
    "Tanah mineral bertekstur kasar (sampel tanah utuh dan terganggu)",
    "Tanah mineral bertekstur sedang/halus (sampel tanah utuh dan terganggu)",
    "Tanah gambut (sampel tanah utuh dan terganggu)",
    "Akuades (air suling) dan air dalam botol semprot",
    "Larutan hidrogen peroksida (H2O2) 30%",
    "Sodium pyrophosphate (Na4P2O7.10H2O) dan larutan Na-pirofosfat jenuh serta 4%",
    "Larutan asam klorida (HCl) 2 N",
    "Larutan peptisator (pendispersi)",
    "Kertas label dan kantong plastik sampel",
]

DEFAULT_FISTAN_ALAT: list[str] = [
    "Box atau kaleng sampel",
    "Bor tanah, cangkul, sekop, parang, pisau tajam, palu, dan balok kayu penekan",
    "Ring sampel kuningan",
    "Buku Munsell Soil Color Chart, lup (kaca pembesar), dan penetrometer",
    "Spidol tahan air dan termometer ruangan",
    "Neraca analitik dan timbangan teknis",
    "Labu ukur 100 ml (piknometer)",
    "Gelas piala 100 ml, 250 ml, dan 1.000 ml serta gelas ukur",
    "Botol timbang, cawan petri, cawan pengocok, dan botol semprot",
    "Oven pengering 105 °C, eksikator, plat penangas, dan nampan aluminium",
    "Bak perendaman, corong, tabung reaksi, dan silinder sedimentasi 1.000 ml",
    "Pipet volume 20 ml, ayakan 50 µm, dan saringan 0,16 mm (100 mesh)",
    "Alat penetapan permeabilitas (permeameter)",
    "Alat penetapan kemantapan agregat Sekara dan Brunner",
    "Tabung suntik modifikasi, kertas tapis (1 x 5 cm), dan kertas isap (tisu)",
]

DEFAULT_FISTAN_PROSEDUR: list[dict[str, Any]] = [
    {
        "heading": "Prosedur kerja lapangan",
        "intro": "Pengambilan contoh tanah tak terusik dan terusik serta pengamatan profil di lapangan dilaksanakan dengan tahapan sebagai berikut:",
        "steps": [
            "Ring sampel dibersihkan dari kotoran atau karat, diukur diameternya, dan ditimbang massa kosongnya.",
            "Permukaan lokasi pengambilan sampel dibersihkan dari serasah dan akar besar, lalu ring sampel diletakkan tegak lurus di atas permukaan tanah dan ditekan perlahan menggunakan balok kayu.",
            "Sisipkan ring cadangan di atas ring pertama agar ring sampel masuk sepenuhnya ke dalam tanah tanpa memadatkan contoh tanah di dalamnya.",
            "Gali tanah di sekeliling ring dengan sekop secara hati-hati, angkat ring berisi tanah, lalu ratakan kedua ujung permukaan tanah dengan pisau tajam hingga sejajar tepi ring.",
            "Tutup kedua ujung ring dengan penutup plastik, beri label identitas menggunakan spidol tahan air, dan simpan dalam box sampel; contoh tanah terusik turut diambil ke dalam kantong plastik berlabel.",
            "Amati dan catat warna tanah menggunakan buku Munsell Soil Color Chart, tekstur lapang, struktur, konsistensi, jeluk efektif, serta uji perasan skala von Post khusus pada tanah gambut.",
        ],
    },
    {
        "heading": "Prosedur kerja analisis penetapan kerapatan partikel tanah (particle density)",
        "intro": "",
        "steps": [
            "Labu ukur 100 ml yang bersih dan kering ditimbang (m0).",
            "Labu ukur diisi dengan akuades sampai tanda garis batas, bagian luar yang basah dikeringkan dengan tisu, lalu ditimbang kembali (m1).",
            "Sebanyak ±10 g contoh tanah kering oven (atau tanah kering udara yang diketahui kadar airnya) ditimbang (ms), dimasukkan ke dalam labu ukur lain yang berisi sebagian akuades, lalu dididihkan perlahan untuk mengeluarkan udara terperangkap, didinginkan, ditera sampai tanda garis, dikeringkan bagian luarnya, dan ditimbang (m2).",
        ],
    },
    {
        "heading": "Prosedur kerja analisis penetapan kerapatan isi tanah (bulk density)",
        "intro": "",
        "steps": [
            "Ring sampel dibersihkan, penampang dalam (diameter) dan tinggi ring diukur masing-masing sebanyak lima kali menggunakan jangka sorong untuk menghitung volume ring (V).",
            "Timbang massa ring kosong (mr), kemudian contoh tanah utuh diambil pada kedalaman yang dikehendaki menggunakan ring sampel.",
            "Ratakan kedua permukaan tanah sejajar bibir ring, bersihkan bagian luar ring, keringkan dalam oven pada suhu 105 °C hingga bobot konstan (mt), lalu hitung kerapatan isi (BD = (mt - mr) / V).",
        ],
    },
    {
        "heading": "Prosedur kerja analisis penetapan porositas tanah",
        "intro": "",
        "steps": [
            "Gunakan nilai kerapatan isi tanah (bulk density, BD) yang diperoleh dari penetapan metode ring sampel pada satuan g/cm3.",
            "Gunakan nilai kerapatan partikel tanah (particle density, PD) yang diperoleh dari penetapan metode piknometer/labu ukur pada satuan g/cm3.",
            "Hitung persentase ruang pori total tanah menggunakan rumus: Porositas Total (%) = (1 - (BD / PD)) x 100%, kemudian klasifikasikan kondisi aerasi tanahnya.",
        ],
    },
    {
        "heading": "Prosedur kerja analisis penetapan kadar air tanah kapasitas lapang",
        "intro": "",
        "steps": [
            "Siapkan botol timbang yang bersih dan kering, kemudian timbang massa kosongnya (b0).",
            "Masukkan contoh tanah pada kondisi kapasitas lapang (hasil penjenuhan dan penirisan selama 48 jam atau kesetimbangan hisapan -33 kPa) ke dalam botol timbang lalu timbang massa basahnya (b1).",
            "Keringkan sampel di dalam oven bersuhu 105 °C selama 24 jam hingga bobot konstan, dinginkan dalam eksikator, timbang kembali (b2), lalu hitung kadar air gravimetrik = ((b1 - b2) / (b2 - b0)) x 100%.",
        ],
    },
    {
        "heading": "Prosedur kerja analisis tekstur dengan metode pipet",
        "intro": "",
        "steps": [
            "Timbang ±10 g tanah lolos ayakan 2 mm, tambahkan H2O2 30% di atas plat penangas untuk mendestruksi bahan organik serta HCl 2 N bila mengandung karbonat, lalu cuci hingga bebas asam.",
            "Tambahkan larutan peptisator (Na4P2O7 4%), kocok mekanis, lalu pisahkan fraksi pasir melalui ayakan 50 µm, keringkan di oven 105 °C, dan timbang berat fraksi pasir.",
            "Pindahkan suspensi debu dan liat ke dalam silinder sedimentasi 1.000 ml, encerkan hingga tanda tera, aduk merata, lalu lakukan pemipetan 20 ml pada kedalaman dan waktu pengendapan sesuai hukum Stokes dan suhu ruangan.",
            "Keringkan hasil pipetan di oven pada suhu 105 °C hingga bobot konstan, dinginkan di eksikator, timbang berat fraksi debu dan liat, lalu tentukan kelas tekstur pada segitiga tekstur USDA.",
        ],
    },
    {
        "heading": "Prosedur kerja analisis penetapan hantaran hidrolik tanah dalam keadaan jenuh",
        "intro": "",
        "steps": [
            "Jenuhkan contoh tanah utuh di dalam ring sampel dengan merendamnya di dalam bak perendaman secara bertahap hingga seluruh pori tanah terisi air.",
            "Pasang ring sampel pada alat permeameter (constant head atau falling head sesuai jenis tanah) dan pertahankan tinggi muka air konstan di atas permukaan contoh tanah.",
            "Tampung volume air perkolasi (Q) pada selang waktu tertentu (t), catat tinggi kolom air (L + h) dan luas penampang ring (A), lalu hitung hantaran hidrolik jenuh (Ks).",
        ],
    },
    {
        "heading": "Prosedur kerja analisis penetapan kemantapan agregat tanah dengan metode elutriasi (Sekara dan Brunner)",
        "intro": "",
        "steps": [
            "Siapkan agregat tanah kering udara berdiameter 1–2 mm atau sesuai fraksi uji, timbang berat awalnya (A gram).",
            "Masukkan agregat ke dalam rangkaian alat elutriasi Sekara dan Brunner dan alirkan air dengan debit terkendali untuk memisahkan fraksi agregat yang tahan terhadap penguraian aliran air.",
            "Kumpulkan fraksi tanah tertinggal di atas saringan, keringkan pada suhu 105 °C hingga bobot konstan, timbang beserta koreksi pasir primer (B gram), lalu hitung persentase agregat mantap air.",
        ],
    },
    {
        "heading": "Prosedur kerja analisis penetapan kemantapan agregat tanah dengan metode Emerson",
        "intro": "",
        "steps": [
            "Sediakan 2–3 agregat tanah kering udara berukuran sekitar 3–5 mm.",
            "Isi gelas piala 100 ml dengan 50 ml akuades, masukkan satu agregat secara perlahan, diamkan tanpa digoyang selama 2 jam, dan amati gejala slaking maupun dispersinya.",
            "Klasifikasikan kelas dispersi/stabilitas agregat Emerson (Kelas 1 hingga Kelas 8) berdasarkan uji lanjutan pencetakan remas (remoulding) pada kadar air kapasitas lapang dan suspensi 1:5.",
        ],
    },
    {
        "heading": "Prosedur kerja analisis penetapan tingkat dekomposisi tanah organik",
        "intro": "",
        "steps": [
            "Usahakan suhu ruangan berada di sekitar 21 °C, isi setengah cawan dengan contoh tanah gambut segar, lalu tambahkan 5 tetes larutan jenuh Na-pirofosfat dan aduk merata secara bertahap.",
            "Celupkan secarik kertas tapis berukuran 1 x 5 cm ke dalam campuran hingga larutan merambat ±1,25 cm, angkat, dan biarkan mengering hingga kilat air hilang.",
            "Cocokkan warna pada bagian tengah kertas tapis menggunakan buku warna Munsell pada halaman 10YR untuk menghitung Indeks Pirofosfat (IP = Value - Chroma) guna menentukan kelas fibrik (IP >= 5), hemik (IP 4), atau saprik (IP <= 3).",
        ],
    },
    {
        "heading": "Prosedur kerja analisis penetapan kadar serat tanah organik",
        "intro": "",
        "steps": [
            "Isikan contoh tanah organik secara merata ke dalam tabung suntik yang telah dibelah dua memanjang, tekan toraknya perlahan hingga seluruh udara keluar tanpa memeras air berlebih, lalu catat volume awalnya.",
            "Pindahkan sampel ke atas saringan 0,16 mm (100 mesh), cuci di bawah air mengalir sampai air cucian jernih, isap air berlebih dengan tisu, kembalikan ke tabung suntik, dan catat volumenya sebagai kadar serat utuh.",
            "Cuci kembali sampel di atas saringan sambil digosok perlahan di antara ibu jari dan jari telunjuk hingga cucian jernih, ukur kembali volumenya sebagai kadar serat gosok, dan klasifikasikan tingkat kematangan gambutnya.",
        ],
    },
]


def build_heading_richtext(heading: str) -> RichText:
    """Render bold SubSubHeading text with automatic italics on scientific/foreign terms."""
    rt = RichText()
    clean = " ".join((heading or "").split()).strip()
    if not clean:
        return rt
    pattern = re.compile(
        r"(" + "|".join(re.escape(term) for term in ITALIC_SCIENTIFIC_TERMS) + r")",
        re.IGNORECASE,
    )
    parts = pattern.split(clean)
    for part in parts:
        if not part:
            continue
        is_italic = bool(pattern.fullmatch(part))
        rt.add(part, font="Times New Roman", size=24, bold=True, italic=is_italic)
    return rt


def _clean_noise_lines(text: str) -> list[str]:
    """Strip markdown image/table clutter, orphan captions, and normalize whitespace."""
    cleaned: list[str] = []
    for raw_line in (text or "").replace("\r\n", "\n").splitlines():
        line = raw_line.strip()
        if not line:
            cleaned.append("")
            continue
        # Remove markdown images and HTML image tags
        line = re.sub(r"!\[[^\]]*\]\([^\)]*\)", "", line).strip()
        line = re.sub(r"<[^>]+>", "", line).strip()
        if not line:
            continue
        # Drop pure markdown table divider / border lines or stray pipes
        if re.fullmatch(r"[\|\-\:\s\=\_\+]+", line):
            continue
        if line.startswith("|") and line.endswith("|"):
            inner = line.strip("|").strip()
            if not inner or re.fullmatch(r"[\-\:\s\|]+", inner):
                continue
            line = " ".join(part.strip() for part in inner.split("|") if part.strip())
        # Drop orphaned figure/table caption lines imported from student Word docs
        if re.match(r"^(Gambar|Tabel)\s+\d+[\.\:\s]", line, re.IGNORECASE) and len(line) < 140:
            continue
        # Collapse duplicate numbering like "1. 1. Ring..." -> "1. Ring..."
        line = re.sub(r"^(\d+[\.\)])\s+\d+[\.\)]\s+", r"\1 ", line)
        cleaned.append(" ".join(line.split()))
    return cleaned


def _strip_list_prefix(line: str) -> str:
    """Remove leading numbering/bullet markers such as '1.', '1)', '-', '*', or '•'."""
    s = line.strip()
    s = re.sub(r"^(?:\d+[\.\)]|[a-zA-Z][\.\)])\s*", "", s)
    s = re.sub(r"^(?:\d+[\.\)])\s*", "", s)
    s = re.sub(r"^[•\-\*▪◦●○]+\s*", "", s)
    return s.strip()


def parse_list_items(raw_text: str) -> list[str]:
    """Parse user-entered Bahan or Alat text (lines, numbered list, bullets, or comma/semicolon list)."""
    lines = [ln for ln in _clean_noise_lines(raw_text) if ln]
    if not lines:
        return []
    if len(lines) == 1 and (";" in lines[0] or (lines[0].count(",") >= 2 and len(lines[0]) > 35)):
        sep = ";" if ";" in lines[0] else ","
        candidates = [_strip_list_prefix(chunk) for chunk in lines[0].split(sep)]
    else:
        candidates = []
        for ln in lines:
            if re.match(r"^(Bahan|Alat)\s*(yang digunakan.*)?[:\.]?$", ln, re.IGNORECASE):
                continue
            candidates.append(_strip_list_prefix(ln))

    items: list[str] = []
    seen: set[str] = set()
    for item in candidates:
        item_clean = item.rstrip(";").strip()
        if not item_clean:
            continue
        key = item_clean.lower()
        if key not in seen:
            seen.add(key)
            items.append(item_clean)
    return items


def _is_intro_line(line: str) -> bool:
    low = line.lower().strip()
    if line.endswith(":") and not re.match(r"^\d+[\.\)]", line):
        return True
    if any(
        phrase in low
        for phrase in (
            "adalah sebagai berikut",
            "adalah :",
            "sebagai berikut",
            "cara kerja ",
            "adapun cara ",
            "dapat dipermudah dengan mengacu pada",
        )
    ):
        return True
    return False


def _is_procedure_heading(line: str) -> bool:
    s = line.strip()
    if not s or len(s) > 135:
        return False
    if s.startswith("#"):
        return True
    if re.match(r"^\d+[\.\)]\s+", s):
        return False
    if s.endswith(".") and len(s.split()) > 10:
        return False
    low = s.lower()
    if _is_intro_line(s):
        return False
    if low.startswith(
        (
            "prosedur ",
            "penetapan ",
            "analisis ",
            "analisa ",
            "pengamatan ",
        )
    ):
        return True
    if s.endswith(":") and len(s.split()) <= 10:
        return True
    return False


def _split_combined_methods_dump(raw_text: str) -> dict[str, str]:
    """Allow pasting an entire BAHAN DAN METODE block and split Bahan/Alat/Waktu/Prosedur automatically."""
    lines = _clean_noise_lines(raw_text)
    has_markers = any(
        re.match(r"^(?:#+\s*)?(BAHAN DAN METODE|Bahan dan Alat|Waktu dan Tempat|Prosedur Kerja)\b", ln, re.IGNORECASE)
        for ln in lines
        if ln
    )
    if not has_markers:
        return {"prosedur": raw_text}

    buckets: dict[str, list[str]] = {"bahan": [], "alat": [], "waktu": [], "prosedur": []}
    current = "prosedur"
    for ln in lines:
        if not ln:
            buckets[current].append("")
            continue
        bare = ln.lstrip("#").strip()
        if re.fullmatch(r"(?:BAHAN DAN METODE|Bahan dan Alat)", bare, re.IGNORECASE):
            continue
        if re.fullmatch(r"Bahan", bare, re.IGNORECASE):
            current = "bahan"
            continue
        if re.fullmatch(r"Alat", bare, re.IGNORECASE):
            current = "alat"
            continue
        if re.fullmatch(r"Waktu dan Tempat", bare, re.IGNORECASE):
            current = "waktu"
            continue
        if re.fullmatch(r"Prosedur Kerja", bare, re.IGNORECASE):
            current = "prosedur"
            continue
        buckets[current].append(ln)

    return {k: "\n".join(v).strip() for k, v in buckets.items()}


def parse_prosedur_sections(raw_text: str) -> list[dict[str, Any]]:
    """Deterministically parse custom Prosedur Kerja into structured headings, optional intro, and numbered steps."""
    lines = _clean_noise_lines(raw_text)
    sections: list[dict[str, Any]] = []
    cur: dict[str, Any] | None = None

    for ln in lines:
        if not ln:
            continue
        bare = ln.lstrip("#").strip()
        if re.fullmatch(r"Prosedur Kerja", bare, re.IGNORECASE):
            continue

        if _is_procedure_heading(ln):
            if cur is not None and (cur["steps"] or cur["intro"]):
                sections.append(cur)
            heading_txt = bare.rstrip(":").strip()
            if heading_txt:
                heading_txt = heading_txt[0].upper() + heading_txt[1:]
            cur = {"heading": heading_txt, "intro": "", "steps": []}
            continue

        if cur is None:
            cur = {"heading": "Prosedur Kerja Praktikum", "intro": "", "steps": []}

        if _is_intro_line(ln) and not cur["steps"]:
            intro_clean = _strip_list_prefix(ln)
            cur["intro"] = f"{cur['intro']} {intro_clean}".strip() if cur["intro"] else intro_clean
            continue

        step_clean = _strip_list_prefix(ln)
        if not step_clean:
            continue
        # Remove meaningless placeholder-only steps such as "......"
        if re.fullmatch(r"[\.\s…]+", step_clean):
            continue
        cur["steps"].append(step_clean)

    if cur is not None and (cur["steps"] or cur["intro"]):
        sections.append(cur)

    # Guarantee every section has at least one non-empty step so template renders numbered list cleanly
    normalized: list[dict[str, Any]] = []
    for sec in sections:
        steps = [s for s in sec["steps"] if s]
        intro = sec.get("intro", "").strip()
        if not steps and intro:
            steps = [intro]
            intro = ""
        if steps:
            normalized.append(
                {
                    "heading": sec["heading"],
                    "intro": intro,
                    "steps": steps,
                    "heading_rich": build_heading_richtext(sec["heading"]),
                }
            )
    return normalized


def parse_waktu_tempat(raw_text: str, default_lapangan: str, default_lab: str) -> tuple[str, str]:
    """Split custom Waktu & Tempat text into lapangan & laboratorium sentences."""
    lines = [ln for ln in _clean_noise_lines(raw_text) if ln]
    if not lines:
        return default_lapangan, default_lab
    if len(lines) == 1:
        return lines[0], default_lab
    return lines[0], " ".join(lines[1:])


def parse_custom_methods_text(
    *,
    bahan_text: str = "",
    alat_text: str = "",
    prosedur_text: str = "",
    waktu_tempat_text: str = "",
    default_lapangan: str = "",
    default_lab: str = "",
) -> dict[str, Any]:
    """Deterministic (keyless) parser turning user raw Bahan/Alat/Waktu/Prosedur into template context."""
    split_dump = _split_combined_methods_dump(prosedur_text) if prosedur_text.strip() else {}
    eff_bahan_raw = bahan_text.strip() or split_dump.get("bahan", "")
    eff_alat_raw = alat_text.strip() or split_dump.get("alat", "")
    eff_waktu_raw = waktu_tempat_text.strip() or split_dump.get("waktu", "")
    eff_pros_raw = split_dump.get("prosedur", prosedur_text) if split_dump else prosedur_text

    bahan_list = parse_list_items(eff_bahan_raw) or list(DEFAULT_FISTAN_BAHAN)
    alat_list = parse_list_items(eff_alat_raw) or list(DEFAULT_FISTAN_ALAT)
    wt_lap, wt_lab = parse_waktu_tempat(eff_waktu_raw, default_lapangan, default_lab)

    if eff_pros_raw.strip():
        prosedur_sections = parse_prosedur_sections(eff_pros_raw)
    else:
        prosedur_sections = []
    if not prosedur_sections:
        prosedur_sections = [
            {**sec, "heading_rich": build_heading_richtext(sec["heading"])}
            for sec in DEFAULT_FISTAN_PROSEDUR
        ]

    return {
        "bahan_list": bahan_list,
        "alat_list": alat_list,
        "waktu_tempat_lapangan": wt_lap,
        "waktu_tempat_lab": wt_lab,
        "prosedur_sections": prosedur_sections,
        "prosedur_paragraphs": [
            f"{sec['heading']}: {' '.join(sec['steps'])}" for sec in prosedur_sections
        ],
    }


def _extract_json_object(raw: str) -> dict[str, Any]:
    txt = (raw or "").strip()
    if txt.startswith("```"):
        txt = re.sub(r"^```(?:json)?\s*", "", txt, flags=re.IGNORECASE)
        txt = re.sub(r"\s*```$", "", txt)
    start = txt.find("{")
    end = txt.rfind("}")
    if start >= 0 and end > start:
        txt = txt[start : end + 1]
    return json.loads(txt)


def structure_methods_with_llm(
    *,
    raw_bahan: str,
    raw_alat: str,
    raw_prosedur: str,
    raw_waktu: str,
    judul_laporan: str,
    llm_config: LLMConfig,
    baseline: dict[str, Any],
) -> dict[str, Any]:
    """Use BYOK LLM to strictly normalize user Bahan/Alat/Waktu/Prosedur into FISTAN schema."""
    system_prompt = (
        "Anda adalah asisten laboratorium Ilmu Tanah yang merapikan catatan Bahan, Alat, Waktu/Tempat, dan "
        "Prosedur Kerja menjadi JSON murni untuk laporan praktikum mahasiswa Indonesia. "
        "Gunakan bahasa penuntun praktikum yang ringkas, lugas, dan alami dalam bentuk kalimat pasif atau "
        "instruktif sederhana (misalnya 'Labu ukur 100 ml ditimbang kosong...' atau 'Timbang contoh tanah...'). "
        "Hindari bahasa promosi atau klise AI ('sangat krusial', 'tak tergantikan', 'tidak dapat dipungkiri', "
        "'secara optimal'), jangan memakai tanda pisah panjang ('—'), buang tag markdown gambar/tabel, "
        "dan jangan menuliskan nomor urut manual di awal setiap elemen array karena penomoran diatur template Word."
    )
    user_prompt = (
        f"Judul laporan: {judul_laporan}\n"
        f"Rapikan input user di bawah ini menjadi objek JSON valid dengan skema PERSIS berikut:\n"
        "{\n"
        '  "bahan_list": ["item bahan tanpa nomor awalan", ...],\n'
        '  "alat_list": ["item alat tanpa nomor awalan", ...],\n'
        '  "waktu_tempat_lapangan": "1 kalimat formal tempat & waktu lapangan",\n'
        '  "waktu_tempat_lab": "1 kalimat formal tempat & waktu laboratorium",\n'
        '  "prosedur_sections": [\n'
        '    {\n'
        '      "heading": "Prosedur kerja ... (sertakan istilah Inggris dalam kurung bila relevan, mis. particle density)",\n'
        '      "intro": "Kalimat pengantar singkat opsional atau string kosong",\n'
        '      "steps": ["Langkah 1 ringkas dan lugas tanpa angka awalan", "Langkah 2 tanpa angka awalan"]\n'
        "    }\n"
        "  ]\n"
        "}\n\n"
        "Aturan ketat:\n"
        "1. Perbaiki salah ketik (typo), singkatan kasar (yg/dg/pd), angka duplikat (1. 1.), dan buang artefak gambar/tabel.\n"
        "2. Tulis tiap langkah kerja secara singkat, jelas, dan langsung ke tindakan praktikum (gaya buku penuntun praktikum mahasiswa, pasif/instruktif sederhana, tanpa kalimat bertele-tele atau kata hiperbolis).\n"
        "3. Pertahankan seluruh detail ilmiah, angka, satuan, rumus, dan urutan percobaan dari input pengguna.\n"
        "4. Jika salah satu bagian kosong dari pengguna, pertahankan isi default/baseline yang diberikan.\n\n"
        f"--- INPUT BAHAN ---\n{raw_bahan.strip() or '(gunakan baseline)'}\n\n"
        f"--- INPUT ALAT ---\n{raw_alat.strip() or '(gunakan baseline)'}\n\n"
        f"--- INPUT WAKTU & TEMPAT ---\n{raw_waktu.strip() or '(gunakan baseline)'}\n\n"
        f"--- INPUT PROSEDUR KERJA ---\n{raw_prosedur.strip() or '(gunakan baseline)'}\n\n"
        "Keluarkan HANYA JSON valid."
    )
    raw_reply = generate_text(
        prompt=user_prompt,
        system_prompt=system_prompt,
        config=llm_config,
        max_tokens=4096,
        temperature=0.2,
    )
    parsed = _extract_json_object(raw_reply)

    bahan_list = [
        _strip_list_prefix(str(x))
        for x in (parsed.get("bahan_list") or [])
        if str(x).strip()
    ] or baseline["bahan_list"]

    alat_list = [
        _strip_list_prefix(str(x))
        for x in (parsed.get("alat_list") or [])
        if str(x).strip()
    ] or baseline["alat_list"]

    wt_lap = str(parsed.get("waktu_tempat_lapangan") or "").strip() or baseline["waktu_tempat_lapangan"]
    wt_lab = str(parsed.get("waktu_tempat_lab") or "").strip() or baseline["waktu_tempat_lab"]

    raw_secs = parsed.get("prosedur_sections") or []
    prosedur_sections: list[dict[str, Any]] = []
    if isinstance(raw_secs, list):
        for sec in raw_secs:
            if not isinstance(sec, dict):
                continue
            heading = str(sec.get("heading") or "").strip()
            intro = str(sec.get("intro") or "").strip()
            steps = [
                _strip_list_prefix(str(st))
                for st in (sec.get("steps") or [])
                if _strip_list_prefix(str(st))
            ]
            if heading and steps:
                prosedur_sections.append(
                    {
                        "heading": heading,
                        "intro": intro,
                        "steps": steps,
                        "heading_rich": build_heading_richtext(heading),
                    }
                )
    if not prosedur_sections:
        prosedur_sections = baseline["prosedur_sections"]

    return {
        "bahan_list": bahan_list,
        "alat_list": alat_list,
        "waktu_tempat_lapangan": wt_lap,
        "waktu_tempat_lab": wt_lab,
        "prosedur_sections": prosedur_sections,
        "prosedur_paragraphs": [
            f"{sec['heading']}: {' '.join(sec['steps'])}" for sec in prosedur_sections
        ],
    }


def build_methods_context(
    *,
    bahan_custom: str = "",
    alat_custom: str = "",
    prosedur_custom: str = "",
    waktu_tempat_custom: str = "",
    lokasi_lapangan: str = "Cindai Alus, Sukamaju, dan Lahan Percobaan Faperta ULM",
    lokasi_lab: str = "Laboratorium Fisika, Kimia dan Biologi Jurusan Tanah Faperta ULM Banjarbaru",
    judul_laporan: str = "",
    llm_config: LLMConfig | None = None,
) -> dict[str, Any]:
    """Build strictly formatted Bahan, Alat, Waktu/Tempat, and Prosedur Kerja (with or without BYOK LLM)."""
    default_lap = f"Praktikum lapangan dilaksanakan di {lokasi_lapangan}."
    default_lab = f"Praktikum laboratorium dilaksanakan di {lokasi_lab}."

    baseline = parse_custom_methods_text(
        bahan_text=bahan_custom,
        alat_text=alat_custom,
        prosedur_text=prosedur_custom,
        waktu_tempat_text=waktu_tempat_custom,
        default_lapangan=default_lap,
        default_lab=default_lab,
    )

    has_custom = any(
        x.strip() for x in (bahan_custom, alat_custom, prosedur_custom, waktu_tempat_custom)
    )
    if not has_custom:
        return baseline

    if llm_config and llm_config.provider != "fallback" and llm_config.api_key:
        try:
            return structure_methods_with_llm(
                raw_bahan=bahan_custom,
                raw_alat=alat_custom,
                raw_prosedur=prosedur_custom,
                raw_waktu=waktu_tempat_custom,
                judul_laporan=judul_laporan,
                llm_config=llm_config,
                baseline=baseline,
            )
        except Exception:
            return baseline

    return baseline


def _extract_text_from_docx_bytes(file_bytes: bytes) -> str:
    doc = Document(io.BytesIO(file_bytes))
    lines = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    if len("\n".join(lines)) < 40 and doc.tables:
        for tbl in doc.tables:
            for row in tbl.rows:
                row_txt = " | ".join(c.text.strip() for c in row.cells if c.text.strip())
                if row_txt:
                    lines.append(row_txt)
    return "\n".join(lines).strip()


def _extract_text_from_pdf_bytes(file_bytes: bytes) -> tuple[str, list[bytes]]:
    pages_text: list[str] = []
    page_images: list[bytes] = []
    with pymupdf.open(stream=file_bytes, filetype="pdf") as pdf_doc:
        for page in pdf_doc:
            txt = (page.get_text("text") or "").strip()
            if txt:
                pages_text.append(txt)
        joined = "\n".join(pages_text).strip()
        if len(joined) < 30:
            for idx in range(min(3, len(pdf_doc))):
                pix = pdf_doc[idx].get_pixmap(dpi=150)
                page_images.append(pix.tobytes("png"))
    return joined, page_images


def _format_prosedur_for_textarea(prosedur_sections: list[dict[str, Any]]) -> str:
    blocks: list[str] = []
    for sec in prosedur_sections:
        parts = [sec["heading"]]
        if sec.get("intro"):
            parts.append(sec["intro"])
        for idx, step in enumerate(sec.get("steps") or [], start=1):
            parts.append(f"{idx}. {step}")
        blocks.append("\n".join(parts))
    return "\n\n".join(blocks).strip()


def extract_methods_from_upload(
    *,
    filename: str,
    file_bytes: bytes,
    llm_config: LLMConfig | None = None,
    judul_laporan: str = "",
) -> dict[str, Any]:
    """Read Bahan, Alat, Waktu & Tempat, and Prosedur Kerja from .docx, .pdf, or image upload."""
    ext = Path(filename or "").suffix.lower()
    raw_text = ""
    clarity_score: float | None = None
    blur_warning = False
    mode = "docx"
    notes = ""

    vision_prompt = (
        "Transkripsikan seluruh isi Bahan, Alat, Waktu dan Tempat, serta Prosedur Kerja dari gambar/dokumen "
        "praktikum ini ke dalam teks terstruktur Bahasa Indonesia yang rapi.\n"
        "Gunakan bagian berjudul persis bila ada:\n"
        "Bahan\n- item...\n\nAlat\n- item...\n\nWaktu dan Tempat\n...\n\nProsedur Kerja\n"
        "Prosedur kerja <nama percobaan>\n1. langkah...\n2. langkah...\n"
        "Perbaiki typo ringan yang jelas namun jangan mengarang langkah yang tidak tertulis di gambar."
    )

    if ext == ".docx":
        raw_text = _extract_text_from_docx_bytes(file_bytes)
        mode = "docx"
        notes = "File .docx berhasil dibaca langsung."
    elif ext == ".pdf":
        raw_text, page_images = _extract_text_from_pdf_bytes(file_bytes)
        if raw_text and len(raw_text.strip()) >= 30:
            mode = "pdf_text"
            notes = "Teks PDF berhasil diekstrak langsung."
        elif page_images and llm_config and llm_config.provider != "fallback" and llm_config.api_key:
            transcribed_pages: list[str] = []
            for img_bytes in page_images:
                img_b64 = _prepare_jpeg_base64(img_bytes)
                transcribed_pages.append(_call_vision_llm(img_b64, llm_config, prompt=vision_prompt))
            raw_text = "\n\n".join(p for p in transcribed_pages if p.strip()).strip()
            mode = "pdf_vision"
            notes = f"PDF scan dibaca melalui Vision OCR ({llm_config.provider})."
        else:
            return {
                "ok": False,
                "mode": "pdf_needs_key",
                "clarity_score": None,
                "blur_warning": False,
                "bahan_text": "",
                "alat_text": "",
                "waktu_tempat_text": "",
                "prosedur_text": "",
                "prosedur_sections_count": 0,
                "notes": "PDF ini berupa gambar hasil scan (tanpa teks tertanam). Tempel Gemini API Key di Pengaturan Lanjutan untuk membacanya otomatis, atau unggah PDF teks / .docx.",
            }
    elif ext in {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff"}:
        q = analyze_image_quality(file_bytes)
        clarity_score = float(q["clarity_score"])
        blur_warning = bool(q["blur_warning"])
        if llm_config and llm_config.provider != "fallback" and llm_config.api_key:
            img_b64 = _prepare_jpeg_base64(file_bytes)
            raw_text = _call_vision_llm(img_b64, llm_config, prompt=vision_prompt)
            mode = "image_vision"
            notes = f"Foto metode dibaca via Vision ({llm_config.provider}), skor kejelasan {clarity_score}%."
        else:
            return {
                "ok": False,
                "mode": "image_needs_key",
                "clarity_score": clarity_score,
                "blur_warning": blur_warning,
                "bahan_text": "",
                "alat_text": "",
                "waktu_tempat_text": "",
                "prosedur_text": "",
                "prosedur_sections_count": 0,
                "notes": f"Kejelasan foto: {clarity_score}%. Pembacaan foto/gambar membutuhkan Gemini API Key pribadi (BYOK) di Pengaturan Lanjutan, sedangkan file .docx dan .pdf teks dapat dibaca tanpa API key.",
            }
    else:
        raise ValueError("Format file metode harus .docx, .pdf, atau gambar (.png/.jpg/.webp).")

    if not raw_text.strip():
        raise ValueError("Tidak ada teks metode yang dapat diekstrak dari file.")

    ctx = build_methods_context(
        prosedur_custom=raw_text,
        judul_laporan=judul_laporan,
        llm_config=llm_config,
    )
    return {
        "ok": True,
        "mode": mode,
        "clarity_score": clarity_score,
        "blur_warning": blur_warning,
        "bahan_text": "\n".join(ctx["bahan_list"]),
        "alat_text": "\n".join(ctx["alat_list"]),
        "waktu_tempat_text": f"{ctx['waktu_tempat_lapangan']}\n{ctx['waktu_tempat_lab']}".strip(),
        "prosedur_text": _format_prosedur_for_textarea(ctx["prosedur_sections"]),
        "prosedur_sections_count": len(ctx["prosedur_sections"]),
        "notes": notes,
        "methods_context": ctx,
    }
