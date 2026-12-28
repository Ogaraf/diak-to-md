# `diak-to-md` — Akadálymentes diakonverter (PDF / PPTX / ODP → Markdown + LaTeX)

Helyi, OpenAI-kompatibilis Vision LLM szerverrel működő konverter, amely előadásdiákból (`PDF`, `PPT`, `PPTX`, `ODP`, képmappa) képernyőolvasó-barát (Orca / NVDA) Markdown + LaTeX jegyzetet készít — felhőbe való feltöltés nélkül.

## Főbb jellemzők (`v5.4`)

- **Tiszta címsor-hierarchia:** minden dia `## N. dia` címsorral kezdődik, a dián belüli címsorok `###` szinttől indulnak.
- **Képlet + szavas jelmagyarázat:** a LaTeX képletek alatt rövid jelmagyarázat szerepel (`--no-legend` kikapcsolja).
- **Részletes ábraleírás alapból:** diagramok, tengelyek, grafikonok szöveges leírása.
- **Mappafeldolgozás és folytathatóság:** megszakítás után ugyanaz a parancs a hiányzó diától folytatja; `diak-to-md-jelentes.txt` állapotfájl több fájlnál.
- **Adatvédelem:** a szervernek küldött opcionális fejlécek csak sorszámokat tartalmaznak, fájlnevet soha (`--no-batch-headers`).

## Opcionális környezeti változók

- `LLM_URL`: a szerver címe (alap: `http://127.0.0.1:8080`)
- `LLM_MODEL`: a használandó modell neve
- `LLM_TEXT_ONLY_MODELS`: vesszővel elválasztott lista a képet nem látó, kihagyandó modellekről

## Gyors használat

```bash
python3 src/diak_to_md.py demo.pptx
python3 src/diak_to_md.py demo.pptx demo.md 1 3
python3 src/diak_to_md.py demo-slides/ --recursive --outdir demo-notes/
python3 src/diak_to_md.py --batch demo-1.pptx demo-2.pptx
```

## Offline tesztek

```bash
python3 tests/test_diak_to_md.py
```

## Fejlesztési megjegyzés és AI-segítség

Nem vagyok akadálymentesítési szakember — a program hobbi-munka: régi otthoni GPU-n, helyben és adatvédetten konvertálni diákat képernyőolvasó-barát Markdownra. A fejlesztésben, tesztelésben és dokumentálásban AI-segítők működtek közre: **Google Antigravity (Gemini)**, **Claude** és **Grok**.

Bármilyen javaslatot, akadálymentesítési visszajelzést vagy pull requestet szívesen fogadok!

## Közreműködők

- [Ogaraf](https://github.com/Ogaraf)
- [Antigravity](https://github.com/antigravity-google-bot) (Google Antigravity / Gemini)
- [Claude](https://github.com/claude)
- [Grok](https://x.ai)
