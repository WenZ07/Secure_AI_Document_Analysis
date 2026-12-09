# DocQuery – Bezpečná analýza dokumentů pomocí AI

Webová aplikace postavená v Pythonu a Streamlitu pro rychlé vyhledávání, porovnávání a extrakci informací z interních dokumentů (**PDF, Word, Excel, PowerPoint**) s přesnou citací zdrojů (název souboru, strana, list nebo snímek).

## Hlavní funkce
- **Podpora více formátů najednou:** `.pdf`, `.docx` (včetně tabulek), `.xlsx` (všechny listy) a `.pptx` (jednotlivé snímky).
- **Přesné citování zdrojů:** Systém odpovídá výhradně z nahraných dokumentů a u každého faktu uvádí zdroj (např. `[smlouva.pdf, str. 3]`, `[rozpocet.xlsx, list: Data]`).
- **Kontextová konverzace a rychlé analýzy:** Podpora navazujících dotazů, shrnutí jedním kliknutím, extrakce čísel/termínů a porovnání více dokumentů mezi sebou.
- **Export do čistého reportu:** Stažení celé analýzy do formátovaného `.txt` souboru bez Markdown značek.

## Bezpečnostní architektura (Defense in Depth)
Aplikace obsahuje několik vrstev ochrany proti běžným útokům na systémy zpracovávající soubory a LLM:
1. **Ochrana proti Zip Bomb (Decompression Bomb):** Kontrola hlaviček Office archivů před rozbalením – blokace souborů s rozbalenou velikostí nad 50 MB nebo kompresním poměrem vyšším než 100:1.
2. **Blokace maker a spustitelného kódu:** Automatické odmítnutí archivů obsahujících binární soubory a skripty (`.bin`, `.exe`, `.vbs`, `.js`, `.ps1` atd.).
3. **Ochrana proti Prompt Injection & XML Tag Breakout:** Oddělení systémových instrukcí (`system_instruction`) od dat z dokumentů v XML značkách `<untrusted_documents>` s escapováním ostrých závorek (`<`, `>`).
4. **Limity zdrojů (DoS prevence):** Omezení velikosti souborů (15 MB), počtu stran PDF (100 stran), řádků v Excelu a celkové délky kontextu.

## Lokální spuštění

1. **Naklonuj repozitář:**
   ```bash
   git clone [https://github.com/TVOJE_UZIVATELSKE_JMENO/rag-chatbot.git](https://github.com/TVOJE_UZIVATELSKE_JMENO/rag-chatbot.git)
   cd rag-chatbot