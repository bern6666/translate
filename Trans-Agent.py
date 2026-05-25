import google.generativeai as genai
from google.generativeai.types import HarmCategory, HarmBlockThreshold
import os
from dotenv import load_dotenv
import re
import time
import datetime
from docx import Document
from docx.shared import Inches
import json

load_dotenv(override=True)

# --- KONFIGURATION ---
API_KEY = os.environ.get("GEMINI_API_KEY")
if not API_KEY:
    print("FEHLER: Kein API_KEY gefunden. Bitte .env prüfen.")
    exit(1)

BOOK_DIR = "./book"
MODELS_FILE = "gemini_models.txt"

# Standard-Fallback, falls Datei nicht lesbar/vorhanden
DEFAULT_MODELS = [
    "models/gemini-3.5-flash",
    "models/gemini-3-flash-preview",
    "models/gemini-2.5-flash",
    "models/gemini-2.0-flash-exp",
    "models/gemini-1.5-flash"
]

def load_config():
    config_path = "config.json"
    if not os.path.exists(config_path):
        print(f"FEHLER: '{config_path}' nicht gefunden. Bitte sicherstellen, dass die Datei existiert.")
        exit(1)
    
    try:
        with open(config_path, 'r', encoding='utf-8') as f:
            return json.load(f)
    except Exception as e:
        print(f"FEHLER beim Laden von '{config_path}': {e}")
        exit(1)

# Konfiguration laden
CONFIG = load_config()

WORDS_PER_CHUNK = CONFIG["settings"].get("words_per_chunk", 2000)
PRICING = CONFIG["pricing"]
LANGUAGES = CONFIG["languages"]
BOOK_DIR = CONFIG["settings"].get("book_dir", "./book")
TEMPERATURE = CONFIG["settings"].get("temperature", 0.3)
GENERATE_DOCX = CONFIG["settings"].get("generate_docx", "Nein")
CONTEXT_WORDS = CONFIG["settings"].get("context_words", 1000)

genai.configure(api_key=API_KEY)

def load_available_models():
    models = []
    
    # 1. Try to fetch fresh from API
    try:
        print("Frage verfügbare Modelle bei Google ab...")
        api_models = []
        for m in genai.list_models():
            if 'generateContent' in m.supported_generation_methods:
                api_models.append(m.name)
        
        if api_models:
            models = api_models
            # Update local cache file
            try:
                with open(MODELS_FILE, "w", encoding='utf-8') as f:
                    f.write("Verfügbare Modelle (generateContent) - Zuletzt aktualisiert von Trans-Agent.py:\n")
                    f.write("-" * 30 + "\n")
                    for m_name in models:
                        f.write(m_name + "\n")
            except Exception as e:
                print(f"Warnung: Konnte {MODELS_FILE} nicht aktualisieren: {e}")
                
    except Exception as e:
        print(f"API-Abfrage fehlgeschlagen ({e}). Versuche lokale Datei...")
    
    # 2. Fallback to file if API failed or returned nothing
    if not models and os.path.exists(MODELS_FILE):
        try:
            with open(MODELS_FILE, 'r', encoding='utf-8') as f:
                for line in f:
                    line = line.strip()
                    if line.startswith("models/"):
                        models.append(line)
        except Exception as e:
            print(f"Fehler beim Lesen von {MODELS_FILE}: {e}")
    
    if not models:
        return DEFAULT_MODELS
    
    # Filter for "best" and avoid specialized models (Image, TTS, Robotics) to clean up the list
    # We prioritize 3.0, 2.5, 2.0 and 1.5 Pro/Flash
    priority_models = []
    
    excluded_terms = ["image", "tts", "computer-use", "robotics", "vision"]
    
    for m in models:
        m_lower = m.lower()
        
        # Skip specialized models
        if any(term in m_lower for term in excluded_terms):
            continue
            
        if ("gemini-3" in m_lower or 
            "gemini-2.5" in m_lower or 
            "gemini-2.0" in m_lower or 
            "gemini-1.5-pro" in m_lower or 
            "gemini-1.5-flash" in m_lower):
            priority_models.append(m)
    
    # Sort: 3.0 > 2.5 > 2.0 > 1.5
    priority_models = sorted(list(set(priority_models)), key=lambda x: x, reverse=True)
    
    # Return all valid priority models to ensure 2.0-flash-exp is visible
    return priority_models if priority_models else models[:20]

def select_model():
    models = load_available_models()
    print("\n--- Verfügbare Modelle ---")
    for i, m in enumerate(models):
        print(f"{i + 1}. {m}")
    
    while True:
        try:
            selection = input("\nBitte Modell auswählen (Nummer eingeben): ")
            index = int(selection) - 1
            if 0 <= index < len(models):
                return models[index]
            else:
                print("Ungültige Nummer.")
        except ValueError:
            print("Bitte eine Zahl eingeben.")

# Initialize model later after selection
# model = genai.GenerativeModel(MODEL_NAME) -> moved to main


def get_lang_short_code(lang_code):
    # Durchsucht die Sprachen in der Konfiguration nach dem passenden Short-Code
    lang_code_lower = lang_code.lower()
    for key, val in LANGUAGES.items():
        if val["code"].lower() == lang_code_lower:
             return val.get("short", lang_code.upper())
    return lang_code.upper()

def load_system_prompt(directory, source_code, target_code):
    # Mapping der Codes auf Dateinamen-Konvention
    src_short = get_lang_short_code(source_code)
    tgt_short = get_lang_short_code(target_code)
    
    # Priorisierte Liste der zu suchenden Dateien
    # 1. Exakt: SRC-TGT (z.B. DE-FR)
    # 2. Generisch Source: SRC-GEN (z.B. DE-GEN)
    # 3. Generisch Target: GEN-TGT (z.B. GEN-DE)
    
    candidates = [
        f"{src_short}-{tgt_short}_prompt.txt",
        f"{src_short}-GEN_prompt.txt",
        f"GEN-{tgt_short}_prompt.txt"
    ]
    
    # Ordner für Systemprompts aus Config
    prompt_dir_name = CONFIG["settings"].get("system_prompts_dir", "systemprompts")
    prompt_dir = os.path.join(directory, prompt_dir_name)
    
    if not os.path.exists(prompt_dir):
         # Fallback auf Basisverzeichnis, falls Unterordner fehlt
         prompt_dir = directory

    print(f"\nSuche System-Prompt in '{prompt_dir}'...")
    
    for filename in candidates:
        prompt_path = os.path.join(prompt_dir, filename)
        if os.path.exists(prompt_path):
            print(f" -> Gefunden: {filename}")
            try:
                with open(prompt_path, 'r', encoding='utf-8') as f:
                    return f.read()
            except Exception as e:
                print(f" -> Fehler beim Lesen von {filename}: {e}")
    
    # Fallback: Altes Verhalten (SystemPrompt.txt im Root)
    old_default = os.path.join(directory, "SystemPrompt.txt")
    if os.path.exists(old_default):
         print(f" -> Keinen spezifischen Prompt gefunden. Verwende Standard: SystemPrompt.txt")
         with open(old_default, 'r', encoding='utf-8') as f:
            return f.read()

    print(f" -> WARNUNG: Kein passender Systempropmt ({', '.join(candidates)}) gefunden.")
    return None

def split_text_safe(text, words_per_chunk):
    # Einfache Aufteilung nach Sätzen, um nicht mitten im Satz zu schneiden
    sentences = re.split(r'(?<=[.!?]) +', text)
    chunks = []
    current_chunk = []
    current_count = 0
    
    for sentence in sentences:
        s_words = len(sentence.split())
        if current_count + s_words > words_per_chunk and current_chunk:
            chunks.append(" ".join(current_chunk))
            current_chunk = [sentence]
            current_count = s_words
        else:
            current_chunk.append(sentence)
            current_count += s_words
            
    if current_chunk:
        chunks.append(" ".join(current_chunk))
    return chunks

def translate_with_retry(model, chunk_text, source_language, target_language, prev_source=None, prev_target=None, max_retries=4):
    generation_config = genai.types.GenerationConfig(
        temperature=TEMPERATURE
    )

    prompt = f"""
ZUSÄTZLICHE ANWEISUNG / AUFGABE:
Du übersetzt von {source_language} nach {target_language}.
WICHTIG: Behalte jegliche Markdown-Formatierungen (z.B. #, **, *) bei. Gib AUSSCHLIESSLICH den übersetzten Text zurück.
"""

    if prev_source and prev_target:
        prompt += f"""
--- START KONTEXT ---
Der folgende Abschnitt ist der direkt vorhergehende Text und seine Übersetzung. Nutze ihn NUR zur Orientierung als Kontext, um Begriffe (Namen, Berufsbezeichnungen etc.), den Stil und die Formatierung konsistent weiterzuverwenden. Übersetze diesen Kontext NICHT neu!
Original-Kontext:
{prev_source}

Bisherige Übersetzung:
{prev_target}
--- ENDE KONTEXT ---
"""

    prompt += f"""
TEXT ZUM ÜBERSETZEN:
{chunk_text}
"""
    
    # Safety Settings to avoid blocking content
    # Safety Settings to avoid blocking content
    safety_settings = {
        HarmCategory.HARM_CATEGORY_HARASSMENT: HarmBlockThreshold.BLOCK_NONE,
        HarmCategory.HARM_CATEGORY_HATE_SPEECH: HarmBlockThreshold.BLOCK_NONE,
        HarmCategory.HARM_CATEGORY_SEXUALLY_EXPLICIT: HarmBlockThreshold.BLOCK_NONE,
        HarmCategory.HARM_CATEGORY_DANGEROUS_CONTENT: HarmBlockThreshold.BLOCK_NONE,
    }
    
    for attempt in range(max_retries):
        try:
            start_time = time.time()
            response = model.generate_content(
                prompt, 
                safety_settings=safety_settings,
                generation_config=generation_config,
                request_options={"timeout": 600}
            )
            elapsed_time = time.time() - start_time
            print(f"  -> Generierungsdauer: {elapsed_time:.1f}s")
            
            # Extract usage metadata
            usage_meta = None
            if hasattr(response, 'usage_metadata'):
                usage_meta = response.usage_metadata
            
            # Check if candidates exist (Safety Filter Block check)
            if not response.candidates:
                print(f"  -> WARNUNG: Leere Antwort (wahrscheinlich Safety Block). Feedback: {response.prompt_feedback}")
                # Retry won't help if it's the content, but we try anyway or return error
                # return None, usage_meta # Let loop retry?
                if attempt < max_retries - 1:
                    print("  -> Versuche erneut...")
                    continue
                else:
                    return "[FEHLER: INHALT BLOCKIERT]", usage_meta

            if response.candidates[0].finish_reason == 1: # STOP
                return response.text, usage_meta
            else:
                # Bei anderen Finish Reasons (z.B. MAX_TOKENS = 2)
                reason = response.candidates[0].finish_reason
                print(f"  -> WARNUNG: Modell hat Generierung vorzeitig beendet (Grund: {reason}). Text ist wahrscheinlich unvollständig!")
                return response.text, usage_meta
                
        except Exception as e:
            print(f"  -> Fehler: {e}")
            if attempt < max_retries - 1:
                wait_time = 10 * (2 ** attempt)  # 10s, 20s, 40s
                print(f"  -> Warte {wait_time}s vor nächstem Versuch...")
                time.sleep(wait_time)
            else:
                print(f"  -> Endgültiger Abbruch nach {max_retries} Versuchen.")
                return None, None

def select_file(directory):
    if not os.path.exists(directory):
        os.makedirs(directory)
        print(f"Verzeichnis '{directory}' wurde erstellt.")
        return None

    files = sorted([f for f in os.listdir(directory) if f.lower().endswith(('.txt', '.md')) and not f.startswith("trans-") and f != "SystemPrompt.txt"])
    
    if not files:
        print(f"Keine zu übersetzenden Textdateien in '{directory}' gefunden.")
        return None

    print("\n--- Verfügbare Dateien ---")
    for i, f in enumerate(files):
        print(f"{i + 1}. {f}")
    
    while True:
        try:
            selection = input("\nBitte Datei auswählen (Nummer eingeben): ")
            index = int(selection) - 1
            if 0 <= index < len(files):
                return os.path.join(directory, files[index])
            else:
                print("Ungültige Nummer.")
        except ValueError:
            print("Bitte eine Zahl eingeben.")

def select_language(prompt_text="Sprache auswählen"):
    print(f"\n--- {prompt_text} ---")
    
    # Sort keys numerically as integers
    sorted_keys = sorted(LANGUAGES.keys(), key=lambda x: int(x))
    
    for key in sorted_keys:
        lang_data = LANGUAGES[key]
        print(f"{key}. {lang_data['name_de']}")
    
    while True:
        selection = input("\nBitte Sprache auswählen (Nummer eingeben): ")
        if selection in LANGUAGES:
             # Return tuple: (Name DE, Name EN, Code) for compatibility
             lang_data = LANGUAGES[selection]
             return (lang_data['name_de'], lang_data['name_en'], lang_data['code'])
        print("Ungültige Auswahl.")

def get_or_create_docx(filepath, source_language_name, target_language_name):
    if os.path.exists(filepath):
        print(f"Lade existierendes Dokument: {filepath}")
        doc = Document(filepath)
        if len(doc.tables) > 0:
            return doc
        else:
             print("Warnung: Existierendes Dokument hat keine Tabelle. Erstelle neue Tabelle.")
             table = doc.add_table(rows=1, cols=2)
             hdr_cells = table.rows[0].cells
             hdr_cells[0].text = f'Original ({source_language_name})'
             hdr_cells[1].text = f'Übersetzung ({target_language_name})'
             return doc
    else:
        print(f"Erstelle neues Dokument: {filepath}")
        doc = Document()
        doc.add_heading(f'Übersetzung: {source_language_name} -> {target_language_name}', 0)
        table = doc.add_table(rows=1, cols=2)
        hdr_cells = table.rows[0].cells
        hdr_cells[0].text = f'Original ({source_language_name})'
        hdr_cells[1].text = f'Übersetzung ({target_language_name})'
        return doc

def save_costs_to_csv(file_name, model_name, source_lang, target_lang, input_tokens, output_tokens, total_cost):
    costs_dir = os.path.join(".", "costs")
    if not os.path.exists(costs_dir):
        try:
            os.makedirs(costs_dir)
            print(f"Verzeichnis '{costs_dir}' wurde erstellt.")
        except Exception as e:
            print(f"FEHLER beim Erstellen des Verzeichnisses '{costs_dir}': {e}")
            return

    csv_path = os.path.join(costs_dir, "translation_costs.csv")
    file_exists = os.path.exists(csv_path)

    header = "Datum;Datei;Modell;Quellsprache;Zielsprache;Input_Tokens;Output_Tokens;Gesamtkosten_USD\n"
    
    now_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    row = f"{now_str};{file_name};{model_name};{source_lang};{target_lang};{input_tokens};{output_tokens};{total_cost:.4f}\n"

    try:
        with open(csv_path, "a", encoding="utf-8") as f:
            if not file_exists:
                f.write(header)
            f.write(row)
        print(f"Kosten-Log aktualisiert in: {csv_path}")
    except Exception as e:
        print(f"FEHLER beim Schreiben in die Cost-Log-Datei: {e}")

# --- HAUPTPROGRAMM ---

if __name__ == "__main__":
        input_file = select_file(BOOK_DIR)

        if not input_file:
            print("Abbruch: Keine Datei ausgewählt.")
        else:
            print(f"Ausgewählte Datei: {input_file}")
            
            # Modell auswählen
            selected_model_name = select_model()
            print(f"Verwende Modell: {selected_model_name}")
            print(f"Temperature: {TEMPERATURE}")

            # Select Source Language
            source_lang_de, source_lang_en, source_code = select_language("Quellsprache wählen")
            print(f"Quellsprache: {source_lang_de}")
            
            # Select Target Language
            target_lang_de, target_lang_en, target_code = select_language("Zielsprache wählen")
            print(f"Zielsprache: {target_lang_de}")
            
            if source_code == target_code:
                print("WARNUNG: Quell- und Zielsprache sind identisch!")

            # System Prompt dynamisch laden (nach Sprachauswahl)
            # Nutze "." (aktuelles Verzeichnis) als Basis, da systemprompts dort liegt
            system_prompt = load_system_prompt(".", source_code, target_code)
            if system_prompt:
                print("System-Prompt erfolgreich geladen.")
                model = genai.GenerativeModel(
                    model_name=selected_model_name,
                    system_instruction=system_prompt
                )
            else:
                fallback_prompt = f"Du bist ein professioneller literarischer Übersetzer ({source_lang_de} -> {target_lang_de})."
                model = genai.GenerativeModel(
                    model_name=selected_model_name,
                    system_instruction=fallback_prompt
                )

            
            file_name = os.path.basename(input_file)
            file_base = os.path.splitext(file_name)[0]
            output_docx_name = f"trans-{source_code}-{target_code}-{file_base}.docx"
            output_docx_path = os.path.join(BOOK_DIR, output_docx_name)
            output_txt_name = f"trans-{source_code}-{target_code}-{file_base}.txt"
            output_txt_path = os.path.join(BOOK_DIR, output_txt_name)
    
            with open(input_file, 'r', encoding='utf-8') as f:
                full_text = f.read()
    
            chunks = split_text_safe(full_text, WORDS_PER_CHUNK)
            total_chunks = len(chunks)
            print(f"Anzahl Chunks: {total_chunks}")
            
            # Docx & State Setup & Resume Logic
            output_state_name = f"trans-{source_code}-{target_code}-{file_base}.state.json"
            output_state_path = os.path.join(BOOK_DIR, output_state_name)
            
            translated_chunks_count = 0
            if GENERATE_DOCX == "Ja":
                doc = get_or_create_docx(output_docx_path, source_lang_de, target_lang_de)
                table = doc.tables[0]
            
                translated_chunks_count = len(table.rows) - 1
                
                # Sync text file with current state of Docx (re-create to ensure consistency on resume)
                print(f"Synchronisiere {output_txt_name}...")
                with open(output_txt_path, 'w', encoding='utf-8') as f_txt:
                    for row_idx, row in enumerate(table.rows):
                        if row_idx == 0: continue # Skip header
                        # Write existing translations to txt
                        if len(row.cells) > 1:
                            f_txt.write(row.cells[1].text + "\n\n")
            else:
                # State file logic for resume without DOCX
                if os.path.exists(output_state_path):
                    try:
                        with open(output_state_path, 'r', encoding='utf-8') as f:
                            state = json.load(f)
                        translated_chunks_count = state.get("translated_chunks", 0)
                        print(f"Lese State-Datei: {translated_chunks_count} Chunks bereits übersetzt.")
                    except Exception as e:
                        print(f"Warnung: Konnte State-Datei nicht lesen: {e}")
                else:
                    print("Erstelle neue .txt Datei...")
                    # Clear txt file on fresh start if docx is disabled to avoid appending to old runs
                    open(output_txt_path, 'w', encoding='utf-8').close()

            if translated_chunks_count > 0:
                print(f"Bereits übersetzte Chunks gefunden: {translated_chunks_count}")
                translated_count = min(translated_chunks_count, total_chunks)
                if translated_count < total_chunks:
                     print(f"Setze fort bei Chunk {translated_count + 1}...")
            else:
                translated_count = 0
                print("Start Translation...")

            total_input_tokens = 0
            total_output_tokens = 0
            total_cost = 0.0

            for i in range(translated_count, total_chunks):
                chunk_index = i + 1
                print(f"Verarbeite Chunk {chunk_index}/{total_chunks}...")
                
                source_text = chunks[i]
                
                # Kontext (Sliding Window) des vorherigen Chunks auslesen
                prev_source = chunks[i-1] if i > 0 else None
                prev_target = None
                
                if i > 0:
                    if GENERATE_DOCX == "Ja" and len(table.rows) > i:
                        try:
                            prev_target = table.rows[i].cells[1].text
                        except Exception:
                            pass
                    elif GENERATE_DOCX == "Nein":
                        if os.path.exists(output_state_path):
                             try:
                                 with open(output_state_path, 'r', encoding='utf-8') as f:
                                     state = json.load(f)
                                     prev_target = state.get("prev_target", None)
                             except Exception:
                                 pass
                
                # --- START: Sliding Window Optimierung ---
                # Wir übergeben die letzten N Wörter des vorherigen Chunks, um den
                # Kontext zu halten. Konfigurierbar über config.json (context_words).
                if prev_source:
                    words = prev_source.split()
                    if len(words) > CONTEXT_WORDS:
                        prev_source = "..." + " ".join(words[-CONTEXT_WORDS:])
                if prev_target:
                    words = prev_target.split()
                    if len(words) > CONTEXT_WORDS:
                        prev_target = "..." + " ".join(words[-CONTEXT_WORDS:])
                # --- ENDE: Sliding Window Optimierung ---
                
                result_text, usage_meta = translate_with_retry(
                    model, source_text, source_lang_de, target_lang_de, prev_source, prev_target
                )
                
                if usage_meta:
                    total_input_tokens += usage_meta.prompt_token_count
                    total_output_tokens += usage_meta.candidates_token_count
                    
                    # Berechne Kosten für diesen Chunk
                    selected_lower = selected_model_name.lower()
                    if "3.1-pro" in selected_lower:
                        p = PRICING.get("gemini-3.1-pro", {
                            "input_low": 2.00, "input_high": 4.00,
                            "output_low": 12.00, "output_high": 18.00
                        })
                        in_rate = p["input_high"] if usage_meta.prompt_token_count > 200000 else p["input_low"]
                        out_rate = p["output_high"] if usage_meta.prompt_token_count > 200000 else p["output_low"]
                        chunk_cost = (usage_meta.prompt_token_count / 1_000_000) * in_rate + \
                                     (usage_meta.candidates_token_count / 1_000_000) * out_rate
                    elif "3.5-flash" in selected_lower:
                        p = PRICING.get("gemini-3.5-flash", {"input": 1.50, "output": 9.00})
                        chunk_cost = (usage_meta.prompt_token_count / 1_000_000) * p["input"] + \
                                     (usage_meta.candidates_token_count / 1_000_000) * p["output"]
                    elif "pro" in selected_lower:
                        p = PRICING.get("pro", {"input": 4.00, "output": 18.00})
                        chunk_cost = (usage_meta.prompt_token_count / 1_000_000) * p["input"] + \
                                     (usage_meta.candidates_token_count / 1_000_000) * p["output"]
                    else:
                        p = PRICING.get("flash", {"input": 0.25, "output": 1.50})
                        chunk_cost = (usage_meta.prompt_token_count / 1_000_000) * p["input"] + \
                                     (usage_meta.candidates_token_count / 1_000_000) * p["output"]
                    
                    total_cost += chunk_cost

                if result_text:
                    # Append to Txt unconditionally
                    try:
                        with open(output_txt_path, 'a', encoding='utf-8') as f_txt:
                            f_txt.write(result_text + "\n\n")
                    except Exception as e:
                        print(f"   -> WARNUNG: Konnte nicht in {output_txt_name} schreiben: {e}")

                    if GENERATE_DOCX == "Ja":
                        # Add to Docx
                        row = table.add_row()
                        row.cells[0].text = source_text
                        row.cells[1].text = result_text
                        
                        try:
                            doc.save(output_docx_path)
                            print(f"   -> Chunk {chunk_index} fertig & gespeichert in Docx und Txt.")
                        except PermissionError:
                            print(f"   -> FEHLER: Konnte '{output_docx_name}' nicht speichern. Ist die Datei geöffnet?")
                    else:
                        # Update State
                        try:
                            state_data = {
                                "translated_chunks": chunk_index,
                                "prev_target": result_text
                            }
                            with open(output_state_path, 'w', encoding='utf-8') as f_state:
                                json.dump(state_data, f_state, ensure_ascii=False, indent=2)
                            print(f"   -> Chunk {chunk_index} fertig & gespeichert in Txt (.state aktualisiert).")
                        except Exception as e:
                            print(f"   -> FEHLER: Konnte State-Datei nicht speichern: {e}")
                else:
                    print(f"   -> Chunk {chunk_index} fehlgeschlagen. Stoppe.")
                    break
            
            # Kostenberechnung und Abschlussbericht
            if GENERATE_DOCX == "Ja":
                print(f"\nFERTIG. Gespeichert unter:\n - {output_docx_path}\n - {output_txt_path}")
            else:
                print(f"\nFERTIG. Gespeichert unter:\n - {output_txt_path}")
            
            # Die Gesamtkosten (total_cost) wurden bereits chunk-weise akkumuliert
            
            print(f"\n--- API-Kosten Schätzung ({selected_model_name}) ---")
            print(f"Input Tokens:  {total_input_tokens:,}")
            print(f"Output Tokens: {total_output_tokens:,}")
            print(f"Gesamtkosten:  ${total_cost:.4f}")
            print("-" * 50)

            # Kosten in CSV-Tabelle loggen
            save_costs_to_csv(
                file_name=file_name,
                model_name=selected_model_name,
                source_lang=source_lang_de,
                target_lang=target_lang_de,
                input_tokens=total_input_tokens,
                output_tokens=total_output_tokens,
                total_cost=total_cost
            )
