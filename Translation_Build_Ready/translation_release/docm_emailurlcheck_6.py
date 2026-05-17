import re
import time
import os
try:
    from .word_automation import create_word_application, open_word_document, quit_word_application
except ImportError:
    from word_automation import create_word_application, open_word_document, quit_word_application

def remove_duplicated_patterns(text):
    removed = []

    email_pattern = re.compile(r'([a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+)([ \n\r\t\.\,;:!?-]*\1)+')
    text, _ = email_pattern.subn(lambda m: (removed.append(m.group(0)), m.group(1))[1], text)

    url_pattern = re.compile(r'((?:https?://)?(?:www\.)?[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})([ \n\r\t\.\,:!?-]*\1)+')
    text, _ = url_pattern.subn(lambda m: (removed.append(m.group(0)), m.group(1))[1], text)

    return text, removed

def log_removed(logfile, context, original, cleaned, removed):
    if removed:
        with open(logfile, "a", encoding="utf-8") as f:
            f.write(f"{context}:\n")
            f.write(f"  Removed duplicated: {removed}\n")
            f.write(f"  Before: {original}\n")
            f.write(f"  After:  {cleaned}\n\n")

def ensure_closed_and_get_doc(word, file_path): 
    abs_file = os.path.abspath(file_path).lower()
    for doc in word.Documents:
        try:
            if os.path.abspath(doc.FullName).lower() == abs_file:
                doc.Close(False)
                time.sleep(1)
                break
        except Exception:
            continue
 
    return open_word_document(word, file_path)

def process_docm_inplace(file_in, logfile):
    word = create_word_application(visible=False, display_alerts=0)

    doc = ensure_closed_and_get_doc(word, file_in)
    changed = False

    with open(logfile, "w", encoding="utf-8") as f:
        f.write(f"Removed duplicated emails/URLs from: {file_in}\n\n")

    for idx, para in enumerate(doc.Paragraphs):
        text = para.Range.Text
        new_text, removed = remove_duplicated_patterns(text)
        if new_text != text:
            context = f"Paragraph {idx+1}"
            para.Range.Text = new_text
            log_removed(logfile, context, text.strip(), new_text.strip(), removed)
            changed = True

    for tidx, table in enumerate(doc.Tables):
        row_count = table.Rows.Count
        col_count = table.Columns.Count
        for r_idx in range(row_count):
            for c_idx in range(col_count):
                try:
                    cell = table.Cell(r_idx + 1, c_idx + 1)
                    for p_idx, para in enumerate(cell.Range.Paragraphs):
                        text = para.Range.Text
                        new_text, removed = remove_duplicated_patterns(text)
                        if new_text != text:
                            context = f"Table {tidx+1} Row {r_idx+1} Col {c_idx+1} Para {p_idx+1}"
                            para.Range.Text = new_text
                            log_removed(logfile, context, text.strip(), new_text.strip(), removed)
                            changed = True
                except Exception:
                    continue

    doc.Save()
    doc.Close(False)
    quit_word_application(word)

    if changed:
        print(f"Done! Changes saved in '{file_in}'. Log written to '{logfile}'")
    else:
        print("No duplicated emails or URLs found. No changes made.")

