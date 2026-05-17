"""
docx_emailurlcheck_6.py

In-place cleaner for DOCX:
- Finds duplicated emails/URLs that appear back-to-back (often due to field updates or bad merges)
- Collapses them to a single occurrence
- Logs every change (context, before/after, what got removed)

Usage (from another script):
    from docx_emailurlcheck_6 import process_docx_inplace
    process_docx_inplace("./samples/docx/file.docx", "./samples/docx/logs/removed_emails.log")
"""

import re
import time
import os
try:
    from .word_automation import create_word_application, open_word_document, quit_word_application
except ImportError:
    from word_automation import create_word_application, open_word_document, quit_word_application

def remove_duplicated_patterns(text: str):
    """
    Collapse consecutive duplicate emails/URLs into a single instance.
    Returns (cleaned_text, [removed_chunks...]).
    """
    removed = []

    email_pattern = re.compile(
        r'([a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+)'
        r'([ \n\r\t\.\,;:!?-]*\1)+'
    )
    def _email_sub(m):
        removed.append(m.group(0))
        return m.group(1)
    text = email_pattern.sub(_email_sub, text)

    url_pattern = re.compile(
        r'((?:https?://)?(?:www\.)?[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})'
        r'([ \n\r\t\.\,:!?-]*\1)+'
    )
    def _url_sub(m):
        removed.append(m.group(0))
        return m.group(1)
    text = url_pattern.sub(_url_sub, text)

    return text, removed


def log_removed(logfile: str, context: str, original: str, cleaned: str, removed_chunks):
    """Append a log entry for removed duplicate data."""
    if removed_chunks:
        with open(logfile, "a", encoding="utf-8") as f:
            f.write(f"{context}:\n")
            f.write(f"  Removed duplicated: {removed_chunks}\n")
            f.write(f"  Before: {original}\n")
            f.write(f"  After:  {cleaned}\n\n")


def ensure_closed_and_get_doc(word, file_path: str):
    """
    Ensure the target file isn't already open in Word (close if found),
    then open and return the COM document object.
    """
    abs_file = os.path.abspath(file_path).lower()
    for doc in list(word.Documents):
        try:
            if os.path.abspath(doc.FullName).lower() == abs_file:
                doc.Close(False)
                time.sleep(1)
                break
        except Exception:
            continue
    return open_word_document(word, file_path)


def process_docx_inplace(file_in: str, logfile: str):
    """
    Open DOCX with Word COM, collapse duplicated emails/URLs, and save in place.
    Writes a human-readable log to `logfile`.
    """
    word = create_word_application(visible=False, display_alerts=0)

    doc = ensure_closed_and_get_doc(word, file_in)
    changed = False

    os.makedirs(os.path.dirname(logfile), exist_ok=True)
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

    for s_idx, section in enumerate(doc.Sections):
        for htype, hlabel in ((1, "Primary"), (2, "FirstPage"), (3, "EvenPages")):
            try:
                header = section.Headers(htype)
                if header.Exists:
                    for p_idx, para in enumerate(header.Range.Paragraphs):
                        text = para.Range.Text
                        new_text, removed = remove_duplicated_patterns(text)
                        if new_text != text:
                            context = f"Header.{hlabel} Sec{s_idx+1} Para {p_idx+1}"
                            para.Range.Text = new_text
                            log_removed(logfile, context, text.strip(), new_text.strip(), removed)
                            changed = True
                footer = section.Footers(htype)
                if footer.Exists:
                    for p_idx, para in enumerate(footer.Range.Paragraphs):
                        text = para.Range.Text
                        new_text, removed = remove_duplicated_patterns(text)
                        if new_text != text:
                            context = f"Footer.{hlabel} Sec{s_idx+1} Para {p_idx+1}"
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
