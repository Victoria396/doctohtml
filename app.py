from __future__ import annotations

import base64
import hashlib
import html
import re
from io import BytesIO

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from docx import Document
from docx.oxml.ns import qn

st.set_page_config(page_title="DOCX → HTML", page_icon="🧩", layout="wide")

URL_RE = re.compile(r"https?://[^\s<>\"']+", re.IGNORECASE)
ROLE_TEXT = "Текст"
ROLE_HEADING = "Заголовок блока"
ROLE_LABEL = "Подпись поля"
ROLE_SKIP = "Пропустить"
ROLES = [ROLE_TEXT, ROLE_HEADING, ROLE_LABEL, ROLE_SKIP]


def render_text_with_urls(value: str) -> str:
    """Escape text and linkify plain URLs without changing their visible spelling."""
    parts = []
    cursor = 0
    for match in URL_RE.finditer(value or ""):
        raw_url = match.group(0)
        url = raw_url.rstrip(".,;:!?)]}»”")
        if not url:
            continue
        parts.append(html.escape(value[cursor:match.start()], quote=False))
        parts.append(
            f'<a href="{html.escape(url, quote=True)}" target="_blank" '
            f'rel="noopener noreferrer">{html.escape(url, quote=False)}</a>'
        )
        parts.append(html.escape(raw_url[len(url):], quote=False))
        cursor = match.end()
    parts.append(html.escape((value or "")[cursor:], quote=False))
    return "".join(parts).replace("\n", "<br>").replace("\t", "&#9;")


def render_run(run, *, linkify: bool = True) -> str:
    """Render a Word run with its text and basic inline formatting intact."""
    text = render_text_with_urls(run.text or "") if linkify else html.escape(run.text or "", quote=False).replace("\n", "<br>").replace("\t", "&#9;")
    if not text:
        return ""
    if run.bold:
        text = f"<strong>{text}</strong>"
    if run.italic:
        text = f"<em>{text}</em>"
    if run.underline:
        text = f"<u>{text}</u>"
    if run.font.strike:
        text = f"<s>{text}</s>"
    return text


def render_paragraph(paragraph) -> str:
    """Render a paragraph in document order, including real Word hyperlinks."""
    from docx.text.run import Run

    parts = []
    for child in paragraph._p:
        if child.tag == qn("w:pPr"):
            continue
        if child.tag == qn("w:r"):
            parts.append(render_run(Run(child, paragraph)))
        elif child.tag == qn("w:hyperlink"):
            rid = child.get(qn("r:id"))
            relationship = paragraph.part.rels.get(rid) if rid else None
            url = relationship.target_ref if relationship and relationship.is_external else ""
            label = "".join(
                render_run(Run(run_el, paragraph), linkify=False)
                for run_el in child.findall(".//w:r", {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"})
            )
            if url:
                parts.append(
                    f'<a href="{html.escape(url, quote=True)}" target="_blank" '
                    f'rel="noopener noreferrer">{label}</a>'
                )
            else:
                parts.append(label)
        elif child.tag == qn("w:bookmarkStart") or child.tag == qn("w:bookmarkEnd") or child.tag == qn("w:proofErr"):
            continue
    return "".join(parts)


def split_inline_html_on_breaks(value: str) -> list[str]:
    """Turn rendered Word line breaks into paragraphs without losing inline tags."""
    tokens = re.findall(r"</?[^>]+>|[^<]+", value)
    paragraphs = [""]
    open_tags = []
    for token in tokens:
        if token.lower() == "<br>":
            for tag in reversed(open_tags):
                paragraphs[-1] += f"</{tag[0]} >".replace(" ", "")
            paragraphs.append("".join(tag[1] for tag in open_tags))
        else:
            paragraphs[-1] += token
            if token.startswith("</"):
                tag_name = re.match(r"</([a-zA-Z0-9]+)", token)
                if tag_name and open_tags and open_tags[-1][0] == tag_name.group(1):
                    open_tags.pop()
            elif token.startswith("<") and not token.endswith("/>"):
                tag_name = re.match(r"<([a-zA-Z0-9]+)", token)
                if tag_name and tag_name.group(1).lower() not in {"br", "img", "hr"}:
                    open_tags.append((tag_name.group(1), token))
    return paragraphs


def render_paragraph_tags(paragraph) -> str:
    """Wrap each Word paragraph and each explicit line break in its own <p>."""
    content = render_paragraph(paragraph)
    return "\n".join(f"<p>{part}</p>" for part in split_inline_html_on_breaks(content))


def heading_score(paragraph) -> bool:
    """Suggest likely headings; the user can correct every suggestion."""
    style_name = (paragraph.style.name if paragraph.style else "").lower()
    if style_name.startswith(("heading", "заголовок")):
        return True
    text = (paragraph.text or "").strip()
    words = text.split()
    if not text or len(text) > 100 or len(words) > 10:
        return False
    if text.endswith((".", ",", ";", ":", "!", "?")):
        return False
    if bool(paragraph.runs) and all(run.bold for run in paragraph.runs if run.text.strip()):
        return True
    # Many editorial documents use short, unstyled lines as section headings.
    return len(text) <= 70 and len(words) <= 8


def is_formatted_heading(paragraph) -> bool:
    """Detect explicit headings inside table fields without guessing from length."""
    style_name = (paragraph.style.name if paragraph.style else "").lower()
    if style_name.startswith(("heading", "заголовок")):
        return True
    text = (paragraph.text or "").strip()
    if not text or len(text) > 120:
        return False
    return bool(paragraph.runs) and all(run.bold for run in paragraph.runs if run.text.strip())


def is_list_paragraph(paragraph) -> bool:
    style_name = (paragraph.style.name if paragraph.style else "").lower()
    if style_name.startswith(("list", "список")):
        return True
    p_pr = paragraph._p.find(qn("w:pPr"))
    return p_pr is not None and p_pr.find(qn("w:numPr")) is not None


def extract_units(docx_bytes: bytes) -> list[dict]:
    """Extract non-empty paragraphs and table-cell paragraphs in document order."""
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    document = Document(BytesIO(docx_bytes))
    units = []
    paragraph_number = 0
    table_number = 0

    for item in document.iter_inner_content():
        if isinstance(item, Paragraph):
            paragraph_number += 1
            if not item.text:
                continue
            units.append({
                "source": f"Абзац {paragraph_number}",
                "text": item.text,
                "html": (
                    f"<ul><li>{render_paragraph(item)}</li></ul>"
                    if is_list_paragraph(item)
                    else render_paragraph_tags(item)
                ),
                "heading_html": render_paragraph(item),
                "role": ROLE_HEADING if heading_score(item) else ROLE_TEXT,
                "field_label": "",
            })
        elif isinstance(item, Table):
            table_number += 1
            for row_index, row in enumerate(item.rows, start=1):
                cell_texts = [cell.text.strip() for cell in row.cells]
                nonempty = [i for i, text in enumerate(cell_texts) if text]
                if not nonempty:
                    continue
                # Card templates commonly put field names in column 2, editorial
                # guidance in the middle, and the filled value in the last column.
                # Keep every cell available for review but make the likely editorial
                # value the default and leave guidance columns out of the export.
                value_index = len(row.cells) - 1
                label_index = (1 if len(row.cells) > 2 else 0) if len(row.cells) > 1 else None
                if label_index == value_index or label_index not in nonempty:
                    label_index = None
                label_text = cell_texts[label_index] if label_index is not None else ""
                is_long_content = len(label_text) > 55 or bool(
                    re.search(r"истори|биограф|информац|описани", label_text, re.IGNORECASE)
                )
                is_table_header = row_index == 1 and any(
                    re.search(r"рекомендац|\bseo\b|общее|поля для заполнения", text, re.IGNORECASE)
                    for text in cell_texts
                )

                for cell_index, cell in enumerate(row.cells):
                    for paragraph_index, paragraph in enumerate(cell.paragraphs, start=1):
                        if not paragraph.text:
                            continue
                        content = render_paragraph(paragraph)
                        if is_table_header:
                            role = ROLE_SKIP
                        elif cell_index == label_index:
                            if not cell_texts[value_index].strip():
                                role = ROLE_SKIP
                            else:
                                role = ROLE_HEADING if len(paragraph.text.strip()) > 55 else ROLE_LABEL
                        elif cell_index == value_index:
                            role = ROLE_HEADING if is_long_content and is_formatted_heading(paragraph) else ROLE_TEXT
                        else:
                            role = ROLE_SKIP
                        units.append({
                            "source": (
                                f"Таблица {table_number}, строка {row_index}, "
                                f"ячейка {cell_index + 1}, абзац {paragraph_index}"
                            ),
                            "text": paragraph.text,
                            "html": (
                                f"<ul><li>{content}</li></ul>"
                                if is_list_paragraph(paragraph)
                                else render_paragraph_tags(paragraph)
                            ),
                            "heading_html": content,
                            "role": role,
                            "field_label": label_text if cell_index == value_index else "",
                        })
    return units


def make_blocks(units: list[dict], roles: list[str]) -> list[dict]:
    """Start a new block at every confirmed heading and retain source markup."""
    blocks = []
    current = None
    current_has_content = False
    active_field = ""
    short_paragraph_count = 0

    def finish_current() -> None:
        nonlocal current, current_has_content
        if current and current_has_content:
            blocks.append(current)
        current = None
        current_has_content = False

    for unit, role in zip(units, roles):
        if role == ROLE_SKIP:
            continue
        if role == ROLE_HEADING:
            finish_current()
            current = {"title": unit["text"], "body": []}
            active_field = ""
            continue
        if role == ROLE_LABEL:
            label = unit["text"].strip()
            label_lower = label.lower()
            if label_lower in {"автор", "авторство"}:
                finish_current()
                current = {"title": "Автор", "body": [], "kind": "author"}
                active_field = "author"
                continue
            if "рекламный слоган" in label_lower:
                finish_current()
                current = {
                    "title": "Рекламный слоган и краткая информация об объекте",
                    "body": [],
                    "kind": "slogan",
                }
                active_field = "slogan"
                short_paragraph_count = 0
                continue
            if "краткая информация" in label_lower and current and current.get("kind") == "slogan":
                if current.get("slogan_added"):
                    current["body"].append("<p>&nbsp;&nbsp;&nbsp;&nbsp;</p>")
                active_field = "short_info"
                short_paragraph_count = 0
                continue
            if current and current.get("kind") in {"slogan", "author"}:
                finish_current()
            active_field = label
            if current is None:
                current = {"title": "Основная информация", "body": []}
            label_html = unit.get("heading_html") or render_text_with_urls(label)
            current["body"].append(f"<p><strong>{label_html}</strong></p>")
            current_has_content = True
            continue

        field_label = unit.get("field_label", "").lower()
        if current and current.get("kind") == "slogan" and active_field == "slogan" and "рекламный слоган" in field_label:
            content = unit.get("heading_html") or render_text_with_urls(unit["text"])
            current["body"].append(f"<p><strong>{content}</strong></p>")
            current["slogan_added"] = True
        elif current and current.get("kind") == "slogan" and active_field == "short_info" and "краткая информация" in field_label:
            if short_paragraph_count:
                current["body"].append("<p>&nbsp;&nbsp;&nbsp;&nbsp;</p>")
            content = unit.get("heading_html") or render_text_with_urls(unit["text"])
            current["body"].append(f"<p>{content}</p>")
            short_paragraph_count += 1
        else:
            if current is None:
                current = {"title": "Основная информация", "body": []}
            current["body"].append(unit["html"])
        current_has_content = True
    finish_current()
    # Do not show empty cards when a field label is immediately followed by a
    # more specific heading from the actual content.
    blocks = [block for block in blocks if block["body"]]
    for index, block in enumerate(blocks, start=1):
        block["index"] = index
        safe_title = block["title"].replace("--", "- -")
        block["html"] = f"<!-- Блок: {safe_title} -->\n" + "\n".join(block["body"])
    return blocks


def clipboard_button(label: str, payload: str, key: str) -> None:
    encoded = base64.b64encode(payload.encode("utf-8")).decode("ascii")
    components.html(
        f"""
        <button id="{key}"
          style="width:100%;padding:0.42rem 0.65rem;border:1px solid #d0d7de;border-radius:8px;background:transparent;cursor:pointer;font-size:14px"
          onclick="const bytes=Uint8Array.from(atob('{encoded}'),c=>c.charCodeAt(0));const text=new TextDecoder().decode(bytes);navigator.clipboard.writeText(text).then(()=>this.innerText='Скопировано').catch(()=>this.innerText='Не удалось скопировать')">
          {html.escape(label)}
        </button>
        """,
        height=43,
    )


st.markdown(
    """
    <style>
      .block-container {max-width: 1180px; padding-top: 2.2rem; padding-bottom: 4rem;}
      .hero {padding: 1.5rem 0 1rem 0;}
      .hero h1 {letter-spacing: -0.035em; font-size: 2.25rem; margin-bottom: .35rem;}
      .hero p {color: #777; font-size: 1rem;}
      div[data-testid="stCode"] {border-radius: 12px;}
    </style>
    """,
    unsafe_allow_html=True,
)
st.markdown('<div class="hero"><h1>DOCX <span style="color:#888">→</span> HTML</h1><p>Преобразует документы Word в отдельные HTML-блоки.</p></div>', unsafe_allow_html=True)
st.caption("Документ обрабатывается локально. Текст не отправляется в сторонние ИИ-сервисы.")
uploaded = st.file_uploader("Загрузите документ Word", type=["docx"])

if uploaded:
    try:
        data = uploaded.getvalue()
        units = extract_units(data)
        if not units:
            st.warning("В документе не найден текст в абзацах или таблицах.")
        else:
            digest = hashlib.sha256(data).hexdigest()[:16]
            state_key = f"review_v6_{digest}"
            if state_key not in st.session_state:
                st.session_state[state_key] = [unit["role"] for unit in units]

            rows = []
            for index, unit in enumerate(units):
                rows.append({
                    "№": index + 1,
                    "Роль": st.session_state[state_key][index],
                    "Источник": unit["source"],
                    "Фрагмент текста": unit["text"],
                })
            with st.expander("Проверить структуру и исключить лишнее", expanded=False):
                st.caption(
                    "Автоматические заголовки — подсказки. Исходный текст нельзя изменить. "
                    "В таблицах поля и содержимое предлагаются отдельно; служебные колонки "
                    "можно включить, если они нужны."
                )
                reviewed = st.data_editor(
                    pd.DataFrame(rows),
                    hide_index=True,
                    use_container_width=True,
                    num_rows="fixed",
                    disabled=["№", "Источник", "Фрагмент текста"],
                    column_config={
                        "№": st.column_config.NumberColumn(width="small"),
                        "Роль": st.column_config.SelectboxColumn(options=ROLES, required=True, width="medium"),
                        "Источник": st.column_config.TextColumn(width="medium"),
                        "Фрагмент текста": st.column_config.TextColumn(width="large"),
                    },
                    key=f"editor_v6_{digest}",
                )
            if "reviewed" in locals():
                roles = reviewed["Роль"].tolist()
                st.session_state[state_key] = roles
            blocks = make_blocks(units, roles)

            if not blocks:
                st.warning("Все фрагменты исключены. Верните нужные строки в предпросмотре.")
            else:
                all_html = "\n\n".join(block["html"] for block in blocks)
                left, right = st.columns([3, 1])
                with left:
                    st.subheader("Результат")
                    st.caption("Исходный текст сохранён. При необходимости настройте границы блоков в проверке структуры.")
                with right:
                    st.download_button(
                        "Скачать HTML", all_html.encode("utf-8"),
                        file_name=f"{uploaded.name.rsplit('.', 1)[0]}.html",
                        mime="text/html; charset=utf-8", use_container_width=True,
                    )
                for block in blocks:
                    title = block["title"] or "Без заголовка"
                    with st.container(border=True):
                        header, copy_col = st.columns([5, 1])
                        with header:
                            st.markdown(f"**{block['index']}. {title}**")
                        with copy_col:
                            clipboard_button("Копировать", block["html"], f"copy-{digest}-{block['index']}")
                        st.code(block["html"], language="html", line_numbers=False)
                clipboard_button("Копировать всё", all_html, f"copy-all-{digest}")
                with st.expander("Детали извлечения"):
                    st.write(f"Фрагментов: {len(units)}")
                    st.write(f"Включено блоков: {len(blocks)}")
                    st.write(f"Ссылок в HTML: {all_html.count('<a href=')}")
    except Exception as exc:
        st.error(f"Не удалось обработать файл: {exc}")
        st.info("Проверьте, что файл является корректным документом .docx.")
else:
    st.info("Загрузите .docx. Приложение предложит структуру, которую можно проверить перед экспортом.")
