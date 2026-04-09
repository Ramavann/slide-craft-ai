"""Parse markdown files into StructuredDocument."""

import re
from md2pptx.models import StructuredDocument, Section, BulletItem, MarkdownTable
from md2pptx.parser.table_extractor import extract_tables
from md2pptx.parser.data_detector import extract_numerical_mentions


class MarkdownParser:
    def parse(self, text: str) -> StructuredDocument:
        lines = text.split('\n')
        doc = StructuredDocument(
            raw_text=text,
            line_count=len(lines),
        )

        doc.title = self._extract_title(lines)
        doc.subtitle = self._extract_subtitle(lines)
        doc.sections = self._extract_sections(lines)
        doc.executive_summary = self._extract_executive_summary(doc.sections)
        doc.all_tables = extract_tables(text)
        doc.section_count = len(doc.sections)

        # Attach numerical mentions to sections
        for section in doc.sections:
            section.numerical_mentions = extract_numerical_mentions(
                section.body + ' '.join(b.text for b in section.bullets)
            )
            for sub in section.subsections:
                sub.numerical_mentions = extract_numerical_mentions(
                    sub.body + ' '.join(b.text for b in sub.bullets)
                )

        return doc

    def _extract_title(self, lines: list[str]) -> str:
        for line in lines:
            stripped = line.strip()
            if stripped.startswith('# ') and not stripped.startswith('## '):
                return stripped[2:].strip()
        return "Untitled Presentation"

    def _extract_subtitle(self, lines: list[str]) -> str:
        found_title = False
        for line in lines:
            stripped = line.strip()
            if stripped.startswith('# ') and not stripped.startswith('## '):
                found_title = True
                continue
            if found_title and stripped.startswith('### '):
                return stripped[4:].strip()
            if found_title and stripped and not stripped.startswith('#'):
                # First non-heading text after title could be subtitle
                if len(stripped) < 200:
                    return stripped
                break
        return ""

    def _extract_sections(self, lines: list[str]) -> list[Section]:
        sections = []
        current_h2 = None
        current_h3 = None
        body_lines = []
        bullets = []
        in_table = False
        skip_toc = False

        i = 0
        while i < len(lines):
            line = lines[i]
            stripped = line.strip()

            # Skip table of contents section
            if re.match(r'^#{1,3}\s+(?:Table of Contents|Contents|TOC)', stripped, re.IGNORECASE):
                skip_toc = True
                i += 1
                continue
            if skip_toc:
                if re.match(r'^#{1,2}\s+', stripped) and not re.match(r'^#{1,3}\s+(?:Table of Contents|Contents|TOC)', stripped, re.IGNORECASE):
                    skip_toc = False
                else:
                    i += 1
                    continue

            # H2 section
            if stripped.startswith('## ') and not stripped.startswith('### '):
                # Save previous section
                if current_h3:
                    current_h3.body = '\n'.join(body_lines).strip()
                    current_h3.bullets = bullets
                    body_lines, bullets = [], []
                elif current_h2:
                    current_h2.body = '\n'.join(body_lines).strip()
                    current_h2.bullets = bullets
                    body_lines, bullets = [], []

                if current_h2:
                    sections.append(current_h2)

                heading = stripped[3:].strip()
                # Remove numbering prefix like "1." or "1.1"
                heading_clean = re.sub(r'^\d+\.\s*', '', heading)
                current_h2 = Section(heading=heading_clean, level=2)
                current_h3 = None
                i += 1
                continue

            # H3 subsection
            if stripped.startswith('### ') and not stripped.startswith('#### '):
                if current_h3:
                    current_h3.body = '\n'.join(body_lines).strip()
                    current_h3.bullets = bullets
                    body_lines, bullets = [], []
                elif current_h2 and not current_h2.subsections:
                    current_h2.body = '\n'.join(body_lines).strip()
                    current_h2.bullets = bullets
                    body_lines, bullets = [], []

                heading = stripped[4:].strip()
                heading_clean = re.sub(r'^\d+\.\d+\.?\s*', '', heading)
                current_h3 = Section(heading=heading_clean, level=3)
                if current_h2:
                    current_h2.subsections.append(current_h3)
                i += 1
                continue

            # H4 subsection
            if stripped.startswith('#### '):
                heading = stripped[5:].strip()
                h4 = Section(heading=heading, level=4)
                if current_h3:
                    current_h3.subsections.append(h4)
                i += 1
                continue

            # Bullet points
            bullet_match = re.match(r'^(\s*)([-*+])\s+(.+)$', line)
            if bullet_match:
                indent = len(bullet_match.group(1))
                level = indent // 2  # 2 spaces per indent level
                text = bullet_match.group(3).strip()
                bullets.append(BulletItem(text=text, level=level))
                i += 1
                continue

            # Table rows (skip, handled by table_extractor)
            if '|' in stripped and (stripped.startswith('|') or stripped.count('|') >= 2):
                i += 1
                continue

            # Regular text
            if stripped and not stripped.startswith('#'):
                body_lines.append(stripped)

            i += 1

        # Save last section
        if current_h3:
            current_h3.body = '\n'.join(body_lines).strip()
            current_h3.bullets = bullets
        elif current_h2:
            current_h2.body = '\n'.join(body_lines).strip()
            current_h2.bullets = bullets
        if current_h2:
            sections.append(current_h2)

        # Extract tables into their parent sections
        self._attach_tables_to_sections(sections, extract_tables)

        return sections

    def _extract_executive_summary(self, sections: list[Section]) -> str:
        for section in sections:
            if re.match(r'(?i)executive\s+summary', section.heading):
                parts = [section.body]
                for b in section.bullets:
                    parts.append(b.text)
                for sub in section.subsections:
                    parts.append(sub.body)
                    for b in sub.bullets:
                        parts.append(b.text)
                return ' '.join(p for p in parts if p)
        return ""

    def _attach_tables_to_sections(self, sections: list[Section], extract_fn):
        """Attach tables to the sections they belong to based on text content."""
        for section in sections:
            section_text = section.body
            for sub in section.subsections:
                section_text += '\n' + sub.body
            section.tables = extract_fn(section_text)
            for sub in section.subsections:
                sub.tables = extract_fn(sub.body)
