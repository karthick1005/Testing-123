        else:
            for child in node.children:
                inline(paragraph, child, bold or node.name in ('b','strong'), italic or node.name in ('i','em'))


def add_table(doc, html_table):
    nr, nc, placements = table_grid(html_table)
    table = doc.add_table(rows=nr, cols=nc)
    table.style = 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    section = doc.sections[-1]
    width = (section.page_width - section.left_margin - section.right_margin) // nc
    for col in table.columns:
        col.width = width
    for row in table.rows:
        for cell in row.cells:
            cell.width = width
        trpr = row._tr.get_or_add_trPr()
        trpr.append(OxmlElement('w:cantSplit'))
    # Merge first, then insert text to avoid duplicated content in merged cells.
    for r,c,rs,cs,node in placements:
        if rs > 1 or cs > 1:
            table.cell(r,c).merge(table.cell(r+rs-1,c+cs-1))
    for r,c,rs,cs,node in placements:
        cell = table.cell(r,c)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        cell.text = ''
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(3)
        for child in node.children:
            inline(p, child, bold=node.name=='th')
        for run in p.runs:
            run.font.size = Pt(10)
        if node.name == 'th':
            shd = OxmlElement('w:shd')
            shd.set(qn('w:fill'), 'E8EEF4')
            cell._tc.get_or_add_tcPr().append(shd)
    # Repeat consecutive fully-header rows when a table flows to another page.
    for r in range(nr):
        covering = [n for start,c,rs,cs,n in placements if start <= r < start+rs]
        if not covering or any(n.name != 'th' for n in covering):
            break
        table.rows[r]._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
    return table


def convert(input_path, output_path):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Inches(8.27), Inches(11.69)
    sec.top_margin = sec.bottom_margin = Inches(.7)
    sec.left_margin = sec.right_margin = Inches(.75)
    normal = doc.styles['Normal']
    normal.font.name, normal.font.size = 'Calibri', Pt(11)
    normal.paragraph_format.space_after = Pt(7)
    doc.styles['Heading 1'].font.color.rgb = RGBColor.from_string('20374C')
    doc.styles['Heading 1'].font.size = Pt(19)
    count = 0
    with open(input_path, encoding='utf-8') as f:
        for line_no, line in enumerate(f, 1):
            if not line.strip():
                continue
            page = json.loads(line)
            if page.get('source') == 'error':
                raise ValueError(f'Page {page.get("page", line_no)} failed OCR: {page.get("note")}')
            if count:
                doc.add_page_break()
            count += 1
            blocks = page.get('blocks') or []
            md_tables = tables_in(page.get('markdown'))
            table_blocks = [b for b in blocks if b.get('label') == 'Table']
            # Some versions may only put structured HTML in page.markdown.
            # Only use ordinal matching if the number of tables agrees.
            table_index = 0
            if not blocks:
                raise ValueError(f'JSONL line {line_no}: no layout blocks; cannot preserve reading order')
            for block in blocks:
                label, text = block.get('label'), block.get('text') or ''
                if label == 'Table':
                    found = tables_in(text)
                    if not found:
                        if len(md_tables) != len(table_blocks):
                            raise ValueError(f'JSONL line {line_no}: table HTML missing or ambiguous')
                        found = [md_tables[table_index]]
                    for table in found:
                        if table.find('table'):
                            raise ValueError('Nested tables are not supported')
                        add_table(doc, table)
                    table_index += 1
                elif text.strip():
                    if label == 'Section-Header':
                        doc.add_heading(re.sub(r'^#+\s*', '', text.strip()), level=1)
                    else:
                        p = doc.add_paragraph(text)
                        if label == 'Caption':
                            p.paragraph_format.keep_with_next = True
                            for run in p.runs:
                                run.bold = True
    if not count:
        raise ValueError('No JSONL pages found')
    doc.save(output_path)
    return doc


if __name__ == '__main__':
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('input', type=Path)
    p.add_argument('output', type=Path)
    args = p.parse_args()
    convert(args.input, args.output)
    print(f'Created {args.output}')
