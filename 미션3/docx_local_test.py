import re
from docx import Document


def read_application(path):
    doc = Document(path)
    lines = [p.text.strip() for p in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            lines.append(" ".join(cell.text.strip() for cell in row.cells))

    text = "\n".join(lines)
    names = set(re.findall(r"(?:이름|성명)[ \t:：]*([가-힣]{2,5})(?=\s|$)", text))
    ids = set(re.findall(r"학번[ \t:：]*([0-9]{8})(?=\s|$)", text))
    if len(names) != 1 or len(ids) != 1:
        return {"상태": "확인필요"}
    return {"상태": "추출완료", "이름": names.pop(), "학번": ids.pop()}

from pathlib import Path
from tempfile import TemporaryDirectory

values = ["20261234", "", "202612345", "00005678", "0005678",
          "20261234", "20261234", "20261234"]
with TemporaryDirectory() as folder:
    for i, value in enumerate(values):
        doc = Document()
        if i == 5:
            doc.add_paragraph("이름: 김수맥")
            doc.add_paragraph("학번: " + value)
        else:
            for key, item in [("이름", "" if i == 7 else "김수맥"), ("학번", value)]:
                row = doc.add_table(rows=1, cols=2).rows[0]
                row.cells[0].text, row.cells[1].text = key, item
        if i == 6:
            doc.add_paragraph("학번: 20261235")
        path = Path(folder) / f"case{i}.docx"
        doc.save(path)
        print(i + 1, read_application(path))

