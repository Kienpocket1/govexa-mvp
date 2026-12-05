"""Giả lập cách Cơ sở tri thức (WeKnora) cắt bảng markdown thành đoạn, như đã thấy qua read_document:
đoạn đầu giữ tên biểu + hàng tiêu đề cột; đoạn sau lấy hàng ĐẦU của bảng (thường là tên biểu) làm tiêu đề markdown,
mất hàng tiêu đề cột."""


def chunks(md, size=512):
    out, cur, head = [], [], None
    for line in md.splitlines():
        if line.startswith("|") and head is None:
            head = line
        elif not line.startswith("|"):
            head = None
        if cur and sum(len(x) + 1 for x in cur) + len(line) > size:
            out.append("\n".join(cur))
            cur = [head, "|" + " --- |" * (head.count("|") - 1)] if head and line.startswith("|") and line != head else []
        cur.append(line)
    if cur:
        out.append("\n".join(cur))
    return out


def read_document(md, size=512):
    """Kết quả read_document: mọi đoạn theo thứ tự, mỗi đoạn trong <content>."""
    return "\n".join(f'<chunk index="{i}"><content>{c}\n</content>\n</chunk>' for i, c in enumerate(chunks(md, size)))
