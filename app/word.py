"""Xuất Word từ mẫu docxtpl."""
from docxtpl import DocxTemplate


def render(template_path, context, out_path) -> None:
    tpl = DocxTemplate(str(template_path))
    tpl.render(context, autoescape=True)
    tpl.save(str(out_path))
