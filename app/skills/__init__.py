"""Danh sách kỹ năng đang chạy được."""
from .bao_cao import skill as bao_cao

SKILLS = {bao_cao.META["id"]: bao_cao}


def get_skill(skill_id):
    return SKILLS[skill_id]
