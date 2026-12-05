"""Khuôn JSON mà LLM phải trả."""
from pydantic import BaseModel, ValidationInfo, model_validator

from . import core


class ChiTieu(BaseModel):
    ten_goc: str
    ma: str | None = None  # mã trong danh mục, null nếu chỉ tiêu lạ
    muc: str | None = None


class ChiTieuList(BaseModel):
    ky_bao_cao: str
    thang: int
    nam: int
    han_nop: str | None = None
    chi_tieu: list[ChiTieu]


class Chon(BaseModel):
    ma: str
    ky: str  # "nay" | "truoc"
    ma_o: str | None = None  # locator trong danh sách ứng viên, null nếu không có ô phù hợp
    quote: str | None = None  # bắt buộc với đoạn văn/trang
    gia_tri: str | None = None  # số đúng như trong quote
    ly_do: str = ""


class ChonNhieu(BaseModel):
    chon: list[Chon]

    @model_validator(mode="after")
    def trong_ung_vien(self, info: ValidationInfo):
        """LLM chọn ngoài danh sách hoặc trích sai thì bị yêu cầu làm lại."""
        cands = (info.context or {}).get("cands")
        if cands is not None and (errors := core.validate_picks(self.chon, cands)):
            raise ValueError("; ".join(errors))
        return self


class Muc(BaseModel):
    tieu_de: str
    noi_dung: str


class BanThuyetMinh(BaseModel):
    muc: list[Muc]
