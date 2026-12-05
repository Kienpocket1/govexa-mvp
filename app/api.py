"""REST API của GOVEXA demo."""
import uuid
from pathlib import Path

from fastapi import APIRouter, Depends, File, Form, HTTPException, Request, Response, UploadFile
from fastapi.responses import FileResponse
from pydantic import BaseModel

from . import auth, config, db, runner
from .skills import SKILLS, get_skill

router = APIRouter(prefix="/api")
MAX_FILE = 20 * 1024 * 1024
SAMPLES = {"bao-cao": config.DATA / "samples" / "bao_cao_T10"}


class LoginIn(BaseModel):
    username: str
    password: str


class ItemIn(BaseModel):
    ky_nay: str
    note: str | None = None


@router.post("/login")
def login(body: LoginIn, response: Response):
    token = auth.login(body.username, body.password)
    if not token:
        raise HTTPException(401, "Sai tên đăng nhập hoặc mật khẩu")
    response.set_cookie("govexa_session", token, httponly=True, samesite="lax", max_age=auth.SESSION_IDLE)
    return {"ok": True}


@router.post("/logout")
def logout(request: Request, response: Response):
    auth.logout(request.cookies.get("govexa_session"))
    response.delete_cookie("govexa_session")
    return {"ok": True}


@router.get("/me")
def me(user=Depends(auth.current_user)):
    return {"name": user["full_name"], "role": user["role"], "department": user["department"],
            "call": user["call"], "mode": config.mode(), "model": config.LLM_MODEL}


@router.get("/skills")
def skills(user=Depends(auth.current_user)):
    return [{"id": s.META["id"], "title": s.META["title"]} for s in SKILLS.values() if auth.can_run(user, s.META)]


def _load_run(run_id, user):
    run = db.get_run(run_id)
    if run is None:
        raise HTTPException(404, "Không tìm thấy")
    if not auth.can_access(user, run):
        raise HTTPException(403, "Không có quyền")
    return run


@router.get("/runs")
def runs(user=Depends(auth.current_user)):
    return db.list_runs(user)


@router.post("/runs")
async def create_run(skill: str = Form(...), sample: bool = Form(False), files: list[UploadFile] = File(default=[]),
                     user=Depends(auth.current_user)):
    if skill not in SKILLS:
        raise HTTPException(404, "Kỹ năng chưa hoạt động")
    meta = get_skill(skill).META
    if not auth.can_run(user, meta):
        raise HTTPException(403, "Không có quyền dùng kỹ năng này")
    if not sample and not files:
        raise HTTPException(400, "Chưa có tệp")

    uploads = []
    for f in files:
        ext = Path(f.filename or "").suffix.lower()
        if ext not in meta["accept"]:
            raise HTTPException(400, f"Không nhận định dạng {ext or 'này'}")
        data = await f.read()
        if len(data) > MAX_FILE:
            raise HTTPException(400, f"{f.filename} vượt quá 20 MB")
        uploads.append((Path(f.filename).name, ext, data))

    title = f"{meta['title']} #{'mẫu' if sample else len(uploads)}"
    run_id = db.create_run(user["id"], skill, title)
    if sample:
        for p in sorted(SAMPLES[skill].iterdir()):
            db.add_file(run_id, p.name, p.suffix.lower()[1:], str(p))
    else:
        folder = config.DATA / "uploads" / str(run_id)
        folder.mkdir(parents=True, exist_ok=True)
        for name, ext, data in uploads:
            path = folder / f"{uuid.uuid4().hex}{ext}"
            path.write_bytes(data)
            db.add_file(run_id, name, ext[1:], str(path))
    runner.start(run_id, skill)
    return {"run_id": run_id}


@router.get("/runs/{run_id}")
def get_run(run_id: int, user=Depends(auth.current_user)):
    run = _load_run(run_id, user)
    return {"id": run["id"], "skill": run["skill"], "title": run["title"], "status": run["status"], "steps": run["steps"],
            "draft": run["draft"], "meta": run["meta"], "error": run["error"],
            "files": [{"name": f["name"], "kind": f["kind"]} for f in db.list_files(run_id)],
            "items": [{"id": i["id"], "status": i["status"], "note": i["note"], "has_source": i["chunk_id"] is not None, **i["data"]}
                      for i in db.list_items(run_id)]}


@router.get("/runs/{run_id}/items/{item_id}")
def get_item(run_id: int, item_id: int, user=Depends(auth.current_user)):
    _load_run(run_id, user)
    item = db.get_item(run_id, item_id)
    if item is None:
        raise HTTPException(404, "Không tìm thấy")
    chunk = db.get_chunk(item["chunk_id"]) if item["chunk_id"] else None
    return {"id": item["id"], "status": item["status"], "note": item["note"], "quote": item["quote"], "data": item["data"],
            "locator": chunk["locator"] if chunk else None, "text": chunk["text"] if chunk else None}


@router.patch("/runs/{run_id}/items/{item_id}")
def patch_item(run_id: int, item_id: int, body: ItemIn, user=Depends(auth.current_user)):
    run = _load_run(run_id, user)
    if run["status"] != "cho_duyet":
        raise HTTPException(409, "Chỉ sửa khi đang chờ duyệt")
    item = db.get_item(run_id, item_id)
    if item is None:
        raise HTTPException(404, "Không tìm thấy")
    data = get_skill(run["skill"]).apply_edit(item["data"], body.ky_nay)
    db.update_item(item_id, data, "da_sua", body.note or f"Cán bộ {user['full_name']} đã sửa.")
    return {"ok": True}


@router.post("/runs/{run_id}/approve")
def approve(run_id: int, user=Depends(auth.current_user)):
    run = _load_run(run_id, user)
    if run["status"] != "cho_duyet":
        raise HTTPException(409, "Chỉ duyệt khi đang chờ duyệt")
    db.set_status(run_id, "da_duyet")
    return {"ok": True}


@router.get("/runs/{run_id}/export")
def export(run_id: int, fmt: str = "docx", user=Depends(auth.current_user)):
    run = _load_run(run_id, user)
    if run["status"] != "da_duyet":
        raise HTTPException(409, "Cán bộ phải duyệt trước khi xuất")
    if fmt not in ("docx", "xlsx"):
        raise HTTPException(400, "Định dạng không hỗ trợ")
    folder = config.DATA / "outputs" / str(run_id)
    folder.mkdir(parents=True, exist_ok=True)
    path = get_skill(run["skill"]).export(run, db.list_items(run_id), fmt, folder)
    return FileResponse(path, filename=path.name)
