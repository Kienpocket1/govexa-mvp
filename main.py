"""Chạy: uvicorn main:app --port 8100"""
from contextlib import asynccontextmanager

from fastapi import FastAPI
from fastapi.staticfiles import StaticFiles

from app import auth, config, db
from app.api import router


@asynccontextmanager
async def lifespan(_app):
    db.init()
    auth.seed_users()
    yield


app = FastAPI(title="GOVEXA demo", lifespan=lifespan)
app.include_router(router)


@app.get("/health")
def health():
    return {"ok": True, "mode": config.mode()}


app.mount("/", StaticFiles(directory=config.ROOT / "frontend", html=True), name="frontend")
