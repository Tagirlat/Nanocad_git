from typing import Callable
from fastapi import FastAPI, Request
import time
import uvicorn

app = FastAPI()

@app.middleware("http")
async def me(request: Request, call_next: Callable):
    start = time.perf_counter()
    response = await call_next(request)
    end = time.perf_counter() - start
    print(f"time request: {end}")
    # TODO logging
    return response

"""Кладбища"""
@app.get("/cemeteries", tags=["Кладбища"], summary="Получить кладбища")
async def get_cemeteries():
    return

"""Участки"""
@app.get("/cemeteries/region", tags=["Участки"], summary="Получить участок")
async def get_regions():
    return

"""Блоки"""
@app.get("/cemeteries/regions/blocks", tags=["Блоки"], summary="Получить блок")
async def get_blocks():
    return

"""Объекты"""
@app.get("/cemeteries/regions/blocks/objects", tags=["Объекты"], summary="Получить объекты")
async def get_objects():
    return

"""Могилы"""
@app.get("/cemeteries/regions/blocks/objects/graves", tags=["Могилы"], summary="Получить могилы")
async def get_graves():
    return

"""Дороги"""
@app.get("/cemeteries/regions/blocks/objects/ways", tags=["Дороги"], summary="Получить дороги")
async def get_ways():
    return

"""Другое"""
@app.get("/cemeteries/regions/blocks/objects/other", tags=["Другое"], summary="Получить другое")
async def get_other():
    return


if __name__ == "__main__":
    uvicorn.run("main:app", reload=True, host="0.0.0.0", port=8000)