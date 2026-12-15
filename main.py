from html import escape
from pathlib import Path
from urllib.parse import quote

from fastapi import FastAPI, Request
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import HTMLResponse, Response
from fastapi.staticfiles import StaticFiles

from builder import build, prepare_image

BASE = Path(__file__).parent
SLIDES = 10  # сколько слайдов с содержимым доступно в форме
MAX_PHOTO = 10 * 1024 * 1024

app = FastAPI(title="SlideCraft")
app.mount("/static", StaticFiles(directory=BASE / "static"), name="static")

BLOCK = """
<details class="sheet"{open}>
  <summary><span class="n">{n}</span>Слайд {n}<small>текст и до двух фото</small></summary>
  <div class="split">
    <div>
      <label>Заголовок <input name="title_{i}" maxlength="60" placeholder="Например: Климат"></label>
      <label>Текст, каждый пункт с новой строки
        <textarea name="text_{i}" rows="7" maxlength="600" placeholder="Умеренно континентальный климат&#10;Осадков 400–800 мм в год"></textarea></label>
    </div>
    <div class="photos">
      <label>Фото 1 <input type="file" name="photo_a_{i}" accept="image/*"></label>
      <label>Фото 2, если нужно <input type="file" name="photo_b_{i}" accept="image/*"></label>
    </div>
  </div>
</details>"""


@app.get("/", response_class=HTMLResponse)
def index():
    blocks = "".join(
        BLOCK.format(i=i, n=i + 2, open=" open" if i == 0 else "") for i in range(SLIDES)
    )
    return (BASE / "static" / "index.html").read_text("utf-8").replace("{{slides}}", blocks)


def error(message: str):
    return HTMLResponse(
        '<meta charset="utf-8"><link rel="stylesheet" href="/static/style.css">'
        f'<main><div class="sheet note"><h2>Презентация не создана</h2><p>{escape(message)}</p>'
        "<p>Нажмите «Назад» в браузере, чтобы исправить форму.</p></div></main>",
        status_code=400,
    )


async def read_photo(upload):
    if upload is None or isinstance(upload, str) or not upload.filename:
        return None
    data = await upload.read(MAX_PHOTO + 1)
    if len(data) > MAX_PHOTO:
        raise ValueError(f"Файл «{upload.filename}» больше 10 МБ.")
    try:
        return await run_in_threadpool(prepare_image, data)
    except Exception:
        raise ValueError(f"Файл «{upload.filename}» не открывается как фото. Загрузите JPG или PNG.")


@app.post("/create")
async def create(request: Request):
    form = await request.form()

    def field(name, limit):
        value = form.get(name, "")
        return "".join(c for c in value if c >= " " or c in "\r\n\t")[:limit].strip()

    title = field("title", 80)
    if not title:
        return error("Укажите тему презентации.")

    try:
        slides = [{"cover": await read_photo(form.get("cover"))}]
        for i in range(SLIDES):
            heading = field(f"title_{i}", 60)
            text = [s.strip() for s in field(f"text_{i}", 700).splitlines() if s.strip()]
            photos = [await read_photo(form.get(f"photo_{k}_{i}")) for k in "ab"]
            photos = [p for p in photos if p]
            if len(text) > 12:
                raise ValueError(f"Слайд {i + 2}: не больше 12 пунктов.")
            if heading or text or photos:
                slides.append({"title": heading or " ", "text": text, "photos": photos})
    except ValueError as exc:
        return error(str(exc))

    data = await run_in_threadpool(
        build, title, field("author", 80), slides, field("ending", 60)
    )
    safe = "".join(c for c in title if c.isalnum() or c in " -_").strip() or "presentation"
    return Response(
        data,
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(safe)}.pptx"},
    )
