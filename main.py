import re
from html import escape
from pathlib import Path
from urllib.parse import quote

from fastapi import FastAPI, Request
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import HTMLResponse, Response
from fastapi.staticfiles import StaticFiles

from builder import build, prepare_image
from examples import EXAMPLES

BASE = Path(__file__).parent
SLIDES = len(EXAMPLES)
MAX_CUSTOM = 15
MAX_PHOTO = 10 * 1024 * 1024

app = FastAPI(title="SlideCraft")
app.mount("/static", StaticFiles(directory=BASE / "static"), name="static")

BLOCK = """
<details class="sheet" data-slide{open}>
  <summary><span class="n">{n}</span><span>Слайд <span class="num">{n}</span></span><small>пример: {title}</small></summary>
  <div class="split">
    <div>
      <label>Заголовок <input name="title_{i}" maxlength="60" placeholder="{title}"></label>
      <label>Текст, каждый пункт с новой строки
        <textarea name="text_{i}" rows="9" maxlength="700" placeholder="{text}"></textarea></label>
    </div>
    <div class="photos">{photo_a}{photo_b}</div>
  </div>
</details>"""


CUSTOM = """
<details class="sheet" data-slide open>
  <summary><span class="n">0</span><span>Слайд <span class="num">0</span></span><small>свой слайд</small></summary>
  <div class="split">
    <div>
      <label>Заголовок <input name="title_@@" maxlength="60" placeholder="Название слайда"></label>
      <label>Текст, каждый пункт с новой строки
        <textarea name="text_@@" rows="9" maxlength="700" placeholder="Каждый пункт с новой строки"></textarea></label>
    </div>
    <div class="photos">{photo_a}{photo_b}</div>
  </div>
  <button type="button" class="slide-del">Удалить слайд</button>
</details>"""


def drop(name: str, label: str) -> str:
    return (
        f'<label class="drop"><span class="drop-title">{label}</span>'
        f'<input type="file" name="{name}" accept="image/*">'
        '<span class="drop-ok"><img alt=""><span class="drop-info">'
        '<b>✓ Прикреплено</b><span class="drop-name"></span></span>'
        '<button type="button" class="drop-clear">Убрать</button></span></label>'
    )


@app.get("/", response_class=HTMLResponse)
def index():
    blocks = "".join(
        BLOCK.format(
            i=i, n=i + 2, open=" open" if i == 0 else "",
            title=escape(title),
            text=escape("\n".join(lines)).replace("\n", "&#10;"),
            photo_a=drop(f"photo_a_{i}", "Фото 1"),
            photo_b=drop(f"photo_b_{i}", "Фото 2, если нужно"),
        )
        for i, (title, lines) in enumerate(EXAMPLES)
    )
    page = (BASE / "static" / "index.html").read_text("utf-8")
    page = page.replace("{{slides}}", blocks).replace("{{cover}}", drop("cover", "Фото на обложку"))
    custom = CUSTOM.format(photo_a=drop("photo_a_@@", "Фото 1"), photo_b=drop("photo_b_@@", "Фото 2, если нужно"))
    page = page.replace("{{custom_template}}", custom)
    page = page.replace("{{custom_start}}", str(SLIDES)).replace("{{custom_max}}", str(MAX_CUSTOM))
    return page.replace("{{content}}", str(SLIDES)).replace("{{total}}", str(SLIDES + 2))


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


SLIDE_FIELD = re.compile(r"^(?:title|text|photo_a|photo_b)_(\d+)$")


@app.post("/create")
async def create(request: Request):
    form = await request.form()

    def field(name, limit):
        value = form.get(name, "")
        if not isinstance(value, str):
            return ""
        return "".join(c for c in value if c >= " " or c in "\r\n\t")[:limit].strip()

    title = field("title", 80)
    if not title:
        return error("Укажите тему презентации.")

    indices = sorted({int(f.group(1)) for k in form.keys() if (f := SLIDE_FIELD.match(k))})
    if len(indices) > SLIDES + MAX_CUSTOM:
        return error("Слишком много слайдов.")

    try:
        slides = [{"cover": await read_photo(form.get("cover"))}]
        for pos, i in enumerate(indices, start=2):
            heading = field(f"title_{i}", 60)
            text = [s.strip() for s in field(f"text_{i}", 700).splitlines() if s.strip()]
            photos = [await read_photo(form.get(f"photo_{k}_{i}")) for k in "ab"]
            photos = [p for p in photos if p]
            if len(text) > 12:
                raise ValueError(f"Слайд {pos}: не больше 12 пунктов.")
            if heading or text or photos:
                slides.append({"title": heading or " ", "text": text, "photos": photos})
    except ValueError as exc:
        return error(str(exc))

    ending = field("ending", 60) if form.get("with_ending") else ""
    data = await run_in_threadpool(build, title, field("author", 80), slides, ending)
    safe = "".join(c for c in title if c.isalnum() or c in " -_").strip() or "presentation"
    return Response(
        data,
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(safe)}.pptx"},
    )
