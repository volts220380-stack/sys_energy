# СНЭ для сетевых организаций и производств: технические решения

Презентация, 24 слайда. Версия от 22.12.2026.

- `presentation.pdf` — готовая презентация для просмотра и печати
- `presentation.pptx` — PowerPoint: редактируемые текст, таблицы и схемы, заметки докладчика
- `index.html` — просмотр в браузере (вместе с папкой `assets/`; шрифты загружаются из Google Fonts)
- `project/` — исходники слайдов: `deck.json` (порядок и разделы), `deck.css` (стили), `slides/` (слайды с заметками докладчика в `<aside>`)
- `assets/` — изображения; имя файла соответствует ссылке `/_blob/<имя>` в исходниках
- `tools/build.py` — пересборка `index.html` из исходников: `python3 tools/build.py`
- `tools/build_pptx.js` — пересборка PowerPoint из `index.html`: `node tools/build_pptx.js` (нужны playwright, pptxgenjs, sharp, jszip)

PDF получается печатью `index.html` из Chrome или Chromium (с включённой фоновой графикой).
