#!/usr/bin/env bash
# convert.sh — воспроизводимая конвертация Typst → DOCX
# Путь: tydo 0.1.1 (OMML-формулы) + патченный modern-g7-32 + pandoc 3.14
# Использование: ./convert.sh input.typ output.docx [--root DIR] [--render]
set -euo pipefail

HERE="$(cd "$(dirname "$0")" && pwd)"
VENV_PY="$HERE/.venv/bin/python"
TYDO="$HERE/.venv/bin/tydo"

usage() {
  cat <<'USAGE'
Использование: ./convert.sh input.typ output.docx [опции]

Обязательные:
  input.typ            исходник Typst
  output.docx          результат (лог пишется рядом: output.docx.log)

Навигация/окружение:
  --root DIR           корень проекта (поиск картинок, библиографии); по умолчанию
                        каталог входного файла
  --render             дополнительно отрендерить DOCX в PDF через LibreOffice

Отключение стадий конвейера:
  --no-fix-styles      не применять типографику (шаг 5)
  --no-repair          не восстанавливать figure с grid() (шаг 4)
  --no-bib-heading     не вставлять заголовок списка литературы
  --no-page-breaks     не ставить разрыв страниц между главами

Типографика (значения по умолчанию — ГОСТ 7.32-2017 / modern-g7-32):
  --font-main NAME     шрифт основного стиля                 (Times New Roman)
  --size-main PT       кегль основного стиля                 (14)
  --font-caption NAME  шрифт подписей рисунков и таблиц      (Times New Roman)
  --size-caption PT    кегль подписей                        (12)
  --size-bib PT        кегль списка литературы                (14)
  --indent CM          отступ первой строки                  (1.25)
  --line-spacing X     межстрочный интервал                  (1.5)
  --margin-l CM        левое поле                            (3.0)
  --margin-r CM        правое поле                           (1.5)
  --margin-t CM        верхнее поле                          (2.0)
  --margin-b CM        нижнее поле                           (2.0)
  --bib-heading TEXT   заголовок списка литературы
                       (СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ; если заголовок уже
                        есть в документе — не дублируется)
USAGE
  exit 1
}

[ $# -lt 2 ] && usage
IN="$1"; OUT="$2"; shift 2
ROOT="$PWD"; ROOT_SET=0
RENDER=0
FIX_STYLES=1
REPAIR=1
# Типографика (default — ГОСТ 7.32 / modern-g7-32)
FONT_MAIN="Times New Roman"; SIZE_MAIN=14
FONT_CAPTION="Times New Roman"; SIZE_CAPTION=12; SIZE_BIB=14
INDENT=1.25; LINE_SPACING=1.5
MARGIN_L=3.0; MARGIN_R=1.5; MARGIN_T=2.0; MARGIN_B=2.0
BIB_HEADING="СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"
NO_BIB_HEADING=0; NO_PAGE_BREAKS=0
while [ $# -gt 0 ]; do
  case "$1" in
    --root) ROOT="$(cd "$2" && pwd)"; ROOT_SET=1; shift 2;;
    --render) RENDER=1; shift;;
    --no-fix-styles) FIX_STYLES=0; shift;;
    --no-repair) REPAIR=0; shift;;
    --font-main) FONT_MAIN="$2"; shift 2;;
    --size-main) SIZE_MAIN="$2"; shift 2;;
    --font-caption) FONT_CAPTION="$2"; shift 2;;
    --size-caption) SIZE_CAPTION="$2"; shift 2;;
    --size-bib) SIZE_BIB="$2"; shift 2;;
    --indent) INDENT="$2"; shift 2;;
    --line-spacing) LINE_SPACING="$2"; shift 2;;
    --margin-l) MARGIN_L="$2"; shift 2;;
    --margin-r) MARGIN_R="$2"; shift 2;;
    --margin-t) MARGIN_T="$2"; shift 2;;
    --margin-b) MARGIN_B="$2"; shift 2;;
    --bib-heading) BIB_HEADING="$2"; shift 2;;
    --no-bib-heading) NO_BIB_HEADING=1; shift;;
    --no-page-breaks) NO_PAGE_BREAKS=1; shift;;
    *) echo "Неизвестная опция: $1"; usage;;
  esac
done

[ -f "$IN" ] || { echo "ОШИБКА: входной файл не найден: $IN"; exit 1; }
IN="$(realpath -m "$IN")"
[ "$ROOT_SET" = 0 ] && ROOT="$(dirname "$IN")"
OUT="$(realpath -m "$OUT")"
mkdir -p "$(dirname "$OUT")"
LOG="$OUT.log"
exec > >(tee -a "$LOG") 2>&1

log() { echo "[$(date +%H:%M:%S)] $*"; }

# --- 1. Проверка инструментов -------------------------------------------
command -v typst >/dev/null || { log "ОШИБКА: typst не в PATH"; exit 1; }
[ -x "$TYDO" ] || { log "ОШИБКА: tydo не установлен. Запустите setup.sh"; exit 1; }
[ -x "$VENV_PY" ] || { log "ОШИБКА: нет venv. Запустите setup.sh"; exit 1; }
PANDOC="$(command -v pandoc || true)"
if [ -n "$PANDOC" ]; then
  PVER="$(pandoc --version | head -1 | grep -oE '[0-9]+\.[0-9]+' | head -1)"
  log "pandoc: $PVER (требуется >= 3.14)"
else
  log "ВНИМАНИЕ: pandoc не найден — tydo может отказаться работать"
fi
log "typst: $(typst --version | head -1)"
log "tydo: $($TYDO --version 2>/dev/null | head -1)"

# --- 2. Патченный modern-g7-32 -------------------------------------------
# Причина патча: show figure: pad.with(bottom: 0.5em) ломает figure
# в HTML-экспорте typst -> tydo не находит <figure> и падает.
PKG_CACHE="${TYPST_PACKAGE_PATH:-$HOME/.cache/typst/packages/preview}"
PATCHED_DIR="$HERE/patched_pkgs"
# Первый запуск: пакета может не быть в кэше — скачиваем минимальной
# компиляцией (import триггерит загрузку из Universe в стандартный кэш).
if [ ! -d "$PKG_CACHE/modern-g7-32" ]; then
  log "modern-g7-32 отсутствует в кэше — скачиваю пакет (первый запуск)..."
  _pf="$(mktemp)"
  printf '#import "@preview/modern-g7-32:0.2.0"\n' > "$_pf"
  typst compile "$_pf" "$_pf.pdf" >/dev/null 2>&1 || true
  rm -f "$_pf" "$_pf.pdf"
fi
log "Подготовка patched modern-g7-32..."
if [ -d "$PKG_CACHE/modern-g7-32" ]; then
  for VER in $(ls "$PKG_CACHE/modern-g7-32"); do
    SRC="$PKG_CACHE/modern-g7-32/$VER"
    DST="$PATCHED_DIR/preview/modern-g7-32/$VER"
    mkdir -p "$DST"
    cp -r "$SRC/." "$DST/"
    STYLE="$DST/src/style.typ"
    HEADINGS="$DST/src/component/headings.typ"
    PATCHED_ANY=0
    if grep -qE '^[[:space:]]*show figure:' "$STYLE"; then
      sed -E 's/^([[:space:]]*)(show figure:.*)$/\1\/\/ patched by convert.sh: \2/' "$STYLE" > "$STYLE.tmp" && mv "$STYLE.tmp" "$STYLE"
      log "  modern-g7-32/$VER: show figure правило закомментировано"
      PATCHED_ANY=1
    fi
    # Заголовки: HTML-экспорт съедает heading, обёрнутый в pad/align/upper
    # (проверено бисекцией). Пропускаем обёртки напролет.
    if [ -f "$HEADINGS" ] && grep -q 'pad(it, left: indent)' "$HEADINGS"; then
      sed -i 's/pad(it, left: indent)/it \/\/ HTML-safe: pad removed/; s/structure-heading-style(it)/it \/\/ HTML-safe: align+upper removed/' "$HEADINGS"
      log "  modern-g7-32/$VER: обёртки заголовков убраны (HTML-safe)"
      PATCHED_ANY=1
    fi
    [ "$PATCHED_ANY" = 1 ] || log "  modern-g7-32/$VER: патч не требуется"
  done
fi
export TYPST_PACKAGE_PATH="$PATCHED_DIR"

# --- 3. Конвертация -------------------------------------------------------
log "Конвертация: $IN -> $OUT (root: $ROOT)"
cd "$ROOT"
if ! "$TYDO" "$(basename "$IN")" -o "$(realpath -m "$OUT")" --root "$ROOT" 2>&1; then
  log "ОШИБКА: tydo завершился с ошибкой. Смотрите $LOG"
  exit 1
fi
[ -s "$OUT" ] || { log "ОШИБКА: выходной DOCX пуст или не создан"; exit 1; }

# --- 4. Восстановление grid-фигур ------------------------------------------
if [ "$REPAIR" = 1 ]; then
  log "Восстановление grid-фигур (HTML-экспорт их теряет)..."
  "$VENV_PY" "$HERE/repair_grids.py" "$IN" "$OUT" "$OUT" "$ROOT" || log "ПРЕДУПРЕЖДЕНИЕ: repair_grids.py не сработал"
fi

# --- 5. Типографика --------------------------------------------------------
if [ "$FIX_STYLES" = 1 ]; then
  log "Применение типографики (GOST/шаблон)..."
  STYLE_ARGS=("$OUT" "$OUT"
    --font-main "$FONT_MAIN" --size-main "$SIZE_MAIN"
    --font-caption "$FONT_CAPTION" --size-caption "$SIZE_CAPTION"
    --size-bib "$SIZE_BIB"
    --indent "$INDENT" --line-spacing "$LINE_SPACING"
    --margin-l "$MARGIN_L" --margin-r "$MARGIN_R" --margin-t "$MARGIN_T" --margin-b "$MARGIN_B"
    --bib-heading "$BIB_HEADING")
  [ "$NO_BIB_HEADING" = 1 ] && STYLE_ARGS+=(--no-bib-heading)
  [ "$NO_PAGE_BREAKS" = 1 ] && STYLE_ARGS+=(--no-page-breaks)
  "$VENV_PY" "$HERE/style_fix.py" "${STYLE_ARGS[@]}" || log "ПРЕДУПРЕЖДЕНИЕ: style_fix.py не сработал"
fi

# --- 6. Валидация ---------------------------------------------------------
log "Валидация результата..."
"$VENV_PY" "$HERE/validate.py" "$IN" "$OUT" || {
  log "ПРЕДУПРЕЖДЕНИЕ: валидация не пройдена полностью (см. выше)"
}

# --- 7. Опциональный рендер -----------------------------------------------
if [ "$RENDER" = 1 ]; then
  if command -v soffice >/dev/null; then
    log "Рендер DOCX->PDF (LibreOffice)..."
    soffice --headless --convert-to pdf --outdir "$(dirname "$OUT")" "$OUT" 2>&1 | tail -1
  else
    log "LibreOffice не найден — рендер пропущен"
  fi
fi
log "ГОТОВО: $OUT"
