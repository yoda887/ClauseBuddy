/**
 * ClauseParser - единый модуль синтаксиса ClauseBuddy.
 * Подключается всеми шаблонами через тег script с src="clause-parser.js"
 * (для template.html VBA подставляет содержимое файла прямо в страницу).
 *
 * Синтаксис строки пункта:
 *   1.  1.1.  1.1.1.   - нумерация (уровень = глубина номера); повтор номера подряд = абзац-продолжение
 *   * ** ***           - маркеры (уровни 2, 3, 4)
 *   а) б)  a) b)       - буквенный список (уровень 2)
 *   і. іі.  i. ii.     - римский список (уровень 3)
 *   <b> <i> <u>        - форматирование
 *   [слово]            - поле для заполнения;  [ref:...] - перекрёстная ссылка
 *
 * Режимы formatInline: 'view' (карточки), 'chips' (окно вставки), 'editor' (редактор).
 *
 * Ниже - общие функции для всех шаблонов (классы, экранирование, события).
 * Совместим с WebBrowser (IE): только ES3.
 */
var ClauseParser = {
    parseLine: function(line, lastNum, hasActiveTitle, isNumbered) {
        if (isNumbered === undefined) isNumbered = true;
        var trimmed = line.replace(/^\s+|\s+$/g, '');
        if (trimmed === '') return null;

        var bulletMatch = trimmed.match(/^(\*{1,5})\s+(.*)$/);
        var numMatch    = trimmed.match(/^(\d+(?:\.\d+)*\.)\s+(.*)$/);
        var romanMatch  = trimmed.match(/^((?:i{1,3}|iv|v|vi{0,3}|ix|x|і{1,3}|іv|v|vі{0,3}|іx|x)[\.\)])\s+(.*)$/i);
        var alphaMatch  = trimmed.match(/^([a-zа-яіїєґ][\.\)])\s+(.*)$/i);

        var lvl = 1;
        var prefixType = 'none';
        var prefixText = '';
        var cleanText = trimmed;
        var rawNum = '';
        var isContinuation = false;

        if (bulletMatch) {
            var starCount = bulletMatch[1].length;
            lvl = starCount + 1;
            prefixType = 'bullet';
            cleanText = bulletMatch[2];
            var bullets = ['•', '○', '▪', '▫'];
            prefixText = bullets[Math.min(starCount - 1, 3)];

        } else if (romanMatch) {
            lvl = 3;
            prefixType = 'roman';
            prefixText = romanMatch[1];
            cleanText = romanMatch[2];

        } else if (alphaMatch) {
            lvl = 2;
            prefixType = 'alpha';
            prefixText = alphaMatch[1];
            cleanText = alphaMatch[2];

        } else if (numMatch) {
            rawNum = numMatch[1];
            cleanText = numMatch[2];
            var parts = rawNum.split('.');
            var depth = 0;
            for (var p = 0; p < parts.length; p++) {
                if (parts[p].length > 0) depth++;
            }
            lvl = depth;
            prefixType = 'number';

            var displayNum = hasActiveTitle ? ('1.' + rawNum) : rawNum;

            if (rawNum === lastNum) {      // повтор номера (любого уровня) - абзац-продолжение этого пункта
                isContinuation = true;
                prefixText = '';
            } else {
                prefixText = displayNum;
            }
        }

        return {
            level: Math.min(lvl, 4),
            prefixType: prefixType,
            prefixText: isNumbered ? prefixText : '',
            rawNum: rawNum,
            cleanText: cleanText,
            isContinuation: isContinuation
        };
    },

    formatInline: function(text, mode) {
        if (!text) return '';
        var segs = ClauseParser.scanBrackets(text);
        var out = '';
        for (var i = 0; i < segs.length; i++) {
            var sg = segs[i];
            if (sg.type === 'text') {
                out += ClauseParser.formatTags(sg.raw, mode);
            } else if (mode === 'editor') {
                // Редактор: символы остаются как набраны (подложка должна совпадать с текстом)
                out += "<span class='" + (sg.type === 'ref' ? 'cb-ref' : 'cb-placeholder') + "'>" + escapeHtml(sg.raw) + "</span>";
            } else if (sg.type === 'ref') {
                var target = sg.inner.replace(/^ref:\s*/i, '');
                if (mode === 'chips') {
                    out += '<span class="clickable-highlight cb-ref-highlight" data-initial-word="ref:' + escapeHtml(target) + '">' + escapeHtml(target) + '</span>';
                } else {
                    out += "<span class='card-ref'>" + escapeHtml(target) + "</span>";
                }
            } else {
                var w = sg.inner.replace(/^\s+|\s+$/g, '');
                if (w === '') {
                    out += escapeHtml(sg.raw);
                } else if (mode === 'chips') {
                    out += '<span class="clickable-highlight" data-initial-word="' + escapeHtml(w) + '">' + escapeHtml(w) + '</span>';
                } else {
                    out += "<span class='card-placeholder'>" + escapeHtml(ClauseParser.placeholderLabel(w)) + "</span>";
                }
            }
        }
        return out;
    },

    // <b> <i> <u> <sup>: в редакторе - видимые теги серым, в остальных режимах - форматирование
    formatTags: function(text, mode) {
        var safe = escapeHtml(text);
        var tags = ['b', 'i', 'u', 'sup'];
        for (var t = 0; t < tags.length; t++) {
            var open = new RegExp('&lt;' + tags[t] + '&gt;', 'gi'), close = new RegExp('&lt;\\/' + tags[t] + '&gt;', 'gi');
            if (mode === 'editor') {
                safe = safe.replace(open, "<span class='cb-tag'>&lt;" + tags[t] + "&gt;</span>")
                           .replace(close, "<span class='cb-tag'>&lt;/" + tags[t] + "&gt;</span>");
            } else {
                safe = safe.replace(open, '<' + tags[t] + '>').replace(close, '</' + tags[t] + '>');
            }
        }
        return safe;
    },

    // Разбивает строку на текст, поля [..] и ссылки [ref:..] с учётом вложенных скобок
    scanBrackets: function(text) {
        var segs = [], i = 0, start = 0, n = text.length;
        while (i < n) {
            if (text.charAt(i) === '[') {
                var depth = 0, j = i;
                for (; j < n; j++) {
                    var ch = text.charAt(j);
                    if (ch === '[') depth++;
                    else if (ch === ']') { depth--; if (depth === 0) break; }
                }
                if (j < n && j > i + 1) {
                    if (i > start) segs.push({ type: 'text', raw: text.substring(start, i) });
                    var inner = text.substring(i + 1, j);
                    segs.push({ type: /^ref:/i.test(inner) ? 'ref' : 'ph', raw: text.substring(i, j + 1), inner: inner });
                    i = j + 1; start = i;
                    continue;
                }
            }
            i++;
        }
        if (start < n) segs.push({ type: 'text', raw: text.substring(start) });
        return segs;
    },

    // Варианты поля: "Mr.|Mrs.|Компанія[ТОВ|ПАТ]" -> [{label:'Mr.'}, {label:'Mrs.'}, {label:'Компанія', children:[...]}]
    // Пустой массив - обычное поле без вариантов
    parseOptions: function(inner) {
        var parts = [], depth = 0, cur = '', i, k;
        for (i = 0; i < inner.length; i++) {
            var ch = inner.charAt(i);
            if (ch === '[') depth++;
            if (ch === ']') depth--;
            if (ch === '|' && depth === 0) { parts.push(cur); cur = ''; } else cur += ch;
        }
        parts.push(cur);
        var hasSub = false;
        for (k = 0; k < parts.length; k++) if (/\[.*\]\s*$/.test(parts[k])) hasSub = true;
        if (parts.length < 2 && !hasSub) return [];
        var opts = [];
        for (k = 0; k < parts.length; k++) {
            var p = parts[k].replace(/^\s+|\s+$/g, ''), b = p.indexOf('[');
            if (b > 0 && p.charAt(p.length - 1) === ']') {
                var subs = ClauseParser.parseOptions(p.substring(b + 1, p.length - 1) + '|');
                opts.push({ label: p.substring(0, b).replace(/\s+$/, ''), children: subs });
            } else if (p !== '') {
                opts.push({ label: p });
            }
        }
        return opts;
    },

    // ================= Таблицы =================
    // Строки, начинающиеся с "|", образуют таблицу. Ячейки разделяются "|" (кроме "|" внутри [..]).
    // Ячейка ">" - объединена с левой, "^" - объединена с верхней.
    isTableLine: function(line) { return /^\s*\|/.test(line || ''); },

    splitCells: function(line) {
        var t = String(line).replace(/^\s+|\s+$/g, ''), cells = [], cur = '', depth = 0, i;
        if (t.charAt(0) === '|') t = t.substring(1);
        for (i = 0; i < t.length; i++) {
            var ch = t.charAt(i);
            if (ch === '[') depth++;
            else if (ch === ']' && depth > 0) depth--;
            if (ch === '|' && depth === 0) { cells.push(cur); cur = ''; } else cur += ch;
        }
        if (cur.replace(/\s+/g, '') !== '' || !cells.length) cells.push(cur);   // хвостовой "|" не создаёт ячейку
        for (i = 0; i < cells.length; i++) cells[i] = cells[i].replace(/^\s+|\s+$/g, '');
        return cells;
    },

    // lines -> { rows, cols, cells[r][c] = { text, colspan, rowspan, covered } }
    parseTable: function(lines) {
        var grid = [], cols = 0, r, c;
        for (r = 0; r < lines.length; r++) {
            var cs = ClauseParser.splitCells(lines[r]);
            grid.push(cs);
            if (cs.length > cols) cols = cs.length;
        }
        var cells = [];
        for (r = 0; r < grid.length; r++) {
            cells.push([]);
            for (c = 0; c < cols; c++) {
                var t = c < grid[r].length ? grid[r][c] : '';
                cells[r].push({ text: t, colspan: 1, rowspan: 1, covered: false, mark: (t === '>' || t === '^') ? t : '' });
            }
        }
        // Владельцы объединений: ">" справа от ячейки - colspan, строка ниже из "^" и ">" - rowspan
        var owned = [];
        for (r = 0; r < cells.length; r++) { owned.push([]); for (c = 0; c < cols; c++) owned[r].push(false); }
        for (r = 0; r < cells.length; r++) {
            for (c = 0; c < cols; c++) {
                var cell = cells[r][c];
                if (owned[r][c]) { cell.covered = true; continue; }
                if (cell.mark) cell.text = '';                     // ">"/"^" без владельца - пустая ячейка
                var k = c + 1;
                while (k < cols && cells[r][k].mark === '>' && !owned[r][k]) { cell.colspan++; k++; }
                var m = r + 1;
                while (m < cells.length && cells[m][c].mark === '^' && !owned[m][c]) {
                    var ok = true;
                    for (k = 1; k < cell.colspan; k++) if (cells[m][c + k].mark !== '>' || owned[m][c + k]) ok = false;
                    if (!ok) break;
                    cell.rowspan++; m++;
                }
                for (m = r; m < r + cell.rowspan; m++)
                    for (k = c; k < c + cell.colspan; k++)
                        if (m !== r || k !== c) owned[m][k] = { r: r, c: c };
            }
        }
        return { rows: cells.length, cols: cols, cells: cells };
    },

    // Текст пункта -> блоки: { type:'line', line, index } или { type:'table', lines, table, index }
    blocks: function(text) {
        var lines = String(text || '').replace(/\r/g, '').split('\n'), out = [], i = 0;
        while (i < lines.length) {
            if (ClauseParser.isTableLine(lines[i])) {
                var start = i, tl = [];
                while (i < lines.length && ClauseParser.isTableLine(lines[i])) tl.push(lines[i++]);
                out.push({ type: 'table', lines: tl, table: ClauseParser.parseTable(tl), index: start });
            } else {
                out.push({ type: 'line', line: lines[i], index: i });
                i++;
            }
        }
        return out;
    },

    // HTML таблицы; cellFn(text, r, c) - содержимое ячейки (по умолчанию formatInline(mode))
    tableHtml: function(table, mode, cls, cellFn) {
        var h = '<table class="' + (cls || 'cb-table') + '" cellspacing="0" cellpadding="0">', r, c;
        for (r = 0; r < table.rows; r++) {
            h += '<tr>';
            for (c = 0; c < table.cols; c++) {
                var cell = table.cells[r][c];
                if (cell.covered) continue;
                h += '<td data-rc="' + r + ',' + c + '"' + (cell.colspan > 1 ? ' colspan="' + cell.colspan + '"' : '') + (cell.rowspan > 1 ? ' rowspan="' + cell.rowspan + '"' : '') + '>' +
                     (cellFn ? cellFn(cell.text, r, c) : ClauseParser.formatInline(cell.text, mode)) + '</td>';
            }
            h += '</tr>';
        }
        return h + '</table>';
    },

    // Таблица -> строки текста (для редактора таблицы)
    tableToLines: function(table) {
        var out = [], r, c;
        for (r = 0; r < table.rows; r++) {
            var row = [];
            for (c = 0; c < table.cols; c++) {
                var cell = table.cells[r][c];
                row.push(cell.covered ? cell.mark || '>' : String(cell.text || '').replace(/\n/g, ' '));
            }
            out.push('| ' + row.join(' | ') + ' |');
        }
        return out;
    },

    // Подпись поля для показа: варианты через " / \"
    placeholderLabel: function(inner) {
        var opts = ClauseParser.parseOptions(inner);
        if (!opts.length) return inner;
        var labels = [];
        for (var i = 0; i < opts.length; i++) labels.push(opts[i].label);
        return labels.join(' / ');
    }
    };

// ================= Общие функции шаблонов ClauseBuddy =================

if (!String.prototype.trim) {
    String.prototype.trim = function () { return this.replace(/^[\s﻿\xA0]+|[\s﻿\xA0]+$/g, ''); };
}

// Команда странице -> ClauseBuddy. Панель справа (1.3+) принимает её через window.external.CbCommand:
// так она доходит и со страниц с пометкой зоны "Интернет". false - канала нет (окно VBA), нужен переход vba:
function cbSend(cmd, arg) {
    try {
        if (window.external) { window.external.CbCommand(String(cmd), arg === undefined || arg === null ? '' : String(arg)); return true; }
    } catch (e) {}
    return false;
}

// Панель справа в Word: щелчок, которым панель забирает фокус у документа, доходит до страницы
// только как mousedown - click теряется, и кнопки "не реагируют". Если click не пришёл,
// повторяем его сами (и dblclick для двойного щелчка); запоздавший настоящий click гасим.
(function () {
    var inPane = false;
    try { inPane = !!window.external && typeof window.external.CbCommand !== 'undefined'; } catch (e) {}
    if (!inPane || !document.addEventListener) return;
    var downEl = null, gotClick = false, upOther = false, timer = null;
    var prevEl = null, prevAt = 0, gotDbl = false, dblTimer = null;
    var synthEl = null, synthAt = 0;
    function now() { return new Date().getTime(); }
    function typing(el) {
        var t = (el.tagName || '').toLowerCase(), ty = (el.type || '').toLowerCase();
        return t === 'textarea' || t === 'select' || t === 'option' ||
            (t === 'input' && ty !== 'checkbox' && ty !== 'radio' && ty !== 'button' && ty !== 'submit');
    }
    // событие мыши от имени страницы; у SVG (значки на кнопках) нет .click() - поэтому dispatchEvent
    function fire(el, type) {
        try {
            var ev = document.createEvent('MouseEvents');
            ev.initMouseEvent(type, true, true, window, 0, 0, 0, 0, 0, false, false, false, false, 0, null);
            el.dispatchEvent(ev);
        } catch (x) {
            try { if (type === 'click' && el.click) el.click(); } catch (y) {}
        }
    }
    document.addEventListener('mousedown', function (e) {
        if (e.button !== 0 || !e.target || e.target.nodeType !== 1) return;
        var el = e.target, t = now();
        if (el === prevEl && t - prevAt < 500) {
            gotDbl = false;
            if (dblTimer) clearTimeout(dblTimer);
            dblTimer = setTimeout(function () {
                dblTimer = null;
                if (!gotDbl && el.parentNode) fire(el, 'dblclick');
            }, 350);
        }
        prevEl = el; prevAt = t;
        if (typing(el)) return;
        downEl = el; gotClick = false; upOther = false;
        if (timer) clearTimeout(timer);
        timer = setTimeout(function () {
            timer = null;
            if (gotClick || upOther || !el.parentNode) return;
            synthEl = el; synthAt = now();
            fire(el, 'click');
        }, 300);
    }, true);
    document.addEventListener('mouseup', function (e) {
        if (downEl && e.target !== downEl) upOther = true;     // выделение/перетаскивание - не щелчок
    }, true);
    document.addEventListener('click', function (e) {
        if (synthEl && e.target === synthEl && now() - synthAt < 1500 && e.detail > 0) {
            synthEl = null;
            e.stopPropagation(); e.preventDefault();             // настоящий click после нашего
            return;
        }
        gotClick = true;
    }, true);
    document.addEventListener('dblclick', function () { gotDbl = true; }, true);
})();

function hasClass(el, cls) {
    if (!el || typeof el.className !== 'string') return false;
    return (' ' + el.className + ' ').indexOf(' ' + cls + ' ') !== -1;
}
function addClass(el, cls) {
    if (el && !hasClass(el, cls)) el.className = (el.className ? el.className + ' ' : '') + cls;
}
function removeClass(el, cls) {
    if (!el || typeof el.className !== 'string') return;
    el.className = (' ' + el.className + ' ').replace(' ' + cls + ' ', ' ').replace(/^\s+|\s+$/g, '');
}
// force: true - добавить, false - убрать, не задан - переключить
function toggleClass(el, cls, force) {
    var add = (force === undefined) ? !hasClass(el, cls) : !!force;
    if (add) addClass(el, cls); else removeClass(el, cls);
}

function escapeHtml(text) {
    if (text === null || text === undefined) return '';
    return String(text).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
                       .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

function addEvent(el, name, fn) {
    if (!el) return;
    if (el.addEventListener) {
        el.addEventListener(name, fn, false);
    } else if (el.attachEvent) {
        el.attachEvent('on' + name, function () {
            var e = window.event;
            e.target = e.srcElement;
            e.preventDefault = function () { e.returnValue = false; };
            e.stopPropagation = function () { e.cancelBubble = true; };
            fn.call(el, e);
        });
    }
}

function getText(el) {
    if (!el) return '';
    return el.textContent !== undefined ? el.textContent : el.innerText;
}
function setText(el, text) {
    if (!el) return;
    if (el.textContent !== undefined) el.textContent = text; else el.innerText = text;
}

// JSON от VBA (в старом режиме IE нет объекта JSON)
function parseJson(text) {
    return window.JSON ? JSON.parse(text) : eval('(' + text + ')');
}

// Поиск без учёта регистра, е = ё
function cbFold(s) {
    return String(s).toLowerCase().replace(/ё/g, 'е');
}

// ================= Тонкий скролл-бар (окна редактора и вставки) =================
// frame - элемент с position:relative/absolute и overflow:hidden; внутри него дочерний div.cview с содержимым.
// Родная полоса прокрутки уходит за правый край frame, поверх рисуется тонкая.
var cbScrollers = [], cbNativeBar = -1;
function cbThinScroll(frame) {
    if (!frame) return null;
    if (!document.getElementById('cbThinScrollCss')) {
        var css = '.cview{position:absolute;top:0;bottom:0;left:0;right:0;overflow-x:hidden;overflow-y:scroll;}' +
            '.cbar{position:absolute;top:4px;bottom:4px;right:3px;width:8px;border-radius:4px;display:none;z-index:900;}' +
            '.cbar.on{display:block;}.cbar:hover{background:#eef2f8;}' +
            '.cthumb{position:absolute;left:1px;right:1px;top:0;min-height:24px;border-radius:3px;background:#c7d3e3;}' +
            '.cbar:hover .cthumb,.cthumb.drag{left:0;right:0;border-radius:4px;background:#97abc7;}';
        var st = document.createElement('style');
        st.id = 'cbThinScrollCss';
        st.type = 'text/css';
        if (st.styleSheet) st.styleSheet.cssText = css; else st.appendChild(document.createTextNode(css));
        document.getElementsByTagName('head')[0].appendChild(st);
    }
    var view = frame.firstChild;
    while (view && !(view.nodeType === 1 && hasClass(view, 'cview'))) view = view.nextSibling;
    if (!view) return null;
    if (cbNativeBar < 0) {
        var d = document.createElement('div');
        d.style.cssText = 'position:absolute;top:-200px;width:100px;height:100px;overflow:scroll;';
        document.body.appendChild(d);
        cbNativeBar = d.offsetWidth - d.clientWidth;
        document.body.removeChild(d);
    }
    view.style.right = (-cbNativeBar) + 'px';
    var bar = document.createElement('div'), thumb = document.createElement('div');
    bar.className = 'cbar'; thumb.className = 'cthumb';
    bar.appendChild(thumb); frame.appendChild(bar);
    var sc = { view: view, bar: bar, thumb: thumb, drag: null };
    sc.update = function () {
        var ch = view.clientHeight, sh = view.scrollHeight;
        var on = sh > ch + 1 && frame.offsetHeight > 0;
        toggleClass(bar, 'on', on);
        if (!on) return;
        var trackH = bar.clientHeight;
        var th = Math.max(24, Math.round(trackH * ch / sh));
        thumb.style.height = th + 'px';
        thumb.style.top = Math.round((trackH - th) * view.scrollTop / (sh - ch)) + 'px';
    };
    addEvent(view, 'scroll', sc.update);
    addEvent(thumb, 'mousedown', function (e) {
        var ev = e || window.event;
        sc.drag = { y: ev.clientY, top: view.scrollTop };
        addClass(thumb, 'drag');
        if (ev.preventDefault) ev.preventDefault();
        if (ev.stopPropagation) ev.stopPropagation(); else ev.cancelBubble = true;
        return false;
    });
    addEvent(bar, 'mousedown', function (e) {
        var ev = e || window.event, t = ev.target || ev.srcElement;
        if (t === thumb) return;
        var r = thumb.getBoundingClientRect();
        view.scrollTop += (ev.clientY < r.top ? -1 : 1) * (view.clientHeight - 40);
    });
    addEvent(bar, 'wheel', function (e) { view.scrollTop += e.deltaY * (e.deltaMode === 1 ? 20 : 1); if (e.preventDefault) e.preventDefault(); });
    if (!cbScrollers.length) {
        addEvent(document, 'mousemove', function (e) {
            var ev = e || window.event;
            for (var i = 0; i < cbScrollers.length; i++) {
                var s = cbScrollers[i];
                if (!s.drag) continue;
                var ch = s.view.clientHeight, sh = s.view.scrollHeight, trackH = s.bar.clientHeight, th = s.thumb.offsetHeight;
                if (trackH - th > 0) s.view.scrollTop = s.drag.top + (ev.clientY - s.drag.y) * (sh - ch) / (trackH - th);
                if (ev.preventDefault) ev.preventDefault();
            }
        });
        addEvent(document, 'mouseup', function () {
            for (var i = 0; i < cbScrollers.length; i++) { cbScrollers[i].drag = null; removeClass(cbScrollers[i].thumb, 'drag'); }
        });
        addEvent(window, 'resize', cbRefreshScrollers);
        // высота содержимого меняется при наборе текста, раскрытии меню и т.п. - лёгкая периодическая сверка
        setInterval(cbRefreshScrollers, 400);
    }
    cbScrollers.push(sc);
    sc.update();
    return sc;
}
function cbRefreshScrollers() { for (var i = 0; i < cbScrollers.length; i++) cbScrollers[i].update(); }

// ================= Импорт выделения из Word (WordOpenXML) в синтаксис ClauseBuddy =================
// xml - Range.WordOpenXML; info - строки "начало текста абзаца<US>номер в документе (ListString)" из VBA.
// Возвращает {name, title, content, lang, stats:{paras, fields, refs, refsText}}.
var ClauseImport = (function () {
    var UK_ALPHA = 'абвгґдеєжзиіїйклмнопрстуфхцчшщюя', EN_ALPHA = 'abcdefghijklmnopqrstuvwxyz';

    function parseXml(text) {
        var doc;
        if (window.DOMParser) {
            doc = new DOMParser().parseFromString(text, 'application/xml');
            if (doc.getElementsByTagName('parsererror').length) throw new Error('XML');
        } else {
            doc = new ActiveXObject('Msxml2.DOMDocument.6.0');
            doc.async = false;
            doc.setProperty('ProhibitDTD', false);
            if (!doc.loadXML(text)) throw new Error(doc.parseError.reason);
        }
        return doc;
    }
    function tag(n) { return n.nodeName; }
    function attr(n, name) { return n ? (n.getAttribute(name) || '') : ''; }
    function kids(n, name) {
        var out = [];
        if (!n) return out;
        for (var c = n.firstChild; c; c = c.nextSibling) if (c.nodeType === 1 && (!name || tag(c) === name)) out.push(c);
        return out;
    }
    function kid(n, name) { var k = kids(n, name); return k.length ? k[0] : null; }
    function onOff(n) {               // <w:b/>, <w:b w:val="0"/>
        if (!n) return false;
        var v = attr(n, 'w:val');
        return !(v === '0' || v === 'false' || v === 'off' || v === 'none');
    }
    function txt(n) { return n.textContent !== undefined ? n.textContent : (n.text || ''); }

    // ---------- части пакета ----------
    function partRoot(doc, partName, rootTag) {
        var parts = doc.getElementsByTagName('pkg:part');
        for (var i = 0; i < parts.length; i++) {
            if (attr(parts[i], 'pkg:name') === partName) {
                var r = parts[i].getElementsByTagName(rootTag);
                return r.length ? r[0] : null;
            }
        }
        var direct = doc.getElementsByTagName(rootTag);       // на случай голого document.xml
        return direct.length ? direct[0] : null;
    }

    function readStyles(root) {
        var map = {};
        if (!root) return map;
        var st = root.getElementsByTagName('w:style');
        for (var i = 0; i < st.length; i++) {
            var s = st[i], pPr = kid(s, 'w:pPr'), numPr = pPr ? kid(pPr, 'w:numPr') : null;
            map[attr(s, 'w:styleId')] = {
                name: attr(kid(s, 'w:name'), 'w:val').toLowerCase(),
                basedOn: attr(kid(s, 'w:basedOn'), 'w:val'),
                numId: numPr ? attr(kid(numPr, 'w:numId'), 'w:val') : '',
                ilvl: numPr && kid(numPr, 'w:ilvl') ? attr(kid(numPr, 'w:ilvl'), 'w:val') : '',
                outline: pPr && kid(pPr, 'w:outlineLvl') ? parseInt(attr(kid(pPr, 'w:outlineLvl'), 'w:val'), 10) : -1
            };
        }
        return map;
    }
    function styleChain(styles, id, key) {
        for (var guard = 0; id && styles[id] && guard < 12; guard++) {
            var v = styles[id][key];
            if (v !== '' && v !== -1 && v !== undefined) return v;
            id = styles[id].basedOn;
        }
        return key === 'outline' ? -1 : '';
    }

    function readNumbering(root) {
        var abs = {}, nums = {};
        if (!root) return { abs: abs, nums: nums };
        var a = root.getElementsByTagName('w:abstractNum');
        for (var i = 0; i < a.length; i++) {
            var lv = {}, lvls = kids(a[i], 'w:lvl');
            for (var k = 0; k < lvls.length; k++) {
                lv[attr(lvls[k], 'w:ilvl')] = { fmt: attr(kid(lvls[k], 'w:numFmt'), 'w:val'), text: attr(kid(lvls[k], 'w:lvlText'), 'w:val') };
            }
            abs[attr(a[i], 'w:abstractNumId')] = lv;
        }
        var n = root.getElementsByTagName('w:num');
        for (var j = 0; j < n.length; j++) nums[attr(n[j], 'w:numId')] = attr(kid(n[j], 'w:abstractNumId'), 'w:val');
        return { abs: abs, nums: nums };
    }

    function listKind(fmt) {
        if (!fmt || fmt === 'none') return '';
        if (fmt === 'bullet') return 'bullet';
        if (/roman/i.test(fmt)) return 'roman';
        if (/letter|lower$|upper$|russian|ukrainian|cardinalText/i.test(fmt) && !/decimal/i.test(fmt)) return 'alpha';
        return 'number';
    }

    // ---------- текст абзаца с форматированием ----------
    function collectRuns(p, ctx) {
        var segs = [];           // {t, b, i, u, sup, hl} | {ref, text} | {field, text}
        var fld = [];            // стек сложных полей
        function emit(seg) {
            if (fld.length) {     // внутри поля: собираем результат поля
                var f = fld[fld.length - 1];
                if (f.mode === 'result') f.result.push(seg);
                return;
            }
            segs.push(seg);
        }
        function runProps(r) {
            var rp = kid(r, 'w:rPr'), va = rp ? attr(kid(rp, 'w:vertAlign'), 'w:val') : '';
            var hl = rp ? attr(kid(rp, 'w:highlight'), 'w:val') : '';
            var u = rp ? kid(rp, 'w:u') : null;
            return {
                b: rp ? onOff(kid(rp, 'w:b')) : false,
                i: rp ? onOff(kid(rp, 'w:i')) : false,
                u: u ? (attr(u, 'w:val') !== 'none') : false,
                sup: va === 'superscript',
                hl: (hl && hl !== 'none') ? hl : ''
            };
        }
        function walk(node) {
            for (var c = node.firstChild; c; c = c.nextSibling) {
                if (c.nodeType !== 1) continue;
                var t = tag(c);
                if (t === 'w:r') run(c);
                else if (t === 'w:hyperlink' || t === 'w:smartTag' || t === 'w:ins' || t === 'w:customXml' || t === 'w:dir' || t === 'w:bdo') walk(c);
                else if (t === 'w:sdt') {
                    var pr = kid(c, 'w:sdtPr'), content = kid(c, 'w:sdtContent');
                    if (pr && kid(pr, 'w:showingPlcHdr') && content) { emit({ field: true, text: txt(content) }); ctx.fields++; }
                    else if (content) walk(content);
                }
                else if (t === 'w:fldSimple') {
                    var before = segs.length, ins = attr(c, 'w:instr');
                    fld.push({ instr: ins, mode: 'result', result: [] });
                    walk(c);
                    finishField(fld.pop());
                }
                else if (t === 'w:bookmarkStart') ctx.bookmarks[attr(c, 'w:name')] = ctx.paraIndex;
                // w:del, w:proofErr, w:pPr и т.п. - пропускаем
            }
        }
        function run(r) {
            var props = runProps(r);
            for (var c = r.firstChild; c; c = c.nextSibling) {
                if (c.nodeType !== 1) continue;
                var t = tag(c);
                if (t === 'w:fldChar') {
                    var type = attr(c, 'w:fldCharType');
                    if (type === 'begin') fld.push({ instr: '', mode: 'instr', result: [] });
                    else if (type === 'separate' && fld.length) fld[fld.length - 1].mode = 'result';
                    else if (type === 'end' && fld.length) finishField(fld.pop());
                } else if (t === 'w:instrText') {
                    if (fld.length) fld[fld.length - 1].instr += txt(c);
                } else if (t === 'w:t') emit(mk(txt(c), props));
                else if (t === 'w:tab' || t === 'w:br' || t === 'w:cr') emit(mk(' ', props));
                else if (t === 'w:noBreakHyphen') emit(mk('-', props));
                else if (t === 'w:softHyphen') { /* мягкий перенос - не нужен */ }
                else if (t === 'w:sym') emit(mk(' ', props));
            }
        }
        function mk(s, pr) { return { t: s, b: pr.b, i: pr.i, u: pr.u, sup: pr.sup, hl: pr.hl }; }
        function fieldText(f) { var s = ''; for (var i = 0; i < f.result.length; i++) s += f.result[i].t || f.result[i].text || ''; return s; }
        function finishField(f) {
            var ins = (f.instr || '').replace(/^\s+|\s+$/g, ''), m;
            if ((m = ins.match(/^(?:REF|PAGEREF)\s+(\S+)/i)) && !/^PAGEREF/i.test(ins)) {
                emit({ ref: m[1], text: fieldText(f) });
            } else if ((m = ins.match(/^MERGEFIELD\s+"?([^"\\]+?)"?(\s|\\|$)/i))) {
                emit({ field: true, text: m[1] }); ctx.fields++;
            } else if (/^(FILLIN|ASK)\b/i.test(ins)) {
                emit({ field: true, text: fieldText(f) || 'поле' }); ctx.fields++;
            } else {
                for (var i = 0; i < f.result.length; i++) emit(f.result[i]);   // прочие поля - их текст
            }
        }
        walk(p);
        return segs;
    }

    // Отрезки -> строка с <b><i><u><sup> и [полями]
    function segsToText(segs, ctx, numMap) {
        var out = '', i = 0, open = { b: false, i: false, u: false, sup: false };
        var order = ['b', 'i', 'u', 'sup'];
        function closeAll() {
            for (var k = order.length - 1; k >= 0; k--) if (open[order[k]]) { out += '</' + order[k] + '>'; open[order[k]] = false; }
        }
        function setFmt(s) {
            // закрываем отличающиеся (с конца), открываем нужные
            var need = { b: !!s.b, i: !!s.i, u: !!s.u, sup: !!s.sup }, k, firstDiff = -1;
            for (k = 0; k < order.length; k++) if (open[order[k]] !== need[order[k]]) { firstDiff = k; break; }
            if (firstDiff < 0) return;
            for (k = order.length - 1; k >= firstDiff; k--) if (open[order[k]]) { out += '</' + order[k] + '>'; open[order[k]] = false; }
            for (k = firstDiff; k < order.length; k++) if (need[order[k]]) { out += '<' + order[k] + '>'; open[order[k]] = true; }
        }
        while (i < segs.length) {
            var s = segs[i];
            if (s.ref !== undefined) {
                var target = refTarget(s, ctx, numMap);
                if (target) { closeAll(); out += '[ref:' + target + ']'; ctx.refs++; }
                else { out += cleanText(s.text); ctx.refsText++; }
                i++; continue;
            }
            if (s.field) { closeAll(); out += '[' + cleanText(s.text).replace(/[\[\]]/g, '') + ']'; i++; continue; }
            if (s.hl === 'yellow') {
                // подряд идущий жёлтый текст - одно поле
                var f = '';
                while (i < segs.length && segs[i].t !== undefined && segs[i].hl === 'yellow') { f += segs[i].t; i++; }
                var lead = f.match(/^\s*/)[0], trail = f.match(/\s*$/)[0], core = f.replace(/^\s+|\s+$/g, '').replace(/[\[\]]/g, '');
                closeAll();
                out += escapeTags(lead) + (core ? '[' + core + ']' : '') + escapeTags(trail);
                if (core) ctx.fields++;
                continue;
            }
            setFmt(s);
            out += escapeTags(s.t);
            i++;
        }
        closeAll();
        // пустые пары тегов и пробелы внутри тегов на краях
        out = out.replace(/<(b|i|u|sup)>(\s*)<\/\1>/g, '$2');
        return out;
    }
    function escapeTags(s) { return String(s).replace(/</g, '‹').replace(/>/g, '›'); }
    function cleanText(s) { return String(s || '').replace(/\s+/g, ' ').replace(/^\s+|\s+$/g, ''); }

    function refTarget(seg, ctx, numMap) {
        var idx = ctx.bookmarks[seg.ref];
        if (idx !== undefined && ctx.paraNum[idx]) return ctx.paraNum[idx];
        // по номеру в документе (текст результата поля)
        var key = normNum(seg.text);
        if (key && numMap[key]) return numMap[key];
        return '';
    }
    function normNum(s) {
        var m = String(s || '').match(/(\d+(?:\.\d+)*)/);
        return m ? m[1] : '';
    }

    // ---------- главное ----------
    function convert(xmlText, infoText) {
        var doc = parseXml(xmlText);
        var body = partRoot(doc, '/word/document.xml', 'w:body');
        var styles = readStyles(partRoot(doc, '/word/styles.xml', 'w:styles'));
        var numbering = readNumbering(partRoot(doc, '/word/numbering.xml', 'w:numbering'));
        var info = parseInfo(infoText);

        // все абзацы по порядку (в том числе в таблицах)
        var all = body ? body.getElementsByTagName('w:p') : [];
        var paras = [], ctx = { bookmarks: {}, paraIndex: 0, fields: 0, refs: 0, refsText: 0, paraNum: {} };
        var infoPos = 0, seenTbl = [];
        for (var i = 0; i < all.length; i++) {
            var p = all[i];
            // абзацы таблицы - вся таблица одним блоком (внешняя, если таблицы вложены)
            var tb = outerTable(p, body);
            if (tb) {
                var seen = false;
                for (var st = 0; st < seenTbl.length; st++) if (seenTbl[st] === tb) seen = true;
                if (!seen) { seenTbl.push(tb); paras.push({ isTable: true, tbl: tb, plain: '[таблица]', segs: [], kind: '' }); }
                continue;
            }
            var pPr = kid(p, 'w:pPr');
            var styleId = pPr ? attr(kid(pPr, 'w:pStyle'), 'w:val') : '';
            var numPr = pPr ? kid(pPr, 'w:numPr') : null;
            var numId = numPr && kid(numPr, 'w:numId') ? attr(kid(numPr, 'w:numId'), 'w:val') : styleChain(styles, styleId, 'numId');
            var ilvl = numPr && kid(numPr, 'w:ilvl') ? attr(kid(numPr, 'w:ilvl'), 'w:val') : (styleChain(styles, styleId, 'ilvl') || '0');
            var outline = pPr && kid(pPr, 'w:outlineLvl') ? parseInt(attr(kid(pPr, 'w:outlineLvl'), 'w:val'), 10) : styleChain(styles, styleId, 'outline');
            var styleName = styles[styleId] ? styles[styleId].name : '';
            ctx.paraIndex = paras.length;
            var segs = collectRuns(p, ctx);
            var plain = '';
            for (var k = 0; k < segs.length; k++) plain += segs[k].t !== undefined ? segs[k].t : (segs[k].text || '');
            plain = cleanText(plain);
            if (!plain) continue;
            var lvlDef = null;
            if (numId && numId !== '0' && numbering.nums[numId] !== undefined) {
                var ab = numbering.abs[numbering.nums[numId]];
                if (ab) lvlDef = ab[ilvl] || null;
            }
            // номер абзаца в документе (из VBA, сопоставляем по началу текста)
            var docNum = '';
            var key20 = plain.substring(0, 20);
            for (var q = infoPos; q < info.length && q < infoPos + 6; q++) {
                if (info[q].head && info[q].head.substring(0, 20) === key20) { docNum = info[q].num; infoPos = q + 1; break; }
            }
            var allBold = true, anyText = false;
            for (k = 0; k < segs.length; k++) if (segs[k].t !== undefined && /\S/.test(segs[k].t)) { anyText = true; if (!segs[k].b) allBold = false; }
            // номер, набранный вручную ("1.2 Текст" / "1.2. Текст") - как автоматический
            var manual = lvlDef ? null : plain.match(/^(\d+(?:\.\d+)*)\.?\s+\S/);
            if (manual && /^\d+$/.test(manual[1]) && !/^\d+\.\s/.test(plain)) manual = null;   // "5 днів ..." - не номер
            paras.push({
                segs: segs, plain: plain, manual: manual ? manual[1] : '',
                kind: lvlDef ? listKind(lvlDef.fmt) : (manual ? 'number' : ''),
                lvlText: lvlDef ? lvlDef.text : '',
                ilvl: parseInt(ilvl, 10) || 0,
                heading: /^heading \d/.test(styleName) || /^title$/.test(styleName) || (outline >= 0 && outline < 9),
                bold: anyText && allBold,
                docNum: manual ? manual[1] : docNum
            });
        }

        var result = { name: '', title: '', content: '', lang: 'uk', stats: { paras: 0, fields: 0, refs: 0, refsText: 0 } };
        if (!paras.length) return result;

        // ---- заголовок ----
        var first = paras[0], titleIdx = -1;
        if (first.isTable) first = { plain: '', kind: '', heading: false, bold: false, segs: [] };
        var looksTitle = first.plain.length <= 150 && !/[.;:,]$/.test(first.plain);
        // короткая первая строка без знака в конце над более длинным текстом - тоже заголовок
        var shortLine = first.plain.length <= 80 && !/[.;:,!?]$/.test(first.plain) && !first.kind && paras.length > 1 && paras[1].plain.length > first.plain.length;
        if (paras.length > 1 && (first.heading || (first.bold && looksTitle) || shortLine)) titleIdx = 0;
        // нумерованный заголовок "5. Ціна" над пунктами 5.1, 5.2 ...
        if (titleIdx === 0 && first.kind === 'number') first.isNumberedTitle = true;

        // ---- уровни нумерации ----
        var body2 = paras.slice(titleIdx + 1);
        var minDepth = 99, k2;
        for (k2 = 0; k2 < body2.length; k2++) {
            if (body2[k2].kind === 'number') {
                body2[k2].depth = numDepth(body2[k2]);
                if (body2[k2].depth < minDepth) minDepth = body2[k2].depth;
            }
        }
        var counters = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0], lastNum = '', lastDepth = 0, alphaN = 0, romanN = 0, bulletBase = -1;
        var cyr = isCyr(paras);
        var lines = [], numMap = {};
        // 1-й проход: номера
        for (k2 = 0; k2 < body2.length; k2++) {
            var pp = body2[k2];
            pp.prefix = '';
            if (pp.isTable) continue;
            if (pp.kind === 'number') {
                var d = Math.max(1, Math.min(9, pp.depth - minDepth + 1));
                counters[d]++;
                for (var z = d + 1; z < counters.length; z++) counters[z] = 0;
                var num = '';
                for (z = 1; z <= d; z++) num += (counters[z] || 1) + '.';
                pp.prefix = num; lastNum = num; lastDepth = d; alphaN = 0; romanN = 0;
            } else if (pp.kind === 'bullet') {
                // маркер под пунктом уровня d -> уровень d+1 (звёзд = d), вложенные маркеры - глубже
                if (bulletBase < 0 || pp.ilvl < bulletBase) bulletBase = pp.ilvl;
                var stars = Math.max(1, Math.min(4, Math.max(1, lastDepth) + pp.ilvl - bulletBase));
                pp.prefix = new Array(stars + 1).join('*');
            } else if (pp.kind === 'alpha') {
                var al = cyr ? UK_ALPHA : EN_ALPHA;
                pp.prefix = al.charAt(alphaN % al.length) + suffix(pp.lvlText); alphaN++;
            } else if (pp.kind === 'roman') {
                romanN++; pp.prefix = toRoman(romanN) + suffix(pp.lvlText);
            } else if (pp.heading || (pp.bold && pp.plain.length <= 150 && !/[.;:,]$/.test(pp.plain) && k2 > 0 && lastNum === '')) {
                pp.prefix = '';
            } else if (lastNum) {
                pp.prefix = lastNum;          // абзац-продолжение текущего пункта
            }
            if (pp.kind !== 'bullet') bulletBase = -1;
            if (pp.kind === 'number' && pp.docNum) numMap[normNum(pp.docNum)] = pp.prefix.replace(/\.$/, '');
            if (pp.prefix && /^\d/.test(pp.prefix)) ctx.paraNum[paras.indexOf(pp)] = pp.prefix.replace(/\.$/, '');
        }
        // номер раздела-заголовка "5." -> ссылки на "5" ведут в начало пункта (без номера) - не связываем
        // 2-й проход: текст
        for (k2 = 0; k2 < body2.length; k2++) {
            var b = body2[k2];
            if (b.isTable) { lines = lines.concat(tableLines(b.tbl, ctx, numMap)); continue; }
            var text = segsToText(b.segs, ctx, numMap);
            text = stripManualNumber(text, b);
            text = linkTextRefs(text, numMap, ctx);
            lines.push((b.prefix ? b.prefix + ' ' : '') + text);
        }
        if (titleIdx === 0) result.title = cleanText(stripNum(segsPlain(first.segs, ctx, numMap)));
        result.content = lines.join('\n');
        result.name = makeName(result.title, body2.length ? body2[0].plain : first.plain);
        result.lang = detectLang(result.title + ' ' + result.content);
        result.stats = { paras: paras.length, fields: ctx.fields, refs: ctx.refs, refsText: ctx.refsText };
        return result;
    }

    // Самая внешняя таблица, в которой лежит узел (null - не в таблице)
    function outerTable(n, stop) {
        var t = null;
        for (var a = n.parentNode; a && a !== stop; a = a.parentNode) if (tag(a) === 'w:tbl') t = a;
        return t;
    }
    // "|" вне скобок [..] разделил бы ячейку
    function cellSafe(v) {
        var out = '', d = 0;
        for (var i = 0; i < v.length; i++) {
            var ch = v.charAt(i);
            if (ch === '[') d++; else if (ch === ']' && d > 0) d--;
            out += (ch === '|' && d === 0) ? '/' : ch;
        }
        return out;
    }
    // Таблица Word -> строки "| a | b |"; gridSpan -> ">", vMerge (продолжение) -> "^"
    function tableLines(tblNode, ctx, numMap) {
        var rows = [], cols = 0, r, c;
        var trs = kids(tblNode, 'w:tr');
        for (r = 0; r < trs.length; r++) {
            var row = [], trPr = kid(trs[r], 'w:trPr');
            var before = trPr && kid(trPr, 'w:gridBefore') ? parseInt(attr(kid(trPr, 'w:gridBefore'), 'w:val'), 10) || 0 : 0;
            for (c = 0; c < before; c++) row.push('');
            var tcs = kids(trs[r], 'w:tc');
            for (c = 0; c < tcs.length; c++) {
                var tcPr = kid(tcs[c], 'w:tcPr');
                var span = tcPr && kid(tcPr, 'w:gridSpan') ? parseInt(attr(kid(tcPr, 'w:gridSpan'), 'w:val'), 10) || 1 : 1;
                var vm = tcPr ? kid(tcPr, 'w:vMerge') : null;
                var cont = vm && attr(vm, 'w:val') !== 'restart';
                var text = '';
                if (!cont) {
                    var ps = tcs[c].getElementsByTagName('w:p'), parts = [];
                    for (var k = 0; k < ps.length; k++) {
                        var t = cleanText(segsToText(collectRuns(ps[k], ctx), ctx, numMap));
                        if (t) parts.push(t);
                    }
                    text = cellSafe(parts.join(' '));
                }
                row.push(cont ? '^' : text);
                for (var s2 = 1; s2 < span; s2++) row.push('>');
            }
            rows.push(row);
            if (row.length > cols) cols = row.length;
        }
        var out = [];
        for (r = 0; r < rows.length; r++) {
            while (rows[r].length < cols) rows[r].push('');
            out.push('| ' + rows[r].join(' | ') + ' |');
        }
        return out;
    }

    function parseInfo(t) {
        var out = [], lines = String(t || '').split('\n');
        for (var i = 0; i < lines.length; i++) {
            if (!lines[i]) continue;
            var f = lines[i].split('\u001f');
            out.push({ head: cleanText(f[0]), num: cleanText(f[1] || '') });
        }
        return out;
    }
    function numDepth(p) {
        if (p.manual) return p.manual.split('.').length;
        var m = String(p.lvlText || '').match(/%\d/g);
        return m ? m.length : (p.ilvl + 1);
    }
    function suffix(lvlText) { return /\)\s*$/.test(lvlText || '') ? ')' : (/\.\s*$/.test(lvlText || '') ? '.' : ')'); }
    function toRoman(n) {
        var r = ['', 'i', 'ii', 'iii', 'iv', 'v', 'vi', 'vii', 'viii', 'ix', 'x', 'xi', 'xii'];
        return r[n] || String(n);
    }
    function isCyr(paras) {
        var c = 0, l = 0;
        for (var i = 0; i < paras.length && i < 30; i++) {
            var s = paras[i].plain;
            c += (s.match(/[а-яёіїєґ]/gi) || []).length;
            l += (s.match(/[a-z]/gi) || []).length;
        }
        return c >= l;
    }
    function detectLang(s) {
        var c = (s.match(/[а-яёіїєґ]/gi) || []).length, l = (s.match(/[a-z]/gi) || []).length;
        return (l > 20 && l > c * 2) ? 'en' : 'uk';
    }
    // номер, набранный в тексте вручную, когда у абзаца есть автоматическая нумерация - убираем дубль
    function stripManualNumber(text, p) {
        if (!p.manual) return text;
        // номер в начале строки (возможно внутри <b>...</b>) убираем - его заменил новый номер
        return text.replace(/^((?:<(?:b|i|u|sup)>)*)\s*\d+(?:\.\d+)*\.?\s*((?:<\/(?:b|i|u|sup)>)*)\s*/, '$1$2')
                   .replace(/^<(b|i|u|sup)><\/\1>/, '');
    }
    function stripNum(s) { return String(s).replace(/^\s*(?:\d+(?:\.\d+)*\.?|[ivx]+[.)]|[a-zа-яіїєґ][.)])\s+/i, ''); }
    function segsPlain(segs, ctx, numMap) {
        var s = '';
        for (var i = 0; i < segs.length; i++) s += segs[i].t !== undefined ? segs[i].t : (segs[i].text || '');
        return s;
    }
    // "п. 5.2", "пункту 5.2", "clause 5.2" -> [ref:..] если такой пункт есть в выделении
    function linkTextRefs(text, numMap, ctx) {
        var re = /((?:п\.|пп\.|пункт[а-яіїєґ]*|підпункт[а-яіїєґ]*|подпункт[а-яё]*|розділ[а-яіїєґ]*|clause[s]?|section[s]?|paragraph[s]?)\s*)(\d+(?:\.\d+)*)(?!\.?\d)/gi;   // точка после номера остаётся в тексте
        return text.replace(re, function (m, word, num) {
            var target = numMap[num];
            if (!target) return m;
            ctx.refs++;
            return word + '[ref:' + target + ']';
        });
    }
    function makeName(title, firstText) {
        var s = cleanText(title || '');
        if (!s) {
            s = cleanText(stripNum(firstText || ''));
            var cut = s.search(/[.;:](\s|$)/);
            if (cut > 15) s = s.substring(0, cut);
        }
        s = s.replace(/[‹›]/g, '');
        if (s.length > 80) {
            s = s.substring(0, 80);
            var sp = s.lastIndexOf(' ');
            if (sp > 40) s = s.substring(0, sp);
            s += '…';
        }
        if (s && s === s.toUpperCase() && /[A-ZА-ЯІЇЄҐ]/.test(s)) s = s.charAt(0) + s.substring(1).toLowerCase();
        return s;
    }

    return { convert: convert };
})();
