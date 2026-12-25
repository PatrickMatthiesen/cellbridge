'use strict';

(() => {
    // Keep this list aligned with ReadCall in BrowserFormula.cs.
    const signatures = {
        ABS: 'number',
        AND: 'logical1, [logical2], …',
        AVERAGE: 'number1, [number2], …',
        AVERAGEIF: 'range, criteria, [average_range]',
        AVERAGEIFS: 'average_range, criteria_range1, criteria1, …',
        CEILING: 'number, significance',
        CHOOSE: 'index_num, value1, [value2], …',
        CONCATENATE: 'text1, [text2], …',
        COUNT: 'value1, [value2], …',
        COUNTIF: 'range, criteria',
        COUNTIFS: 'criteria_range1, criteria1, …',
        DATE: 'year, month, day',
        DAY: 'serial_number',
        FLOOR: 'number, significance',
        IF: 'logical_test, value_if_true, [value_if_false]',
        IFERROR: 'value, value_if_error',
        INDEX: 'array, row_num, [column_num]',
        INT: 'number',
        ISERROR: 'value',
        LOG: 'number, [base]',
        LOG10: 'number',
        MATCH: 'lookup_value, lookup_array, [match_type]',
        MAX: 'number1, [number2], …',
        MIN: 'number1, [number2], …',
        MOD: 'number, divisor',
        MONTH: 'serial_number',
        NOT: 'logical',
        OR: 'logical1, [logical2], …',
        POWER: 'number, power',
        ROUND: 'number, num_digits',
        ROUNDDOWN: 'number, num_digits',
        ROUNDUP: 'number, num_digits',
        SQRT: 'number',
        SUM: 'number1, [number2], …',
        SUMIF: 'range, criteria, [sum_range]',
        SUMIFS: 'sum_range, criteria_range1, criteria1, …',
        SUMPRODUCT: 'range1, [range2], …',
        TEXTJOIN: 'delimiter, ignore_empty, text1, [text2], …',
        TRIM: 'text',
        VLOOKUP: 'lookup_value, table_array, col_index_num, FALSE',
        XLOOKUP: 'lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode]',
        YEAR: 'serial_number'
    };
    const help = {
        ABS: ['Returns the distance from zero, ignoring the sign.', 'ABS(-42)'],
        AND: ['Returns TRUE if all conditions are true.', 'AND(B2>=0,B2<=100)'],
        AVERAGE: ['Returns the arithmetic mean of the numbers.', 'AVERAGE(B2:B20)'],
        AVERAGEIF: ['Averages values whose corresponding cells meet a condition.', 'AVERAGEIF(B2:B20,"East",C2:C20)'],
        AVERAGEIFS: ['Averages values that meet all the conditions.', 'AVERAGEIFS(D2:D20,B2:B20,"East",C2:C20,">0")'],
        CEILING: ['Rounds a number up to a multiple of the specified step.', 'CEILING(12,5)'],
        CHOOSE: ['Picks a value by position, starting at 1.', 'CHOOSE(2,"Low","Medium","High")'],
        CONCATENATE: ['Joins text in the order you provide it.', 'CONCATENATE(B2," ",C2)'],
        COUNT: ['Counts numeric values, including dates stored as numbers.', 'COUNT(B2:B20)'],
        COUNTIF: ['Counts cells that meet a condition.', 'COUNTIF(B2:B20,">=80")'],
        COUNTIFS: ['Counts positions where all the conditions are met.', 'COUNTIFS(B2:B20,"East",C2:C20,">0")'],
        DATE: ['Builds a date from a year, month and day. The result is a date serial number.', 'DATE(2026,2,14)'],
        DAY: ['Returns the day of the month from a date serial number.', 'DAY(DATE(2026,2,14))'],
        FLOOR: ['Rounds a number down to a multiple of the specified step.', 'FLOOR(12,5)'],
        IF: ['Chooses between two values based on whether a condition is true.', 'IF(B2>=60,"Pass","Retry")'],
        IFERROR: ['Returns a fallback value if the calculation gives an error.', 'IFERROR(B2/C2,"Check total")'],
        INDEX: ['Returns a value at a row and column within a range, counting from 1.', 'INDEX(B2:D10,3,2)'],
        INT: ['Rounds down to the nearest integer.', 'INT(12.75)'],
        ISERROR: ['Returns TRUE if the value is an error.', 'ISERROR(B2/C2)'],
        LOG: ['Returns the logarithm of a number. The default base is 10.', 'LOG(8,2)'],
        LOG10: ['Returns the base-10 logarithm of a number.', 'LOG10(1000)'],
        MATCH: ['Returns the position of a value in a row or column. Use 0 for an exact match.', 'MATCH("East",B2:B20,0)'],
        MAX: ['Returns the largest number.', 'MAX(B2:B20)'],
        MIN: ['Returns the smallest number.', 'MIN(B2:B20)'],
        MOD: ['Returns the remainder after division.', 'MOD(17,5)'],
        MONTH: ['Returns the month of a date, from 1 for January to 12 for December. Excel stores dates as serial numbers that count days.', 'MONTH(DATE(2026,2,14))', ' returns 2 for February.'],
        NOT: ['Reverses TRUE and FALSE.', 'NOT(B2="Paid")'],
        OR: ['Returns TRUE if any condition is true.', 'OR(B2="Paid",B2="Waived")'],
        POWER: ['Raises a number to a power.', 'POWER(2,3)'],
        ROUND: ['Rounds to the nearest value with the requested number of decimal places.', 'ROUND(12.345,2)'],
        ROUNDDOWN: ['Rounds toward zero to the requested number of decimal places.', 'ROUNDDOWN(12.349,2)'],
        ROUNDUP: ['Rounds away from zero to the requested number of decimal places.', 'ROUNDUP(12.341,2)'],
        SQRT: ['Returns the positive square root of a number or zero.', 'SQRT(81)'],
        SUM: ['Adds numbers and ranges together.', 'SUM(B2:B20)'],
        SUMIF: ['Adds values whose corresponding cells meet a condition.', 'SUMIF(B2:B20,"East",C2:C20)'],
        SUMIFS: ['Adds values that meet all the conditions.', 'SUMIFS(D2:D20,B2:B20,"East",C2:C20,">0")'],
        SUMPRODUCT: ['Multiplies corresponding values in ranges, then adds the products.', 'SUMPRODUCT(B2:B20,C2:C20)'],
        TEXTJOIN: ['Joins text with a separator. Set ignore_empty to TRUE to skip empty cells.', 'TEXTJOIN(", ",TRUE,B2:B5)'],
        TRIM: ['Removes leading and trailing spaces and leaves one space between words.', 'TRIM("  Ada   Lee  ")'],
        VLOOKUP: ['Finds an exact match in the first column and returns a value from the same row. Use FALSE for exact matches.', 'VLOOKUP("East",B2:D20,3,FALSE)'],
        XLOOKUP: ['Finds a value in one row or column and returns the corresponding value from another.', 'XLOOKUP("East",B2:B20,D2:D20,"Missing")'],
        YEAR: ['Returns the year from a date serial number.', 'YEAR(DATE(2026,2,14))']
    };
    const signature = name => name + '(' + signatures[name] + ')';
    const functionNames = Object.keys(signatures);
    const tokenPattern = /\s+|"(?:""|[^"])*(?:"|$)|'(?:''|[^'])*(?:'|$)|#(?:REF!|DIV\/0!|N\/A|NAME\?|NUM!|NULL!|VALUE!)|[\p{L}_$][\p{L}\p{Nd}_.$]*|(?:\d+(?:\.\d*)?|\.\d+)(?:E[+-]?\d+)?|./iuy;
    const cellPattern = /^(\$?)([A-Z]{1,3})(\$?)([1-9]\d{0,6})$/i;
    const operandPrefix = /^[,(;+\-*/^&=<>]$/;
    const operandSuffix = /^[,);+\-*/^&=<>%]$/;
    const scalarOperand = /^(?:[\p{L}_][\p{L}\p{Nd}_.]*|(?:\d+(?:\.\d*)?|\.\d+)(?:E[+-]?\d+)?)$/iu;

    function cellPosition(token) {
        const match = token && cellPattern.exec(token.text);
        if (!match) return;
        const row = Number(match[4]) - 1;
        let column = 0;
        for (const letter of match[2].toUpperCase()) column = column * 26 + letter.charCodeAt(0) - 64;
        if (row < 1048576 && column <= 16384) return { row, column: column - 1 };
    }

    function tokenize(value) {
        const tokens = [];
        tokenPattern.lastIndex = 1;
        while (tokenPattern.lastIndex < value.length) {
            const { 0: text, index: start } = tokenPattern.exec(value);
            if (/^\s/.test(text)) continue;
            if (text === '[') {
                let depth = 1;
                let end = tokenPattern.lastIndex;
                while (end < value.length && depth) {
                    switch (value[end++]) {
                        case '[': depth++; break;
                        case ']': depth--; break;
                        case "'":
                            if (value[end] && "[]#@'".includes(value[end])) end++;
                            break;
                    }
                }
                tokenPattern.lastIndex = end;
            }
            tokens.push({ text, start, end: tokenPattern.lastIndex });
        }
        return tokens;
    }

    function* references(tokens) {
        for (const [index, token] of tokens.entries()) {
            const first = cellPosition(token);
            const next = tokens[index + 1]?.text;
            const previous = tokens[index - 1]?.text;
            if (!first || previous === ':' || previous?.toUpperCase() === '#REF!' ||
                ['[', '!', '('].includes(next)) continue;
            const qualifier = previous === '!' ? tokens[index - 2] : undefined;
            if (previous === '!') {
                const before = tokens[index - 3]?.text;
                if (!qualifier || ['[', ':'].includes(before)) continue;
            }
            const lastToken = next === ':' ? tokens[index + 2] : token;
            const last = cellPosition(lastToken);
            if (!last || next === ':' && ['!', '[', '(', ':'].includes(tokens[index + 3]?.text)) continue;
            yield { start: (qualifier ?? token).start, end: lastToken.end, qualifier, token, lastToken, first, last };
        }
    }

    function localRanges(tokens, sheetName, originSheet) {
        const ranges = new Map();
        const localName = sheetName.toUpperCase();
        for (const { qualifier, first, last } of references(tokens)) {
            const target = referenceSheet(qualifier, originSheet);
            if (target.toUpperCase() !== localName) continue;
            const top = Math.min(first.row, last.row);
            const left = Math.min(first.column, last.column);
            const bottom = Math.max(first.row, last.row);
            const right = Math.max(first.column, last.column);
            const key = [top, left, bottom, right].join(':');
            if (!ranges.has(key)) ranges.set(key, { top, left, bottom, right });
        }
        return [...ranges.values()];
    }

    function referenceSheet(qualifier, originSheet) {
        return qualifier?.text.replace(/^'|'$/g, '').replaceAll("''", "'") ?? originSheet;
    }

    function functionCall(tokens, index) {
        if (tokens[index]?.text !== '(') return;
        const name = tokens[index - 1]?.text.toUpperCase().replace(/^_XLFN\.(XLOOKUP|TEXTJOIN)$/, '$1');
        if (Object.hasOwn(signatures, name)) return { name, index };
    }

    function caretContext(tokens, caret, value) {
        const calls = [];
        let completion;
        for (const [index, token] of tokens.entries()) {
            const previous = tokens[index - 1];
            if (token.start >= caret) break;
            if (token.text === '(') calls.push(functionCall(tokens, index));
            if (token.text === ')') calls.pop();
            const next = tokens[index + 1];
            if (caret > token.end || !/^[A-Z_][A-Z_.]*$/i.test(token.text) ||
                previous && !operandPrefix.test(previous.text) ||
                ['!', '['].includes(next?.text)) continue;
            const prefix = value.slice(token.start, caret).toUpperCase();
            const matches = functionNames.filter(name => name.startsWith(prefix));
            if (matches.length) completion = { ...token, matches, opening: next?.text === '(' ? next.end : undefined };
        }
        const call = calls.findLast(Boolean);
        return { completion, call };
    }

    function operand(input, originSheet) {
        const { value, selectionStart: start, selectionEnd: end } = input;
        if (start < 1) return;
        const tokens = tokenize(value);
        if (start !== end) {
            for (const reference of references(tokens)) {
                if (reference.start === start && reference.end === end) return { start, end };
            }
        }
        let previous;
        let next;
        let selected;
        for (const [index, token] of tokens.entries()) {
            if (token.end <= start) previous = { token, index };
            else if (token.start >= end) {
                next = token;
                break;
            } else if (token.start === start && token.end === end && scalarOperand.test(token.text)) {
                selected = token;
            } else return;
        }
        if (next && !operandSuffix.test(next.text)) return;
        if (!previous || operandPrefix.test(previous.token.text)) {
            if (start === end || selected) return { start, end };
        } else if (start === end && previous.token.text === ':') {
            const beforeColon = tokens.slice(0, previous.index);
            const first = [...references(beforeColon)].at(-1);
            if (first && first.end === beforeColon.at(-1).end && first.token === first.lastToken) {
                return { start, end, endpointSheet: referenceSheet(first.qualifier, originSheet) };
            }
        }
    }

    function replace(input, text, { start, end }) {
        input.setRangeText(text, start, end, 'end');
        input.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertReplacementText' }));
    }

    function cycleReference(input) {
        const { value, selectionStart: start, selectionEnd: end } = input;
        const reference = [...references(tokenize(value))].find(candidate => start >= candidate.start && end <= candidate.end);
        if (!reference) return false;
        const { token, lastToken } = reference;
        const [, absoluteColumn, , absoluteRow] = cellPattern.exec(token.text);
        const column = absoluteColumn ? '' : '$';
        const row = absoluteColumn === absoluteRow ? '$' : '';
        const fix = cell => cell.text.replace(cellPattern, (_, _column, letters, _row, digits) => column + letters + row + digits);
        const text = value.slice(reference.start, token.start) + fix(token) +
            (token === lastToken ? '' : value.slice(token.end, lastToken.start) + fix(lastToken));
        replace(input, text, reference);
        return true;
    }

    // Explain only a single literal. The workbook service calculates expressions and references.
    function monthNote(tokens, call, date1904, displayDate) {
        const serial = tokens[call.index + 1]?.text;
        if (!/^\d+(?:\.\d+)?$/.test(serial) || tokens[call.index + 2]?.text !== ')') return '';
        const day = Math.trunc(Number(serial));
        if (!date1904 && day === 0) return 'In the 1900 date system, Excel treats serial 0 as day 0 of January 1900. January is month 1.';
        const date = displayDate(day, date1904, '');
        if (!date) return '';
        const [year, month, dayOfMonth] = date.split('-').map(Number);
        const monthName = new Date(Date.UTC(year, month - 1, 1)).toLocaleString('en', { month: 'long', timeZone: 'UTC' });
        const leapDay = !date1904 && day === 60 ? ' (a fictitious leap day in Excel)' : '';
        return 'In the ' + (date1904 ? '1904' : '1900') + ' date system, serial ' + day + ' is ' +
            monthName + ' ' + dayOfMonth + ', ' + year + leapDay + '. ' + monthName + ' is month ' + month + '.';
    }

    function functionDraft(target, name) {
        const { input, formula, numeric, value } = target;
        if (!value || formula && value === '=') {
            const text = '=' + name + '(';
            return { text, caret: text.length };
        }
        // Keep literal text literal, including quotes and pasted leading equals signs.
        if (!formula) {
            if (/[\x00-\x1f]/.test(value)) return;
            const literal = numeric ? value : '"' + value.replaceAll('"', '""') + '"';
            const text = '=' + name + '(' + literal + ')';
            return { text, caret: text.length - 1 };
        }
        const start = input?.selectionStart ?? value.length;
        const end = input?.selectionEnd ?? start;
        if (input && start === end) {
            const completion = caretContext(tokenize(value), start, value).completion;
            if (completion?.end === start && completion.matches.includes(name)) {
                const { start, end, opening } = completion;
                const suffix = opening ? '' : end < value.length ? '()' : '(';
                const text = value.slice(0, start) + name + suffix + value.slice(end);
                return { text, caret: opening ? opening + name.length - (end - start) : start + name.length + 1 };
            }
        }
        // Wrap a selection, insert at an empty argument, or wrap the whole expression.
        const slot = input && operand(input);
        const wrapSlot = slot && !('endpointSheet' in slot);
        const first = wrapSlot ? start : 1;
        const last = wrapSlot ? end : value.length;
        const text = value.slice(0, first) + name + '(' + value.slice(first, last) + ')' + value.slice(last);
        return { text, caret: last + name.length + 1 };
    }

    function setupPanel({ button, panel, displayDate, functionTarget, insertFunction }, position) {
        const element = id => document.getElementById('function-' + id);
        const browse = element('browse');
        const catalog = element('catalog');
        const search = element('search');
        const list = element('list');
        const insert = element('insert');
        let target;
        let returnTo;
        let draft;

        function place() {
            if (window.CellBridgeSidePanel?.isOpen('sheets-functions')) {
                panel.style.left = panel.style.top = panel.style.maxWidth = panel.style.maxHeight = '';
                return;
            }
            const rect = button.getBoundingClientRect();
            const bar = button.parentElement.getBoundingClientRect();
            const viewport = window.visualViewport;
            const top = viewport?.offsetTop ?? 0;
            const left = viewport?.offsetLeft ?? 0;
            const width = viewport?.width ?? window.innerWidth;
            const bottom = top + (viewport?.height ?? window.innerHeight);
            const below = Math.max(Math.max(bar.bottom, rect.bottom) + 4, top + 8);
            const above = Math.min(rect.top - 4, bottom - 8);
            const placeAbove = bottom - below < 240 && above - top > bottom - below;
            panel.style.maxWidth = Math.max(0, width - 16) + 'px';
            panel.style.maxHeight = Math.max(0, (placeAbove ? above - top : bottom - below) - 8) + 'px';
            const panelWidth = panel.offsetWidth;
            const panelHeight = panel.offsetHeight;
            const rightEdge = Math.min(bar.right, left + width - 8);
            const active = document.querySelector('#grid .cell.active')?.getBoundingClientRect();
            // Keep the table below fx visible. When the active cell is on the right, use the button end.
            const start = rightEdge - panelWidth > rect.left + panelWidth &&
                (!active || active.right < rightEdge - panelWidth || active.top >= below + panelHeight)
                ? rightEdge - panelWidth : rect.left;
            const x = Math.max(left + 8, Math.min(start, left + width - panelWidth - 8));
            let y = placeAbove ? above - panelHeight : below;
            if (active && active.left < x + panelWidth && active.right > x &&
                active.top < y + panelHeight && active.bottom > y && active.bottom + 4 + panelHeight <= bottom - 8)
                y = active.bottom + 4;
            panel.style.left = x + 'px';
            panel.style.top = y + 'px';
        }

        function show(name, note = '') {
            element('details').hidden = !name;
            element('empty').hidden = Boolean(name);
            draft = name && target.editable && !catalog.hidden ? functionDraft(target, name) : undefined;
            // BrowserFormula.MaxFormulaLength limits authored formulas.
            insert.hidden = !draft || draft.text.length > 1024;
            if (name) {
                const [description, example, result = ''] = help[name];
                element('signature').textContent = signature(name);
                element('description').textContent = description;
                element('note').hidden = !note;
                element('note').textContent = note;
                element('example').textContent = '=' + example;
                element('example-result').textContent = result;
                insert.textContent = 'Insert ' + name;
            }
            place();
        }

        function filter() {
            const query = search.value.toLowerCase().trim();
            const matchesName = name => name.toLowerCase().includes(query);
            const names = functionNames.filter(matchesName).concat(
                functionNames.filter(name => !matchesName(name) && help[name][0].toLowerCase().includes(query)));
            list.replaceChildren(...names.map(name => new Option(name, name)));
            list.hidden = !names.length;
            list.selectedIndex = names.length ? 0 : -1;
            show(list.value);
        }

        function openCatalog(focus) {
            browse.hidden = true;
            catalog.hidden = element('title').hidden = false;
            search.value = '';
            filter();
            if (focus) search.focus({ preventScroll: true });
        }

        function closePanel(restore = false) {
            if (panel.hidden) return;
            panel.hidden = true;
            button.setAttribute('aria-expanded', 'false');
            if (window.CellBridgeSidePanel?.isOpen('sheets-functions')) {
                window.CellBridgeSidePanel.close({ restoreFocus: false });
            }
            const destination = returnTo;
            target = draft = returnTo = undefined;
            if (restore && destination?.isConnected) destination.focus({ preventScroll: true });
            position();
        }

        function togglePanel(keyboard) {
            if (!panel.hidden) return closePanel(true);
            target = functionTarget();
            if (!target) return;
            returnTo = target.input ?? (document.activeElement === document.body ? button : document.activeElement);
            if (window.CellBridgeSidePanel) {
                window.CellBridgeSidePanel.open({
                    id: 'sheets-functions',
                    title: 'Formula help',
                    content: panel,
                    focus: false,
                    onClose: () => {
                        if (!panel.hidden) closePanel(false);
                    },
                });
            } else {
                panel.hidden = false;
            }
            button.setAttribute('aria-expanded', 'true');
            position();
            const tokens = target.formula ? tokenize(target.value) : [];
            const caret = target.input?.selectionStart ?? 0;
            const nameIndex = tokens.findIndex(token => token.start <= caret && caret <= token.end && /^[a-z_]/i.test(token.text));
            let call = functionCall(tokens, nameIndex + 1) ?? caretContext(tokens, caret, target.value).call;
            // With a closed formula and no active call, start with the first supported function.
            for (let index = 0; !call && index < tokens.length; index++) call = functionCall(tokens, index);
            if (!call) openCatalog(keyboard);
            else {
                browse.hidden = false;
                catalog.hidden = element('title').hidden = true;
                show(call.name, call.name === 'MONTH' ? monthNote(tokens, call, target.date1904, displayDate) : '');
                if (keyboard) panel.focus({ preventScroll: true });
            }
        }

        button.addEventListener('pointerdown', event => event.preventDefault());
        button.addEventListener('click', () => togglePanel(document.activeElement === button));
        panel.addEventListener('pointerdown', event => {
            if (!event.target.closest('input, select')) event.preventDefault();
        });
        element('close').addEventListener('click', () => closePanel(true));
        browse.addEventListener('click', () => openCatalog(true));
        search.addEventListener('input', filter);
        search.addEventListener('keydown', event => {
            if (event.key === 'ArrowDown' && !list.hidden) {
                event.preventDefault();
                list.focus({ preventScroll: true });
            }
        });
        list.addEventListener('change', () => show(list.value));
        insert.addEventListener('click', () => {
            if (insert.hidden || !draft) return;
            const { text, caret } = draft;
            const current = functionTarget();
            const unchanged = current?.editable && current.input === target.input &&
                current.value === target.value && current.formula === target.formula;
            closePanel();
            if (unchanged) insertFunction(text, caret);
        });
        for (const event of ['pointerdown', 'focusin']) {
            document.addEventListener(event, e => {
                if (window.CellBridgeSidePanel?.isOpen('sheets-functions')) return;
                if (!panel.hidden && !panel.contains(e.target) && !button.contains(e.target)) {
                    closePanel(e.type === 'pointerdown' && Boolean(target.input) && panel.contains(document.activeElement));
                }
            }, true);
        }
        document.addEventListener('keydown', event => {
            if (panel.hidden || event.isComposing) return;
            if (event.key === 'Escape') {
                if (window.CellBridgeSidePanel?.isOpen('sheets-functions') && !panel.contains(event.target)) return;
                event.preventDefault();
                event.stopPropagation();
                closePanel(true);
            } else if (!window.CellBridgeSidePanel?.isOpen('sheets-functions') && !panel.contains(event.target) && event.target !== button) closePanel();
        }, true);
        window.visualViewport?.addEventListener('resize', position);
        window.visualViewport?.addEventListener('scroll', position);
        window.addEventListener('resize', position);
        return { place, closePanel, togglePanel };
    }

    function create(options) {
        const { popup, referenceLayer, referenceBounds, clipEditor, panel } = options;
        const { place, closePanel, togglePanel } = setupPanel(options, position);
        const list = popup.querySelector('[role=listbox]');
        const hint = popup.querySelector('[role=status]');
        const description = popup.querySelector('.formula-description');
        let input;
        let value;
        let sheet;
        let origin;
        let tokens;
        let context;
        let dismissed;
        let selected = 0;

        function position() {
            if (!panel.hidden) {
                popup.hidden = true;
                input?.removeAttribute('aria-activedescendant');
                place();
                return;
            }
            if (!input || (!context?.completion && !context?.call)) return;
            const rect = input.getBoundingClientRect();
            const clip = clipEditor(input);
            const left = Math.max(rect.left, clip?.left ?? 0);
            const right = Math.min(rect.right, clip?.right ?? window.innerWidth);
            const top = Math.max(rect.top, clip?.top ?? 0);
            const bottom = Math.min(rect.bottom, clip?.bottom ?? window.innerHeight);
            popup.hidden = right <= left || bottom <= top;
            const option = !popup.hidden && list.children[selected];
            if (option) input.setAttribute('aria-activedescendant', option.id);
            else input.removeAttribute('aria-activedescendant');
            if (popup.hidden) return;
            const below = window.innerHeight - bottom;
            const above = below < 160 && top > below;
            popup.style.maxHeight = Math.max(0, (above ? top : below) - 4) + 'px';
            popup.style.left = Math.max(0, Math.min(left, window.innerWidth - popup.offsetWidth - 4)) + 'px';
            popup.style.top = (above ? Math.max(0, top - popup.offsetHeight) : bottom) + 'px';
        }

        function select(index, scroll = false) {
            list.children[selected]?.setAttribute('aria-selected', 'false');
            selected = index;
            const option = list.children[selected];
            if (!option) return;
            option.setAttribute('aria-selected', 'true');
            description.textContent = help[context.completion.matches[index]][0];
            input.setAttribute('aria-activedescendant', option.id);
            if (scroll) {
                position();
                option.scrollIntoView?.({ block: 'nearest' });
            }
        }

        function showContext(next) {
            const matches = next?.completion?.matches;
            input.removeAttribute('aria-activedescendant');
            list.replaceChildren(...(matches ?? []).map((name, index) => {
                const option = document.createElement('div');
                option.id = 'formula-option-' + index;
                option.dataset.index = index;
                option.setAttribute('role', 'option');
                option.setAttribute('aria-selected', 'false');
                option.textContent = signature(name);
                return option;
            }));
            list.hidden = !matches;
            hint.textContent = next?.call ? signature(next.call.name) : '';
            hint.hidden = !next?.call;
            context = next;
            description.hidden = !matches && !next?.call;
            if (matches) select(0);
            else description.textContent = next?.call ? help[next.call.name][0] : '';
            popup.hidden = !next?.completion && !next?.call;
            position();
        }

        function renderReferences() {
            const outlines = localRanges(tokens, sheet, origin).flatMap((range, index) => {
                const box = referenceBounds(range);
                if (!box || !box.width || !box.height) return [];
                const node = document.createElement('div');
                node.className = 'formula-reference';
                node.dataset.color = index % 5;
                for (const [property, amount] of Object.entries(box)) node.style[property] = amount + 'px';
                return [node];
            });
            referenceLayer.replaceChildren(...outlines);
        }

        function resize() {
            // Only the grid changed. Keep the caret and any dismissed hints.
            if (input) renderReferences();
            position();
        }

        function update(activeInput, sheetName, originSheet = sheetName) {
            if (input !== activeInput) clear();
            input = activeInput;
            if (input.value !== value || sheetName !== sheet || originSheet !== origin) {
                value = input.value;
                sheet = sheetName;
                origin = originSheet;
                tokens = tokenize(value);
                renderReferences();
                context = undefined;
                dismissed = undefined;
            }
            const caret = input.selectionStart;
            const end = input.selectionEnd;
            if (dismissed?.caret === caret && dismissed.end === end ||
                context?.caret === caret && context.end === end) return;
            dismissed = undefined;
            const next = caret === end ? caretContext(tokens, caret, value) : {};
            showContext({ ...next, caret, end });
        }

        function clear() {
            if (!input) return;
            input.removeAttribute('aria-activedescendant');
            input = value = sheet = origin = tokens = context = dismissed = undefined;
            popup.hidden = true;
            list.replaceChildren();
            hint.textContent = '';
            referenceLayer.replaceChildren();
        }

        function accept(index) {
            const { start, end, opening, matches } = context.completion;
            const name = matches[index];
            input.setRangeText(name + (opening === undefined ? '(' : ''), start, end, 'end');
            if (opening !== undefined) {
                const caret = opening + name.length - (end - start);
                input.setSelectionRange(caret, caret);
            }
            input.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertReplacementText' }));
        }

        popup.addEventListener('pointerdown', event => event.preventDefault());
        list.addEventListener('click', event => {
            const option = event.target.closest('[role=option]');
            if (option && !popup.hidden && context?.completion) accept(Number(option.dataset.index));
        });

        function keydown(event) {
            const matches = context?.completion?.matches;
            if (!matches || popup.hidden || event.target !== input || event.ctrlKey || event.metaKey ||
                event.altKey || event.shiftKey) return false;
            switch (event.key) {
                case 'ArrowDown': select((selected + 1) % matches.length, true); break;
                case 'ArrowUp': select((selected + matches.length - 1) % matches.length, true); break;
                case 'Tab':
                case 'Enter': accept(selected); break;
                case 'Escape':
                    dismissed = { caret: context.caret, end: context.end };
                    showContext(undefined);
                    break;
                default: return false;
            }
            event.preventDefault();
            return true;
        }

        return { update, clear, keydown, position, resize, operand, replace, cycleReference, closePanel, togglePanel };
    }

    // Only diagnose a formula the workbook engine has already rejected. Ignore
    // parentheses inside quoted literals, sheet names and structured references.
    function syntaxIssue(formula) {
        let depth = 0;
        for (const { text } of tokenize(formula)) {
            if (text === '(') depth++;
            if (text === ')' && --depth < 0) return 'has an extra closing parenthesis';
        }
        return depth > 0 ? 'is missing a closing parenthesis' : undefined;
    }

    window.CellBridgeWorkbookFormulas = { create, syntaxIssue };
})();
