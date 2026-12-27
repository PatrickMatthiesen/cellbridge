const maxChanges = 200;
const maxRecords = 100_000;
const maxAlignmentPairs = 250_000;

export const comparisonScope = {
    word: 'Compares paragraph text exposed by the browser editor. Formatting, layout, objects and review metadata are outside this comparison.',
    workbook: 'Compares visible worksheets by name and cells by address, including projected values and formulas. Hidden sheets, formatting, charts and other workbook metadata are outside this comparison.',
    slides: 'Compares slide order and projected text in shapes, tables and speaker notes. Layout, formatting, images, charts and other slide content are outside this comparison.'
};

export class ComparisonLimitError extends Error {}

function array(value) {
    if (!Array.isArray(value)) throw new Error('Expected a saved editor model list.');
    return value;
}

function text(value) {
    if (typeof value !== 'string') throw new Error('Expected saved editor text.');
    return value;
}

function indexed(items, getKey) {
    const entries = new Map();
    items.forEach((value, index) => {
        const key = getKey(value);
        if (entries.has(key)) throw new Error('Duplicate saved editor model identifier.');
        entries.set(key, { value, index });
    });
    return entries;
}

function assessOrder(before, after) {
    const previous = [...before.keys()].filter(key => after.has(key));
    const next = [...after.keys()].filter(key => before.has(key));
    return new Set(next.filter((key, index) => key !== previous[index] && before.get(key).index !== after.get(key).index));
}

function paragraphChanges(before, after, label, add, budget) {
    let start = 0;
    let endBefore = before.length;
    let endAfter = after.length;
    while (start < endBefore && start < endAfter && before[start] === after[start]) start++;
    while (endBefore > start && endAfter > start && before[endBefore - 1] === after[endAfter - 1]) {
        endBefore--;
        endAfter--;
    }

    function emitGap(i, j, stopBefore, stopAfter) {
        while (i < stopBefore || j < stopAfter) {
            const oldIndex = i < stopBefore ? i++ : null;
            const newIndex = j < stopAfter ? j++ : null;
            const oldText = oldIndex === null ? null : before[oldIndex];
            const newText = newIndex === null ? null : after[newIndex];
            if (oldText !== newText) add(label(oldIndex, newIndex), oldText, newText);
        }
    }

    const rows = endBefore - start;
    const columns = endAfter - start;
    const approximate = rows * columns > budget.remaining;
    if (!rows || !columns || approximate) {
        emitGap(start, start, endBefore, endAfter);
        return approximate;
    }

    // Keep matching paragraphs as anchors so a local insertion does not shift every later change.
    budget.remaining -= rows * columns;
    const ids = new Map();
    function paragraphId(value) {
        if (!ids.has(value)) ids.set(value, ids.size);
        return ids.get(value);
    }
    const oldIds = before.slice(start, endBefore).map(paragraphId);
    const newIds = after.slice(start, endAfter).map(paragraphId);
    const width = columns + 1;
    const lengths = new Uint16Array((rows + 1) * width);
    for (let i = rows - 1; i >= 0; i--) {
        for (let j = columns - 1; j >= 0; j--) {
            const index = i * width + j;
            lengths[index] = oldIds[i] === newIds[j] ? 1 + lengths[index + width + 1]
                : Math.max(lengths[index + width], lengths[index + 1]);
        }
    }
    let i = 0;
    let j = 0;
    let gapBefore = start;
    let gapAfter = start;
    while (i < rows && j < columns) {
        if (oldIds[i] === newIds[j]) {
            emitGap(gapBefore, gapAfter, start + i, start + j);
            gapBefore = start + ++i;
            gapAfter = start + ++j;
        } else if (lengths[(i + 1) * width + j] >= lengths[i * width + j + 1]) {
            i++;
        } else {
            j++;
        }
    }
    emitGap(gapBefore, gapAfter, endBefore, endAfter);
    return false;
}

function numbered(name, before, after) {
    if (before === null) return name + ' ' + (after + 1);
    if (after === null || before === after) return name + ' ' + (before + 1);
    return name + ' ' + (before + 1) + ' → ' + (after + 1);
}

function word(model, charge) {
    return array(model.paragraphs).map(paragraph => {
        charge();
        return array(paragraph.runs).map(run => {
            charge();
            return text(run.text);
        }).join('');
    });
}

function workbook(model, charge) {
    return indexed(array(model.sheets), sheet => {
        charge();
        return text(sheet.name);
    });
}

function cells(sheet, charge) {
    const result = new Map();
    if (!sheet) return result;
    for (const cell of array(sheet.value.cells)) {
        charge();
        const address = text(cell.address);
        const value = text(cell.value);
        const formula = cell.formula == null ? null : text(cell.formula);
        // The wire model can encode a run of empty, styled cells in one record.
        if (formula === null && value === '' && (cell.rawType == null || cell.rawType === 'blank')) continue;
        if (result.has(address)) throw new Error('Duplicate saved cell address.');
        const type = formula === null ? cell.rawType : cell.resultType;
        result.set(address, { value, formula, type: type == null ? null : text(type) });
    }
    return result;
}

function workbookChanges(beforeModel, afterModel, charge, add) {
    const before = workbook(beforeModel, charge);
    const after = workbook(afterModel, charge);
    const moved = assessOrder(before, after);
    for (const name of new Set([...before.keys(), ...after.keys()])) {
        const oldSheet = before.get(name);
        const newSheet = after.get(name);
        if (!oldSheet || !newSheet || moved.has(name)) {
            add('Sheet “' + name + '”', oldSheet ? 'Sheet ' + (oldSheet.index + 1) : null,
                newSheet ? 'Sheet ' + (newSheet.index + 1) : null, oldSheet && newSheet ? 'Moved' : undefined);
        }
        const oldCells = cells(oldSheet, charge);
        const newCells = cells(newSheet, charge);
        for (const [address, oldCell] of oldCells) {
            const newCell = newCells.get(address);
            if (!newCell || oldCell.value !== newCell.value || oldCell.formula !== newCell.formula || oldCell.type !== newCell.type) {
                add(name + ' · ' + address, oldCell, newCell ?? null);
            }
        }
        for (const [address, newCell] of newCells) {
            if (!oldCells.has(address)) add(name + ' · ' + address, null, newCell);
        }
    }
}

function slides(model, charge) {
    return indexed(array(model.deck?.slides), slide => {
        charge();
        if (!Number.isSafeInteger(slide.slideId)) throw new Error('Invalid saved slide ID.');
        return slide.slideId;
    });
}

function slideText(slide, charge) {
    const entries = new Map();
    if (!slide) return entries;
    if (slide.value.notes && text(slide.value.notes.text) !== '') {
        entries.set('notes', { label: 'Speaker notes', value: slide.value.notes.text });
    }
    const shapes = indexed(array(slide.value.shapes), shape => {
        charge();
        if (!Number.isSafeInteger(shape.id)) throw new Error('Invalid saved shape ID.');
        return [...(shape.groupPath ?? []), shape.id].join('/');
    });
    for (const [key, { value: shape, index }] of shapes) {
        const paragraphs = array(shape.paragraphs).map(paragraph => {
            charge();
            return text(paragraph.text);
        });
        if (paragraphs.some(Boolean)) entries.set(key, { label: 'Shape ' + (index + 1), value: paragraphs });
        if (!shape.table) continue;
        array(shape.table.rows).forEach((row, rowIndex) => {
            charge();
            for (const cell of array(row.cells)) {
                charge();
                if (!Number.isSafeInteger(cell.column)) throw new Error('Invalid saved table column.');
                const value = text(cell.text);
                if (value !== '') entries.set(key + ':' + rowIndex + ':' + cell.column, {
                    label: 'Table ' + (index + 1) + ', row ' + (rowIndex + 1) + ', column ' + (cell.column + 1), value
                });
            }
        });
    }
    return entries;
}

function slideChanges(beforeModel, afterModel, charge, add, budget) {
    const before = slides(beforeModel, charge);
    const after = slides(afterModel, charge);
    const moved = assessOrder(before, after);
    let approximate = false;
    for (const id of new Set([...before.keys(), ...after.keys()])) {
        const oldSlide = before.get(id);
        const newSlide = after.get(id);
        const label = numbered('Slide', oldSlide?.index ?? null, newSlide?.index ?? null);
        if (!oldSlide || !newSlide || moved.has(id)) {
            add(label, oldSlide ? 'Position ' + (oldSlide.index + 1) : null,
                newSlide ? 'Position ' + (newSlide.index + 1) : null, oldSlide && newSlide ? 'Moved' : undefined);
        }
        const oldText = slideText(oldSlide, charge);
        const newText = slideText(newSlide, charge);
        for (const key of new Set([...oldText.keys(), ...newText.keys()])) {
            const previous = oldText.get(key);
            const next = newText.get(key);
            const place = label + ' · ' + (next ?? previous).label;
            if (Array.isArray((next ?? previous).value)) {
                approximate = paragraphChanges(previous?.value ?? [], next?.value ?? [],
                    (i, j) => place + ' · ' + numbered('Paragraph', i, j), add, budget) || approximate;
            } else if (previous?.value !== next?.value) {
                add(place, previous?.value ?? null, next?.value ?? null);
            }
        }
    }
    return approximate;
}

export function compareVersionModels(editor, before, after) {
    let remaining = maxRecords;
    let count = 0;
    let approximate = false;
    const changes = [];
    const budget = { remaining: maxAlignmentPairs };
    function charge() {
        if (--remaining < 0) throw new ComparisonLimitError();
    }
    function add(label, previous, next, kind = previous === null ? 'Added' : next === null ? 'Removed' : 'Changed') {
        if (++count <= maxChanges) changes.push({ label, before: previous, after: next, kind });
    }
    switch (editor) {
        case 'word':
            approximate = paragraphChanges(word(before, charge), word(after, charge),
                (i, j) => numbered('Paragraph', i, j), add, budget);
            break;
        case 'workbook':
            workbookChanges(before, after, charge, add);
            break;
        case 'slides':
            approximate = slideChanges(before, after, charge, add, budget);
            break;
        default:
            throw new Error('Unsupported saved editor model.');
    }
    return { changes, count, approximate };
}
