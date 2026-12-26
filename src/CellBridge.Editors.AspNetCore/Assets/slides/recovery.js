import { parseChartPoint, seriesStyle } from './chart-data.js';
import { chartField, fields } from './dom.js';
import {
    cellDraftDirty, changedDialogFields, chartDraftDirty, lineStyleValues, pictureCommand, pictureDraftDirty,
    seriesChanges,
} from './drafts.js';
import { sameShape } from './identity.js';
import { cellTextFormat, effectiveFormat, textBoxValue } from './paragraphs.js';
import { changed, drafts, model, notesDrafts, saveState } from './state.js';

function recoveryPosition(shape) {
    return ['x', 'y', 'width', 'height'].map(key =>
        key + ' ' + Number(shape[key].toFixed(3)) + ' pt').join(', ');
}

function recoverySlideParagraph(heading, shape, text, format, mixed) {
    const { bold, italic, underline, fontFamily, align, color, fontSize } = format;
    const appearance = [bold ? 'bold' : 'regular weight', italic ? 'italic' : 'upright',
        align + ' aligned', fontSize + ' pt', 'text color ' + color];
    if (fontFamily) appearance.push(fontFamily);
    if (format.characterSpacing) appearance.push('character spacing ' + format.characterSpacing + ' pt');
    if (underline) appearance.push('underline');
    if (format.strike) appearance.push('strikethrough');
    if (format.list !== 'none') appearance.push(format.list === 'number' ? 'numbered list' : 'bulleted list');
    if (mixed) appearance.push('some run formatting varies');
    return [heading, recoveryPosition(shape), text || '(empty)', 'Format: ' + appearance.join(', ')].join('\n');
}

export function recoveryReport() {
    const local = [];
    const original = [];
    const latest = [];
    let useLatest = Boolean(saveState.recoverySlides);
    const attempted = new Set(saveState.uncertainChanges?.map(({ slide, shape, paragraph }) => slide + '/' + shape + '/' + paragraph));
    for (const [slideIndex, slide] of (model.deck?.slides ?? []).entries()) {
        const heading = 'Slide ' + (slideIndex + 1);
        const remote = saveState.recoverySlides?.[slideIndex];
        for (const [index, shape] of slide.shapes.entries()) {
            for (const [p, paragraph] of shape.paragraphs.entries()) {
                const text = fields.get(paragraph)?.value ?? paragraph.text;
                if (!changed.has(paragraph) && text === paragraph.text.replace(/\r\n?/g, '\n') &&
                    !attempted.has(slideIndex + '/' + shape.id + '/' + p)) continue;
                const label = heading + ' · Object ' + (index + 1) + ' · Paragraph ' + (p + 1);
                local.push(recoverySlideParagraph(label, shape, text, paragraph.format,
                    paragraph.mixed && paragraph.mixedProperties?.some(key => !paragraph.forceFormat.has(key))));
                original.push(recoverySlideParagraph(label, shape, paragraph.saved, paragraph.savedFormat, paragraph.mixed));
                const other = remote?.shapes[index];
                if (useLatest && slide.slideId === remote?.slideId && sameShape(shape, other) && other.paragraphs[p]) {
                    const value = other.paragraphs[p];
                    latest.push(recoverySlideParagraph(label, other, value.text, effectiveFormat(other, value.format), value.mixed));
                } else useLatest = false;
            }
        }
    }
    for (const [slideId, { text, before, number }] of notesDrafts) {
        const label = `Slide ${number} · Speaker notes`;
        local.push(label + '\n' + text);
        original.push(label + '\n' + before);
        const remote = saveState.recoverySlides?.find(slide => slide.slideId === slideId);
        if (remote?.notes) latest.push(label + '\n' + remote.notes.text);
        else useLatest = false;
    }
    if (saveState.recoveryAuthoring) {
        local.push(saveState.recoveryAuthoring.local);
        original.push(saveState.recoveryAuthoring.original);
        latest.push('Original state for the command\n' + saveState.recoveryAuthoring.original);
    }
    if (drafts.section && drafts.section.field.value !== drafts.section.initial) {
        const { number, field, initial } = drafts.section;
        const heading = `Slide ${number + 1} · Section name\n`;
        local.push(heading + field.value);
        original.push(heading + initial);
        useLatest = false;
    }
    if (cellDraftDirty() && drafts.cell.field.value !== drafts.cell.submitted) {
        const { command, field, slide } = drafts.cell;
        const cell = recoveryCommand({ ...command, text: field.value }, slide);
        local.push(cell.local);
        original.push(cell.original);
        useLatest = false;
    }
    if (pictureDraftDirty() && !drafts.picture.saving) {
        const draft = recoveryCommand({ ...pictureCommand(drafts.picture), slide: drafts.picture.number }, drafts.picture.slide);
        if (draft.local !== saveState.recoveryAuthoring?.local) {
            local.push(draft.local);
            original.push(draft.original);
            latest.push('Original picture\n' + draft.original);
        }
    }
    for (const [kind, draft] of [['chart', recoveryChartDraft()], ['dialog', recoveryDialogDraft()]]) {
        if (!draft) continue;
        local.push(`Current ${kind} draft\n` + draft.local);
        original.push(draft.original);
        latest.push(`Original state for the ${kind} draft\n` + draft.original);
    }
    return { local: local.join('\n\n'), comparison: (useLatest ? latest : original).join('\n\n'), latest: useLatest };
}

function recoveryChartDraft() {
    if (drafts.chart?.address.edit === 'chartSeries') {
        const { series, shape } = drafts.chart.address;
        const changes = seriesChanges();
        if (Object.keys(changes).length && JSON.stringify(changes) !== drafts.chart.submitted)
            return recoveryCommand({ kind: 'chartSeries', slide: drafts.chartView.number, shape,
                chartSeries: { series, ...changes } }, drafts.chartView.slide);
    } else if (chartDraftDirty() && chartField.value !== drafts.chart.submitted) {
        const { address: { edit, series, point, shape }, expected, percent } = drafts.chart;
        if (edit === 'chartLabel') return recoveryCommand({ kind: edit, slide: drafts.chartView.number, shape,
            chartLabel: { series, point, expected, text: chartField.value } }, drafts.chartView.slide);
        const parsed = parseChartPoint(chartField.value, percent);
        const value = parsed?.significantDigits <= 15 ? parsed.value : chartField.value;
        return recoveryCommand({ kind: 'chartPoint', slide: drafts.chartView.number, shape,
            chartPoint: { series, point, expected, value } }, drafts.chartView.slide);
    }
}

function recoveryDialogDraft() {
    if (drafts.authoring?.dialog.open && changedDialogFields(drafts.authoring.submitted ?? drafts.authoring.initial)) {
        const { dialog, getEdit, slide, number, initial } = drafts.authoring;
        const edit = getEdit();
        if (edit && typeof edit !== 'string') return recoveryCommand({ ...edit, slide: number }, slide);
        const labels = initial.map(([field, value]) => [field.labels[0].textContent.trim(), field.value, value]);
        return {
            local: [dialog.querySelector('h2').textContent, ...labels.map(([label, value]) => label + ': ' + value)].join('\n'),
            original: labels.map(([label, , value]) => label + ': ' + value).join('\n'),
        };
    }
}

export function recoveryCommand(edit, slide) {
    const index = slide?.shapes.findIndex(shape => shape.id === edit.shape) ?? -1;
    const shape = slide?.shapes[index];
    const heading = 'Slide ' + (edit.slide + 1) + (shape ? ' · Object ' + (index + 1) : '');
    const command = edit.kind.replace(/([a-z])([A-Z])/g, '$1 $2').toLowerCase();
    const details = [heading, command[0].toUpperCase() + command.slice(1)];
    const original = [slide ? heading : heading + ' · No original slide'];
    if (edit.kind === 'insertChart') {
        const { type, title, categories, series } = edit.chart;
        const header = ['Category', ...series.map(item => item.name)].join('\t');
        const rows = categories.map((label, index) => [label, ...series.map(item => item.values[index])].join('\t'));
        return { local: [...details, type, title, header, ...rows].join('\n'), original: original.join('\n') };
    }
    if (edit.kind === 'themeColors') return {
        local: [...details, edit.type].join('\n'), original: [...original, ...(slide?.themeColors ?? [])].join('\n'),
    };
    if (edit.kind === 'renameSection') return {
        local: [...details, edit.text].join('\n'), original: [...original, 'Section name', slide.sectionName ?? ''].join('\n'),
    };
    if (edit.kind === 'chartSeries') {
        const { series, slideId, ...changes } = edit.chartSeries;
        const identity = [shape.chart.title || 'Chart data', 'Series ' + (series + 1) + ' · ' + shape.chart.series[series].name];
        const initial = seriesStyle(shape, series);
        const values = style => Object.keys(changes).map(key => key + ': ' + style[key]);
        return { local: [...details, ...identity, ...values(changes)].join('\n'),
            original: [...original, ...identity, ...values(initial)].join('\n') };
    }
    if (edit.kind === 'chartPoint' || edit.kind === 'chartLabel') {
        const { series, point, expected, value, text } = edit[edit.kind];
        const seriesIndex = shape?.chartSeriesIds?.indexOf(series);
        const identity = [
            shape?.chart?.title || 'Chart data',
            'Series ' + (shape?.chart?.series[seriesIndex]?.name ?? series) + ' (ID ' + series + ')',
            point == null ? 'Series name' : 'Category ' + (shape?.chart?.labels[point] ?? point + 1) + ' (point ' + (point + 1) + ')',
        ].join('\n');
        if (edit.kind === 'chartLabel') return { local: [...details, identity, 'Proposed label: ' + text].join('\n'),
            original: [...original, identity, 'Original label: ' + expected].join('\n') };
        const proposed = typeof value === 'number' ? 'Proposed raw value: ' : 'Proposed input text: ';
        return { local: [...details, identity, proposed + value].join('\n'),
            original: [...original, identity, 'Original raw value: ' + expected].join('\n') };
    }
    if (edit.kind === 'pictureCrop') {
        for (const [edge, fraction] of Object.entries(edit.crop)) {
            details.push(edge + ': ' + fraction);
            original.push(edge + ': ' + (shape?.drawing?.crop?.[edge] ?? 0));
        }
    } else if (edit.kind === 'pictureAlt') {
        details.push('Alt text: ' + (edit.text || '(empty)'));
        original.push('Alt text: ' + (shape?.drawing?.altText || '(empty)'));
    } else if (edit.kind === 'replaceImage') {
        details.push('This summary omits the replacement picture. Keep the original file to replace it again.');
    } else if (edit.kind === 'textBox') {
        for (const [key, value] of Object.entries(edit.textBox)) {
            details.push(key + ': ' + value);
            original.push(key + ': ' + textBoxValue(shape.textBox, key));
        }
    } else if (edit.kind === 'shapeGradient') {
        details.push(JSON.stringify(edit.gradient));
        original.push(JSON.stringify(shape.drawing.gradient ?? shape.drawing.fill ?? 'none'));
    } else if (edit.kind === 'lineStyle') {
        const initial = lineStyleValues(shape.drawing);
        for (const [key, value] of Object.entries(edit.lineStyle)) {
            details.push(key + ': ' + value);
            original.push(key + ': ' + (initial[key] || 'custom'));
        }
    } else if (edit.kind === 'lineEndpoint') {
        const { end, x, y } = edit.lineEndpoint;
        details.push(`Proposed ${end}: ${positionText(x, y)}`);
    } else if (edit.kind === 'insertShape' && edit.type?.startsWith('line') && edit.x != null) {
        const { type, x, y, width, height, lineFlip } = edit;
        const flipX = lineFlip === 'horizontal' || lineFlip === 'both';
        const flipY = lineFlip === 'vertical' || lineFlip === 'both';
        details.push('type: ' + type, 'Origin: ' + positionText(x, y),
            'Proposed start: ' + positionText(x + (flipX ? width : 0), y + (flipY ? height : 0)),
            'Proposed end: ' + positionText(x + (flipX ? 0 : width), y + (flipY ? 0 : height)));
        if (lineFlip) details.push('lineFlip: ' + lineFlip);
    } else if (edit.kind === 'moveObjects') {
        for (const { shape: id, x, y } of edit.positions) {
            const index = slide?.shapes.findIndex(shape => shape.id === id) ?? -1;
            const object = slide?.shapes[index];
            const label = index < 0 ? `Object ID ${id}` : `Object ${index + 1} (ID ${id})`;
            details.push(label, positionText(x, y));
            original.push(label, object ? positionText(object.x, object.y) : 'Original position unavailable');
        }
    } else if (edit.kind === 'transform' && shape) details.push(recoveryPosition({ ...shape, ...edit }));
    else {
        if (edit.kind === 'insertImage') details.push('This summary omits the image. Keep the original file to insert it again.');
        if (edit.target != null) details.push('Destination: slide ' + (edit.target + 1));
        for (const key of ['row', 'column']) {
            if (edit[key] != null) details.push(key + ' ' + (edit[key] + 1));
        }
        for (const key of ['rows', 'columns', 'type', 'color', 'width', 'height', 'rotation', 'cornerRadius', 'text']) {
            if (edit[key] != null) details.push(key + ': ' + edit[key]);
        }
    }
    if (shape) original.push(recoveryPosition(shape));
    if (edit.kind === 'setHyperlink' || edit.kind === 'removeHyperlink') original.push('Link: ' + (shape?.link ?? 'none'));
    const row = shape?.table?.rows[edit.row];
    const cell = row?.cells.find(cell => cell.column === edit.column);
    if (edit.kind === 'tableText' && cell) original.push('Text: ' + cell.text);
    else if (edit.kind === 'tableTextFormat' && cell) {
        const format = cellTextFormat(shape, cell);
        original.push('First cell: ' + cell.text);
        for (const [key, value] of Object.entries(edit.tableFormat)) {
            details.push(key + ': ' + value);
            original.push(key + ': ' + format[key]);
        }
    }
    else if (edit.kind === 'tableFill' && cell) original.push('Fill: ' + (cell.fill ?? 'none'));
    else if (edit.kind === 'tableBorder' && cell) original.push('Border: ' + (cell.border ?? 'none'));
    else if (edit.kind === 'tableRowHeight' && row) original.push('Height: ' + row.height + ' pt');
    else if (edit.kind === 'tableColumnWidth' && shape?.table) original.push('Width: ' + shape.table.columns[edit.column] + ' pt');
    return { local: details.join('\n'), original: original.join('\n') };

    function positionText(x, y) {
        return `x ${Number(x.toFixed(5))} pt, y ${Number(y.toFixed(5))} pt`;
    }
}
