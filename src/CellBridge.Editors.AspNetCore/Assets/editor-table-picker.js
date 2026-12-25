// The numeric fields are the source of truth, including sizes larger than the preview.
(() => {
    const fields = document.querySelector('.editor-table-size');
    const [rows, columns] = fields.querySelectorAll('input[type="number"]');
    const grid = document.createElement('div');
    grid.className = 'editor-size-grid';
    grid.setAttribute('role', 'grid');
    grid.setAttribute('aria-label', 'Table size');
    fields.append(grid);

    const cells = [];
    const height = 5, width = 8;
    for (let r = 1; r <= height; r++) {
        const row = document.createElement('div');
        row.setAttribute('role', 'row');
        grid.append(row);
        for (let c = 1; c <= width; c++) {
            const cell = document.createElement('button');
            cell.type = 'button';
            cell.setAttribute('role', 'gridcell');
            cell.title = `${r} ${r === 1 ? 'row' : 'rows'}, ${c} ${c === 1 ? 'column' : 'columns'}`;
            cell.setAttribute('aria-label', cell.title);
            cell.addEventListener('pointerenter', () => preview(r, c));
            cell.addEventListener('focus', () => preview(r, c));
            cell.addEventListener('click', () => {
                if (grid.inert || !fields.hasAttribute('data-table-picker') ||
                    rows.disabled || columns.disabled || rows.readOnly || columns.readOnly) return;
                rows.valueAsNumber = r;
                columns.valueAsNumber = c;
                for (const field of [rows, columns]) field.dispatchEvent(new Event('input', { bubbles: true }));
                const insert = cell.form.querySelector('button[type="submit"]');
                if (!insert.disabled) cell.form.requestSubmit(insert);
            });
            cells.push({ r, c, cell });
            row.append(cell);
        }
    }

    function preview(row, column) {
        for (const { r, c, cell } of cells) {
            cell.toggleAttribute('data-filled', r <= row && c <= column);
        }
    }

    function sync() {
        const row = rows.valueAsNumber, column = columns.valueAsNumber;
        const selected = cells.find(item => item.r === row && item.c === column);
        grid.inert = rows.disabled || columns.disabled || rows.readOnly || columns.readOnly;
        for (const item of cells) {
            item.cell.setAttribute('aria-selected', String(item === selected));
            item.cell.tabIndex = item === (selected ?? cells[0]) ? 0 : -1;
        }
        preview(selected?.r ?? 0, selected?.c ?? 0);
    }

    grid.addEventListener('keydown', event => {
        if (event.altKey || event.ctrlKey || event.metaKey || event.isComposing) return;
        const current = cells.find(item => item.cell === event.target);
        if (!current) return;
        let { r, c } = current;
        switch (event.key) {
            case 'ArrowUp': r--; break;
            case 'ArrowDown': r++; break;
            case 'ArrowLeft': c--; break;
            case 'ArrowRight': c++; break;
            case 'Home': c = 1; break;
            case 'End': c = width; break;
            default: return;
        }
        event.preventDefault();
        event.stopPropagation();
        const next = cells.find(item => item.r === r && item.c === c);
        if (!next) return;
        grid.querySelector('[tabindex="0"]').tabIndex = -1;
        next.cell.tabIndex = 0;
        next.cell.focus();
    });
    grid.addEventListener('pointerleave', () => {
        const focused = cells.find(item => item.cell === document.activeElement);
        if (focused) preview(focused.r, focused.c);
        else sync();
    });
    grid.addEventListener('focusout', event => {
        if (!grid.contains(event.relatedTarget)) sync();
    });
    fields.addEventListener('input', sync);
    const observer = new MutationObserver(sync);
    observer.observe(fields.closest('dialog'), { attributes: true, attributeFilter: ['open'] });
    observer.observe(fields, { subtree: true, attributes: true, attributeFilter: ['data-table-picker', 'disabled', 'readonly'] });
    sync();
})();
