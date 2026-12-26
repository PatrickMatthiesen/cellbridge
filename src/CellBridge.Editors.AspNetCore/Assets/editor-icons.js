(() => {
    'use strict';

    // Each glyph has a silhouette and a detail, both drawn on a 24-unit grid.
    // The third entry optionally gives the detail a semantic color.
    const page = 'M6 2.5h8l5 5v12a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2v-15a2 2 0 0 1 2-2ZM14 3v5h5';
    const panel = 'M4.5 4h15A2.5 2.5 0 0 1 22 6.5v11a2.5 2.5 0 0 1-2.5 2.5h-15A2.5 2.5 0 0 1 2 17.5v-11A2.5 2.5 0 0 1 4.5 4Z';
    const lens = 'M17.5 10.5a7 7 0 1 1-14 0 7 7 0 0 1 14 0Z';
    const x = 'M4 6l9 12M13 6 4 18';
    const indent = 'M3 4h18M11 9h10M11 15h7M3 20h18';
    const align = 'M3 4.5h18M3 14.5h18';
    const sheet = 'M5 3h14v18H5z';
    const note = 'M6 3H18a2 2 0 0 1 2 2v10l-6 6H6a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2ZM14 21v-6h6';
    const image = 'M3 17 9 10l5 6 3-3 4 5';
    const bubble = 'M5 3.5h14A2.5 2.5 0 0 1 21.5 6v9a2.5 2.5 0 0 1-2.5 2.5h-8l-5 4v-4H5A2.5 2.5 0 0 1 2.5 15V6A2.5 2.5 0 0 1 5 3.5Z';
    const change = 'M11 20H5V4h14v6M9 8h6m-6 4h3';
    const decimal = 'M3 10v.1M7 6.5a2.5 3.5 0 1 1 5 0 2.5 3.5 0 1 1-5 0ZM16 6.5a2.5 3.5 0 1 1 5 0 2.5 3.5 0 1 1-5 0Z';
    const sort = 'M17 3v18m-4-4 4 4 4-4';
    const cells = 'M3 5h18v14H3z';
    const remove = 'M15 15l6 6m-6 0 6-6';
    const glyphs = {
        // Navigation, file actions and appearance
        back: ['M21 12H4', 'm10 5-7 7 7 7'],
        arrow: ['M3 12h17', 'm14 5 7 7-7 7'],
        'chevron-left': ['m15 5-7 7', 'm8 12 7 7'],
        'chevron-right': ['m9 5 7 7', 'm16 12-7 7'],
        'chevron-down': ['m5 9 7 7', 'm12 16 7-7'],
        'chevron-up': ['m5 15 7-7', 'm12 8 7 7'],
        close: ['M5.5 5.5l13 13', 'm5.5 18.5 13-13'],
        check: ['m3 12 6 6', 'M9 18 21 5', 'success'],
        plus: ['M4 12h16', 'M12 4v16'],
        minus: ['M4 12h11', 'M15 12h5'],
        more: ['M4 12h.1M20 12h.1', 'M12 12h.1', null, 3.8],
        action: ['M3 6h4m4 0h10M3 12h11m4 0h3M3 18h6m4 0h8', 'M9 4v4m7 2v4m-5 2v4'],
        file: [page, 'M8 12h7M8 16h5'],
        folder: ['M2.5 9V5.5A1.5 1.5 0 0 1 4 4h5l2 2h7a2 2 0 0 1 2 2v1', 'M2.5 10.5h19l-2 8A2 2 0 0 1 17.6 20H6a2 2 0 0 1-1.9-1.5Z'],
        word: [page, 'M8 11.5h7m-7 3.5h7m-7 3.5h4'],
        workbook: [page, 'M7.5 11h8v7h-8zM7.5 14.5h8m-5-3.5v7'],
        slides: [page, 'M7.5 11h8v5h-8zM11.5 16v2.5m-2 0h4'],
        save: ['M5 3h11l5 5v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2ZM8 3v6h7V3', 'm7.5 15 3 3 6-6'],
        download: ['M3 15v3a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-3', 'M12 3v12m-5-5 5 5 5-5'],
        export: ['M12 5H5a2 2 0 0 0-2 2v12a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-7', 'M10 14 21 3m-7 0h7v7'],
        print: ['M6 8V3h12v5M6 17H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2', 'M6 14h12v7H6zM17.5 11h1'],
        info: ['M21 12a9 9 0 1 1-18 0 9 9 0 1 1 18 0Z', 'M11 11h1v5m-1.5 0h3M12 7.5v.2'],
        help: ['M21 12a9 9 0 1 1-18 0 9 9 0 1 1 18 0Z', 'M9 9a3 2.7 0 1 1 4.5 2.4Q12 12.2 12 14m0 3v.2'],
        history: ['M4 9a8.6 8.6 0 1 1 1 8M3 4v6h6', 'M12 7v5l4 2.5'],
        keyboard: [panel, 'M6 9h.2M10 9h.2M14 9h.2M18 9h.2M7 12.5h.2M11 12.5h.2M15 12.5h.2M8 16h8'],
        undo: ['M4 9h10.5a6 6 0 1 1 0 12H10', 'm9 3-6 6 6 6'],
        redo: ['M20 9H9.5a6 6 0 1 0 0 12H14', 'm15 3 6 6-6 6'],
        search: [lens, 'm16 16 5 5'],
        tools: ['M3 5h13M3 11h6M3 17h4', 'M19 13a4.5 4.5 0 1 1-9 0 4.5 4.5 0 1 1 9 0Zm-1 3 4 4'],
        replace: ['M3 7h15m-4-4 4 4-4 4M21 17H6m4 4-4-4 4-4', 'M3 11v3m18-4v3', 'icon-format'],
        focus: ['M3 9V4h5m8 0h5v5M3 15v5h5m8 0h5v-5', 'M7 10h10M7 14h7'],
        view: ['M2 12Q12-2 22 12 12 26 2 12Z', 'M15 12a3 3 0 1 1-6 0 3 3 0 1 1 6 0Z'],
        layout: [panel, 'M2 9h20M9 9v11'],
        classic: [panel, 'M2 9h20M6 12v5m4-5h7m-7 4h9'],
        'single-line': [panel, 'M5.5 12h2m3 0h3m3 0h2'],
        system: ['M4 3.5h16a2 2 0 0 1 2 2v10a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2v-10a2 2 0 0 1 2-2ZM12 18v3m-4 0h8', 'M12 7a3.5 3.5 0 1 0 0 7Z'],
        light: ['M16.5 12a4.5 4.5 0 1 1-9 0 4.5 4.5 0 1 1 9 0Z', 'M12 2v2m0 16v2M2 12h2m16 0h2M5 5l1.5 1.5m11 11L19 19M5 19l1.5-1.5m11-11L19 5', 'icon-edit'],
        dark: ['M20.5 14.5A9 9 0 1 1 9.5 3a8.5 8.5 0 0 0 11 11.5Z', 'M17.5 3.5v6m-3-3h6', 'icon-format'],
        appearance: ['M21 12a9 9 0 1 1-18 0 9 9 0 1 1 18 0Z', 'M12 3v18m0-14 3 3m-3 1 5 5m-5-1 3 3'],
        'switch-background': [page, 'M11.5 10.5a4 4 0 1 0 0 8Zm3 1 1 2m-1 4 1-2'],
        fit: ['M3 8V4h4m10 0h4v4M3 16v4h4m10 0h4v-4', 'M7 9h10v6H7z'],
        // Clipboard and typography
        clipboard: ['M8 5H6a2 2 0 0 0-2 2v12a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7a2 2 0 0 0-2-2h-2', 'M8 4h2a2 2 0 0 1 4 0h2v3H8zM8 11h8m-8 4h5', 'icon-edit'],
        paste: ['M8 5H5a2 2 0 0 0-2 2v11a2 2 0 0 0 2 2h3M15 5h2v2M7 4h2a2 2 0 0 1 4 0h2v3H7z', 'M11 10h7l3 3v8H11zM14 15h3m-3 3h4', 'icon-edit'],
        copy: ['M7 16H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v2', 'M9 9h9l3 3v7a2 2 0 0 1-2 2H9Z'],
        cut: ['M8 9 21 20M8 15 21 4', 'M9 7a3 3 0 1 1-6 0 3 3 0 1 1 6 0ZM9 17a3 3 0 1 1-6 0 3 3 0 1 1 6 0Z', 'icon-media'],
        'format-painter': ['M18 6h3v6l-9 2v2m-2 0h4v4a2 2 0 0 1-4 0Z', 'M4 3h12a2 2 0 0 1 2 2v2a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2Z', 'icon-edit'],
        'clear-format': ['M3 7V4h15v3m-7-3L7 19m-4 0h6', 'm12 17 6-7 4 4-6 7h-2l-3-3 1-1Zm2-2 4 4m-2 2h6', 'icon-format'],
        bold: ['M6.5 20V4h6a4 4 0 0 1 0 8h-6m6 0h1.3a4 4 0 0 1 0 8H6.5', 'M6.5 12h5.7', null, 2.9],
        italic: ['M10 4h9m-4.5 0-5 16', 'M5 20h9', null, 2.2],
        underline: ['M6 3.5v7a6 6 0 0 0 12 0v-7', 'M4 21h16', null, 2],
        strike: ['M17 7c-1-4-10-4.5-10 .5 0 2 1.6 3.2 5 4.5s5 2.2 5 4.5c0 5-10 5-11 .2', 'M3 12h18', null, 1.95],
        subscript: [x, 'M15 16a2.8 2.8 0 1 1 5 1.5L15 22h6'],
        superscript: [x, 'M15 5a2.8 2.8 0 1 1 5 1.5L15 11h6'],
        type: ['M3.5 8V4.5h17V8M12 5v15', 'M8 20h8', null, 2],
        'font-grow': ['m2 19 6-15 6 15M4 14h8', 'M18 4v9m-4-4 4-5 4 5'],
        'font-shrink': ['m2 19 6-15 6 15M4 14h8', 'M18 4v9m-4-5 4 5 4-5'],
        'text-color': ['M5.5 16 11.5 3h1l6 13M8 11h8', 'M4 20.5h16', 'danger'],
        highlight: ['M8 11.5 16 2l5 4.5-8 9.5zM8 12l-3 1-2 4 5.5-1 2-2', 'M4 21h16', 'icon-highlight'],
        fill: ['m3 10 7-7 8 8-7 6.5a2 2 0 0 1-2.8 0L3 12.3A1.6 1.6 0 0 1 3 10Zm0 1h14M7 2l5 5M20 13q-4 5 0 5t0-5Z', 'M4 21h16', 'icon-media'],
        'align-left': [align, 'M3 9.5h12M3 19.5h9'],
        'align-center': [align, 'M6 9.5h12M7.5 19.5h9'],
        'align-right': [align, 'M9 9.5h12M12 19.5h9'],
        justify: [align, 'M3 9.5h18M3 19.5h18'],
        bullets: ['M9 5h12M9 12h10M9 19h12', 'M3 5h1m-1 7h1m-1 7h1'],
        numbering: ['M10 5h11M10 12h9M10 19h11', 'M3 5l2-1v5m-2 0h4M3 15a2 2 0 1 1 3.4 1.5L3 20h4'],
        indent: [indent, 'm3 9 4 3-4 3'],
        outdent: [indent, 'm7 9-4 3 4 3'],
        'line-spacing': ['M11 5h10M11 12h8M11 19h10', 'M5 4v16m-3-3 3 3 3-3M2 7l3-3 3 3'],
        paragraph: ['M15 4H9a5 5 0 0 0 0 10h2M11 4v16', 'M19 4h-3v16'],
        heading: ['M5 4v16M19 4v16', 'M5 12h14', null, 2.2],
        styles: ['M3 17 8 4h1l5 13M5 13h7m-9 7h7', 'm13 19 6-8 3 2-6 8h-3Z', 'icon-format'],
        // Pages, references and review
        html: [page, 'm9 12-2.5 2.5L9 17m5-5 2.5 2.5L14 17m-3 1 1-7', 'icon-media'],
        pdf: ['M6 11V3h9l4 4v4M15 3v5h4', 'M3 21v-7h2.5a2 2 0 1 1 0 4H3m7-4h1a3.5 3.5 0 1 1 0 7h-1zm7 7v-7h4m-4 3.5h3', 'danger'],
        'page-break': ['M4 3v4a1.5 1.5 0 0 0 1.5 1.5h13A1.5 1.5 0 0 0 20 7V3M4 21v-4a1.5 1.5 0 0 1 1.5-1.5h13A1.5 1.5 0 0 1 20 17v4', 'M2 12h3m3.5 0h2m3 0h2m3.5 0h3'],
        'page-number': [sheet, 'm11 10-1.5 8M15 10l-1.5 8M8 12.5h9m-9.5 3h9'],
        'page-size': ['M4 3h11v13H4z', 'M4 20h11m-11-1v2m11-2v2m4-18v13m-1-13h2m-2 13h2'],
        'page-setup': ['M13 21H5V3h14v6M9 8h6m-6 4h2', 'M14 13h8m-8 5h8m-6-7v4m4 1v4'],
        orientation: ['M4 16H3V3h13v3', 'M7 9h14v12H7zM10 13h8m-8 4h5'],
        margins: [sheet, 'M9 7h6v10H9z'],
        columns: [sheet, 'M8 7h2m4 0h2M8 10.5h2m4 0h2M8 14h2m4 0h2M8 17.5h2m4 0h2'],
        header: [sheet, 'M5 9h14M9 6h6', 'icon-edit'],
        footer: [sheet, 'M5 15h14M9 18h6', 'icon-edit'],
        contents: ['M3 4h18v16H3zM6.5 8h7M8 12h4.5M8 16h6', 'M17.5 8h.1m-.1 4h.1m-.1 4h.1'],
        footnote: ['M3 15 7 5l4 10M5 11h4m-6 9h15', 'M15 5l3-2v8m-3 0h6M3 17.5h8', 'icon-format'],
        settings: ['M10 2h4l.7 2.8 2 .9 2.5-1.1 2 3.5-2 2.1v3.6l2 2.1-2 3.5-2.5-1.1-2 .9L14 22h-4l-.7-2.8-2-.9-2.5 1.1-2-3.5 2-2.1v-3.6l-2-2.1 2-3.5 2.5 1.1 2-.9Z', 'M15.5 12a3.5 3.5 0 1 1-7 0 3.5 3.5 0 1 1 7 0Z'],
        picture: [panel, image + 'M16.5 8.5a1.5 1.5 0 1 1-3 0 1.5 1.5 0 1 1 3 0Z', 'icon-media'],
        'picture-replace': ['M11 19H3V5h12M3 16l5-6 3 4', 'M14 10h7l-3-3m3 3-3 3M21 18h-7l3-3m-3 3 3 3', 'icon-media'],
        'alt-text': ['M20 12V4H3v16h8M3 15l5-6 4 5', 'M13 16h9m-9 4h6'],
        link: ['m10.5 8.5 3-3a4.25 4.25 0 0 1 6 6l-3 3m-3 1-3 3a4.25 4.25 0 0 1-6-6l3-3', 'm8.5 15.5 7-7', 'icon-media'],
        comment: [bubble, 'M7 8.5h10M7 12.5h6'],
        'comment-add': [bubble, 'M12 7v7m-3.5-3.5h7', 'success'],
        note: [note, 'M8 8h8m-8 4h5', 'icon-edit'],
        edit: ['M4 16 16.5 3.5l4 4L8 20H4zM14 6l4 4', 'M12 20h9', 'icon-edit'],
        suggest: [change, 'M13 18.5 19.5 12l2.5 2.5-6.5 6.5H13Z', 'icon-edit'],
        accept: [change, 'm13 17 3 3 6-7', 'success'],
        reject: [change, 'm14 14 7 7m-7 0 7-7', 'danger'],
        previous: ['M6 4v16', 'M21 12H10m5-5-5 5 5 5'],
        next: ['M18 4v16', 'M3 12h11m-5-5 5 5-5 5'],
        delete: ['M3 6h18M6 6l1 14h10l1-14M9 6V3h6v3', 'M10 10v6m4-6v6', 'danger'],
        clear: ['m3 14 11-11 7 7-11 11H9zM8 9l7 7', 'M11 21h10', 'icon-format'],
        // Tables, cells and data
        table: [panel + 'M8.5 9v11m7-11v11M2 14.5h20', 'M2 9h20', 'icon-media'],
        'table-layout': [cells + 'M3 12h18M10 5v14', 'M14 8.5h3M6 15.5h1'],
        row: [panel, 'M2 9h20M2 15h20'],
        column: [panel, 'M8.5 4v16M15.5 4v16'],
        'row-above': ['M3 11h18v9H3zM9 11v9m6-9v9', 'M12 3v5M9.5 5.5h5', 'success'],
        'row-below': ['M3 4h18v9H3zM9 4v9m6-9v9', 'M12 16v5m-2.5-2.5h5', 'success'],
        'column-left': ['M11 3h9v18h-9zM11 9h9m-9 6h9', 'M3 12h5M5.5 9.5v5', 'success'],
        'column-right': ['M4 3h9v18H4zM4 9h9m-9 6h9', 'M16 12h5m-2.5-2.5v5', 'success'],
        'row-delete': ['M11 20H3V4h18v7M3 9h18M3 14h8', remove, 'danger'],
        'column-delete': ['M11 20H3V4h18v7M9 4v16m6-16v7', remove, 'danger'],
        'row-height': ['M3 6h10v12H3zM3 12h10', 'M18 3v18m-3-15 3-3 3 3m-6 12 3 3 3-3'],
        'column-width': ['M6 11h12v10H6zM12 11v10', 'M3 6h18M6 3 3 6l3 3m12-6 3 3-3 3'],
        borders: ['M3 3h18v18H3z', 'M12 3v3m0 4v4m0 4v3M3 12h3m4 0h4m4 0h3'],
        'wrap-text': ['M3 5h18M3 11h12M3 17h4', 'M15 11h2.5a3.5 3.5 0 0 1 0 7H11m3-3-3 3 3 3'],
        'align-top': ['M4 4h16', 'M6 8.5h12m-12 4h9'],
        'align-middle': ['M4 4h16M4 20h16', 'M6 10h12m-12 4h9'],
        'align-bottom': ['M4 20h16', 'M6 11.5h12m-12 4h9'],
        merge: ['M3 8V5h18v3M3 16v3h18v-3', 'M2 12h7M6 9l3 3-3 3m16-3h-7m3-3-3 3 3 3'],
        split: ['M3 8V5h18v3M3 16v3h18v-3M12 5v14', 'M8 12H2m3-3-3 3 3 3m11-3h6m-3-3 3 3-3 3'],
        range: ['M3 8V3h5m8 0h5v5m0 8v5h-5m-8 0H3v-5', 'M8 8h8v8H8z'],
        format: ['M12 20H3V4h18v5M3 9h18M9 9v11M3 14h8', 'm13 18 6-6 3 3-6 6h-3Z', 'icon-format'],
        percent: ['M9 7a3 3 0 1 1-6 0 3 3 0 1 1 6 0Zm12 10a3 3 0 1 1-6 0 3 3 0 1 1 6 0Z', 'M5 21 19 3'],
        comma: ['M14 14c0 2.6-1.6 4.7-4.5 6', 'M14 14a1.2 1.2 0 1 1-2.4 0 1.2 1.2 0 1 1 2.4 0Z', null, 2.5],
        currency: ['M17.5 7.5c-1-4-11-4-11 1 0 4.5 11 2.5 11 7.5 0 4.5-10 5-11 1', 'M12 2v20'],
        'increase-decimal': [decimal, 'M3 17.5h15m-4-4 4 4-4 4'],
        'decrease-decimal': [decimal, 'M18 17.5H3m4-4-4 4 4 4'],
        autosum: ['M19 7V4H5l8 8-8 8', 'M5 20h14v-3', null, 1.95],
        function: ['M15 4q-5-3-6 3L6 18q-1 4-4 2M5 10h8', 'M14 12l7 8m-7 0 7-8', 'icon-format'],
        'sort-ascending': ['M3 4h3m-3 5h5m-5 5h7m-7 5h9', sort],
        'sort-descending': ['M3 4h9m-9 5h7m-7 5h5m-5 5h3', sort],
        filter: ['M3 4h18l-7 9v6l-4 2v-8Z', 'M7 9h10'],
        validation: [panel, 'm6 12 4 4 8-8', 'success'],
        dropdown: ['M2.5 7h19v10h-19zM6 12h4', 'm14 11 2 2 2-2'],
        'conditional-formatting': [panel + 'M2 9h20M8.5 9v11', 'M12 13h6m-6 3.5h3', 'icon-format'],
        freeze: [panel + 'M2 9h20M8 4v16', 'M15 11v7m-3-5.5 6 4m-6 0 6-4', 'icon-media'],
        unfreeze: ['M11 20H3V4h18v7M3 9h18M8 4v16', 'M13 21l8-8m-8 0 8 8', 'icon-media'],
        chart: ['M3 3v17h18M7 16v-6h3v6zm10 0V7h3v9Z', 'M12 16V4h3v12Z', 'icon-media'],
        // Slides and drawing
        slide: [panel, 'M6 9h12m-12 4h7'],
        'new-slide': ['M12 5H3v15h18v-9M7 10h5m-5 5h10', 'M18 2v7m-3.5-3.5h7', 'success'],
        'duplicate-slide': ['M6 16H3V4h14v3', 'M7 8h14v12H7zM11 12h6m-6 4h3'],
        'duplicate-object': ['M6 16H3V3h13v3', 'M8 8h13v13H8zM11 14.5h7m-3.5-3.5v7'],
        'slide-actions': [panel, 'M6 12h.2M12 12h.2M18 12h.2'],
        present: ['M2 4h20M4 4v13h16V4M12 17v4m-4 0h8', 'M10 7.5v6l5-3Z'],
        'presenter-view': ['M2 4h20v15H2zM14 4v15m3-10h2m-2 4h2', 'M6 8.5v6l5-3Z'],
        notes: ['M3 4h18v10H3zM7 8h10', 'M4 17.5h16M4 21h10', 'icon-edit'],
        thumbnails: [panel + 'M10 4v16', 'M5 8h2m-2 4h2m-2 4h2'],
        outline: [panel + 'M9 4v16', 'M5 8h1m-1 4h1m-1 4h1M13 8h5m-5 4h4m-4 4h5'],
        'shape-outline': ['M11 19H4V4h15v6', 'm13 18 6-7 3 3-6 7h-3Z', 'icon-format'],
        shapes: ['M8 16H3V4h12v4', 'M21 15a6 6 0 1 1-12 0 6 6 0 1 1 12 0Z', 'icon-format'],
        'line-style': ['M3 6h18M3 18h3m4 0h3m4 0h4', 'M3 12h10m4 0h4'],
        'text-box': ['M3 8V5h3m12 0h3v3M3 16v3h3m12 0h3v-3', 'M8 8h8m-4 0v8m-2 0h4'],
        'text-layout': [panel, 'M6 8h12M6 12h9m-9 4h12'],
        'theme-colors': ['M5 3h6v15a3 3 0 1 1-6 0ZM11 10l5-5 4 4-9 9', 'M13 15h8v6H8M5 9h6m-6 5h6', 'icon-format'],
        background: [panel, 'M3 18 16 5m-7 15L21 8m-6 12 6-6', 'icon-media'],
        arrange: ['M3 3h12v12H3z', 'M9 18v3h12V9h-3', 'icon-format'],
        'align-objects': ['M3 3v18', 'M7 5h14v5H7zm0 9h9v5H7z'],
        'size-position': ['M5 3v3M2 6h6m-3 0v8M10 6h10M5 18v3m-2-2h4', 'M10 10h11v10H10z'],
        move: ['M3 12h18M12 3v18', 'M6 9l-3 3 3 3m12-6 3 3-3 3M9 6l3-3 3 3M9 18l3 3 3-3'],
        resize: ['M3 11V4h7M14 20h7v-7', 'M3 15v5h5m-5 0L21 4m-5 0h5v5'],
        rotate: ['M5 7a8.6 8.6 0 1 1-1 8M4 2v6h6', 'M12 8.5l4 4-4 4-4-4Z'],
        crop: ['M3 6h15v15M6 3v15h15', 'M10 14 21 3', 'icon-media'],
    };

    const aliases = {
        page: 'file', document: 'word', sheet: 'workbook', presentation: 'slides',
        'version-history': 'history', 'download-copy': 'download', 'document-info': 'info',
        'keyboard-shortcuts': 'keyboard', shortcuts: 'keyboard', find: 'search',
        'focus-mode': 'focus', chevron: 'chevron-right', 'arrow-left': 'back', 'arrow-right': 'arrow',
        'theme-dark': 'dark', 'theme-light': 'light', 'theme-system': 'system', moon: 'dark', sun: 'light',
        'layout-classic': 'classic', 'layout-single-line': 'single-line', 'ribbon-layout': 'layout',
        'ribbon-classic': 'classic', 'ribbon-single-line': 'single-line',
        'font-color': 'text-color', 'text-highlight': 'highlight', 'fill-color': 'fill',
        strikethrough: 'strike', 'clear-formatting': 'clear-format', 'increase-indent': 'indent',
        'decrease-indent': 'outdent', 'bullet-list': 'bullets', 'ordered-list': 'numbering',
        'align-justify': 'justify', left: 'align-left', center: 'align-center', right: 'align-right',
        'indent-decrease': 'outdent', 'indent-increase': 'indent',
        'font-increase': 'font-grow', 'font-decrease': 'font-shrink',
        'insert-page-break': 'page-break', 'page-numbers': 'page-number', 'table-of-contents': 'contents',
        'insert-picture': 'picture', image: 'picture', 'new-comment': 'comment-add', comments: 'comment',
        'insert-table': 'table', 'insert-chart': 'chart', 'merge-cells': 'merge', 'split-cells': 'split',
        unmerge: 'split', wrap: 'wrap-text', border: 'borders', 'delete-column': 'column-delete',
        'delete-row': 'row-delete', 'auto-sum': 'autosum', decimals: 'increase-decimal',
        'decimal-increase': 'increase-decimal', 'decimal-decrease': 'decrease-decimal',
        'sort-asc': 'sort-ascending', 'sort-desc': 'sort-descending', 'data-validation': 'validation',
        shape: 'shapes', 'insert-shape': 'shapes', 'insert-text-box': 'text-box', 'slide-layout': 'layout',
        'shape-fill': 'fill', 'slide-show': 'present', 'speaker-notes': 'notes',
    };

    function create(name) {
        const app = document.body?.dataset.editorApp;
        const key = Object.hasOwn(aliases, name) ? aliases[name] : name;
        const [body, detail, tone, weight] = Object.hasOwn(glyphs, key) ? glyphs[key] : glyphs.action;
        const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
        svg.setAttribute('class', 'cb-icon');
        svg.setAttribute('viewBox', '0 0 24 24');
        svg.setAttribute('width', '18');
        svg.setAttribute('height', '18');
        svg.setAttribute('aria-hidden', 'true');
        svg.setAttribute('focusable', 'false');
        svg.setAttribute('fill', 'none');
        svg.setAttribute('stroke', 'currentColor');
        svg.setAttribute('stroke-width', '1.7');
        svg.setAttribute('stroke-linecap', 'round');
        svg.setAttribute('stroke-linejoin', 'round');

        function path(data, width) {
            const node = document.createElementNS(svg.namespaceURI, 'path');
            node.setAttribute('d', data);
            if (width) node.setAttribute('stroke-width', width);
            svg.append(node);
            return node;
        }

        path(body, weight);
        const accent = 'var(--cb-icon-accent, currentColor)';
        const secondary = path(detail, key === 'bullets' || key === 'slide-actions' ? 3.2 : weight);
        secondary.setAttribute('stroke', tone ? 'var(--cb-' + tone + ', ' + accent + ')' : accent);

        // These paths are live swatches. Each editor supplies its own selected
        // color and mixed/empty state without replacing the button's SVG.
        if (key === 'text-color' || key === 'fill' && app === 'workbook') {
            secondary.setAttribute('class', key === 'text-color' ? 'color-stripe text-color-stripe' : 'color-stripe');
            secondary.setAttribute('stroke-width', '3');
            if (app === 'workbook') {
                secondary.setAttribute('d', 'M3 19.5h18V22H3z');
            }
        }
        if (key === 'highlight') {
            secondary.setAttribute('class', 'highlight-stripe');
            secondary.setAttribute('stroke-width', '3');
            path('M14 18h7v4h-7zm0 4 7-4', 1.4).setAttribute('class', 'highlight-unset');
        }
        return svg;
    }

    window.CellBridgeIcons = { create };
})();
