import { tasklist } from '@mdit/plugin-tasklist';
import MarkdownIt from 'markdown-it';

const markdown = new MarkdownIt({ html: true, linkify: false }).use(tasklist, { disabled: true });

// Recognize raw HTML blocks so list-like text inside them is literal. Both
// kinds of HTML token are escaped and never inserted as markup.
markdown.renderer.rules.html_inline = (tokens, index) => markdown.utils.escapeHtml(tokens[index].content);
markdown.renderer.rules.html_block = (tokens, index) =>
    `<pre>${markdown.utils.escapeHtml(tokens[index].content)}</pre>\n`;

const taskMarker = /^\[[ xX]\]/u;
markdown.block.ruler.before('paragraph', 'notes_task_source', (state, line) => {
    // At the paragraph rule, markdown-it has already resolved list markers,
    // indentation and blockquote prefixes. Capture that source position.
    const position = state.bMarks[line] + state.tShift[line];
    if (state.env.taskOffsets && taskMarker.test(state.src.slice(position, position + 3)))
        state.env.taskOffsets.set(line, position);
    return false;
});

markdown.core.ruler.after('task_list', 'notes_task_controls', state => {
    const { taskOffsets, sourcePrefix } = state.env;
    if (!taskOffsets) return;
    for (const token of state.tokens) {
        if (token.type !== 'inline') continue;
        const position = taskOffsets.get(token.map?.[0]);
        if (position === undefined || !taskMarker.test(token.content)) continue;
        const checkbox = token.children.find(child => child.type === 'checkbox_input');
        if (checkbox) checkbox.attrSet('data-note-task', String(sourcePrefix + position + 1));
    }
});

markdown.validateLink = href => {
    if (/^[\\/]{2}|[\\\u0000-\u0020\u007f]/u.test(href)) return false;
    try {
        const destination = new URL(href, 'https://notes.invalid/');
        return ['http:', 'https:'].includes(destination.protocol) && !destination.username && !destination.password;
    } catch {
        return false;
    }
};

markdown.renderer.rules.image = (tokens, index) => markdown.utils.escapeHtml(tokens[index].content);
markdown.renderer.rules.link_open = (tokens, index, options, environment, renderer) => {
    const token = tokens[index];
    if (!token.attrGet('href').startsWith('#')) {
        token.attrSet('target', '_blank');
        token.attrSet('rel', 'noopener noreferrer');
    }
    return renderer.renderToken(tokens, index, options);
};

// Keep table alignment compatible with the page's ban on inline styles.
for (const rule of ['th_open', 'td_open']) {
    markdown.renderer.rules[rule] = (tokens, index, options, environment, renderer) => {
        const token = tokens[index];
        const style = token.attrIndex('style');
        if (style !== -1) {
            const alignment = token.attrs.splice(style, 1)[0][1].slice('text-align:'.length);
            token.attrSet('data-align', alignment);
        }
        return renderer.renderToken(tokens, index, options);
    };
}

export function renderNote(element, text, format, editableTasks = false) {
    element.dataset.format = format;
    if (format === 'markdown') {
        try {
            const sourcePrefix = text.startsWith('\uFEFF') ? 1 : 0;
            const environment = editableTasks ? { taskOffsets: new Map(), sourcePrefix } : {};
            element.innerHTML = markdown.render(text.slice(sourcePrefix), environment);
            return;
        } catch {
            // Keep the text readable even if the Markdown renderer cannot process it.
        }
    }
    element.textContent = text;
}
