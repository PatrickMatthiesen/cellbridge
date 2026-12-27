import { tasklist } from '@mdit/plugin-tasklist';
import MarkdownIt from 'markdown-it';

const markdown = new MarkdownIt({ html: false, linkify: false }).use(tasklist, { disabled: true });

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

export function renderNote(element, text, format) {
    element.dataset.format = format;
    if (format === 'markdown') {
        try {
            element.innerHTML = markdown.render(text.replace(/^\uFEFF/u, ''));
            return;
        } catch {
            // Keep the text readable even if the Markdown renderer cannot process it.
        }
    }
    element.textContent = text;
}
