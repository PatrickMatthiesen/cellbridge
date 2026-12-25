// Keep peer decorations outside editable content, virtual grids and saved files.
const colors = ['#7b43b9', '#b52d68', '#036b9e', '#a65308', '#11736b', '#4b51b8', '#aa392d', '#52721b'];

function colorFor(id, used) {
    let index = 0;
    for (const c of id) index = (index * 31 + c.charCodeAt(0)) % colors.length;
    for (let i = 0; i < colors.length; i++) {
        const color = colors[(index + i) % colors.length];
        if (!used.has(color)) return color;
    }
    return colors[index];
}

function initials(name) {
    const words = name.split(/\s+/u);
    return ([...words[0]][0] + (words.length > 1 ? [...words.at(-1)][0] : '')).toLocaleUpperCase();
}

function element(tag, className) {
    const node = document.createElement(tag);
    node.className = className;
    return node;
}

function clippedMarker({ kind, rect, clip }) {
    const x = Math.max(0, clip?.left ?? 0);
    const y = Math.max(0, clip?.top ?? 0);
    const endX = Math.min(window.innerWidth, clip?.right ?? Infinity);
    const endY = Math.min(window.innerHeight, clip?.bottom ?? Infinity);
    const left = Math.max(rect.left, x);
    const top = Math.max(rect.top, y);
    const right = Math.min(kind === 'caret' ? rect.left + 2 : rect.right, endX);
    const bottom = Math.min(rect.bottom, endY);
    if (!(right > left && bottom > top)) return;
    const node = element('div', 'editor-peer-marker');
    node.dataset.kind = kind;
    Object.assign(node.style, {
        left: left + 'px', top: top + 'px', width: (right - left) + 'px', height: (bottom - top) + 'px',
    });
    if (kind === 'range') {
        // A clipped edge is not the end of a selection.
        if (rect.left < left) node.style.borderLeft = 'none';
        if (rect.top < top) node.style.borderTop = 'none';
        if (rect.right > right) node.style.borderRight = 'none';
        if (rect.bottom > bottom) node.style.borderBottom = 'none';
    }
    return { node, left, top, bottom, x, y, endX, endY };
}

function nameTag(peer, bounds) {
    const tag = element('div', 'editor-peer-tag');
    tag.textContent = peer.name;
    const { left, top, bottom, x, y, endX, endY } = bounds;
    const above = top - y >= 20;
    const position = above ? top - 20 : bottom + 20 <= endY ? bottom : Math.min(top, endY - 20);
    tag.style.top = position + 'px';
    if (endX - left < 100 && left - x > endX - left) {
        tag.style.right = (window.innerWidth - left - 2) + 'px';
        tag.style.maxWidth = Math.min(145, left - x + 2) + 'px';
    } else {
        tag.style.left = left + 'px';
        tag.style.maxWidth = Math.min(145, endX - left) + 'px';
    }
    return tag;
}

export function createRoster(adapter, version) {
    const details = document.querySelector('.editor-presence');
    const summary = details.querySelector('summary');
    const avatars = details.querySelector('.editor-presence-avatars');
    const panel = details.querySelector('.editor-presence-list');
    const list = panel.querySelector('ul');
    const status = element('p', 'editor-presence-message');
    status.setAttribute('role', 'status');
    panel.append(status);
    const layer = element('div', 'editor-peer-layer');
    layer.setAttribute('aria-hidden', 'true');
    const peers = new Map();
    const more = document.createElement('span');
    let revision;

    function highlight(peer) {
        window.clearTimeout(peer.hideTag);
        peer.highlight = true;
        peer.hideTag = window.setTimeout(() => {
            peer.highlight = false;
            if (!details.open) peer.marks.querySelector('.editor-peer-tag')?.remove();
        }, 2400);
    }

    function jump(peer) {
        const result = peer.location && revision === version() && adapter.jump(peer.location);
        if (result !== true) {
            status.textContent = result || 'This location is no longer available.';
            return;
        }
        close();
        highlight(peer);
        paint();
    }

    function close() {
        if (!details.open) return;
        details.open = false;
        if (panel.contains(document.activeElement)) summary.focus({ preventScroll: true });
    }

    function place() {
        if (!details.open) return;
        const parent = details.offsetParent?.getBoundingClientRect();
        if (!parent) return;
        const trigger = summary.getBoundingClientRect();
        panel.style.left = Math.max(6, Math.min(trigger.right - parent.left, parent.width - 6) - panel.offsetWidth) + 'px';
        panel.style.top = (trigger.bottom - parent.top + 4) + 'px';
    }

    details.addEventListener('keydown', event => {
        if (event.key !== 'Escape' || !details.open || event.defaultPrevented) return;
        event.preventDefault();
        event.stopPropagation();
        close();
        summary.focus({ preventScroll: true });
    });
    details.addEventListener('toggle', () => {
        status.textContent = '';
        place();
        paint();
    });
    // Let a pointer user inspect the list without blurring an in-progress edit.
    details.addEventListener('mousedown', event => {
        if (event.button === 0 && event.target.closest('summary, button')) event.preventDefault();
    });
    for (const type of ['pointerdown', 'focusin']) {
        document.addEventListener(type, event => {
            if (details.open && !details.contains(event.target)) close();
        }, true);
    }
    window.addEventListener('resize', place);

    function add(id, name, used) {
        const color = colorFor(id, used);
        const avatar = element('span', 'editor-peer-avatar');
        avatar.textContent = initials(name);
        avatar.title = name;
        const item = document.createElement('li');
        const button = element('button', 'editor-peer-jump');
        button.type = 'button';
        button.dataset.initials = avatar.textContent;
        const person = element('bdi', 'editor-peer-name');
        person.textContent = name;
        const address = element('span', 'editor-peer-address');
        button.append(person, address);
        item.append(button);
        const marks = element('div', 'editor-peer-marks');
        for (const node of [avatar, button, marks]) node.style.setProperty('--peer-color', color);
        const peer = { name, color, avatar, item, button, marks, address };
        button.addEventListener('click', () => jump(peer));
        for (const type of ['pointerenter', 'focus']) {
            button.addEventListener(type, () => {
                highlight(peer);
                paint();
            });
        }
        peers.set(id, peer);
        layer.append(marks);
        return peer;
    }

    function show({ version: incoming, collaborators }) {
        revision = incoming;
        const people = new Map();
        for (const person of collaborators) {
            const name = typeof person?.name === 'string' && person.name.trim();
            if (!name) continue;
            people.set(person.id ?? name, { name, location: person.location });
        }
        const used = new Set();
        for (const [id, peer] of peers) {
            if (peer.name === people.get(id)?.name) used.add(peer.color);
            else {
                window.clearTimeout(peer.hideTag);
                if (peer.item.contains(document.activeElement)) summary.focus({ preventScroll: true });
                peer.item.remove();
                peer.avatar.remove();
                peer.marks.remove();
                peers.delete(id);
            }
        }
        let index = 0;
        for (const [id, { name, location }] of people) {
            const peer = peers.get(id) ?? add(id, name, used);
            used.add(peer.color);
            if (list.children[index] !== peer.item) list.insertBefore(peer.item, list.children[index] ?? null);
            if (index < 3 && avatars.children[index] !== peer.avatar) {
                avatars.insertBefore(peer.avatar, avatars.children[index] ?? null);
            }
            if (JSON.stringify(location) !== JSON.stringify(peer.location)) highlight(peer);
            peer.location = location;
            index++;
        }
        if (peers.size > 3) {
            const count = '+' + (peers.size - 3);
            if (more.textContent !== count) more.textContent = count;
            if (avatars.children[3] !== more) avatars.insertBefore(more, avatars.children[3] ?? null);
            while (avatars.childElementCount > 4) avatars.lastElementChild.remove();
        } else more.remove();
        const label = 'Also here: ' + peers.size + (peers.size === 1 ? ' person' : ' people');
        if (summary.title !== label) {
            avatars.dataset.more = String(Math.max(0, peers.size - 1));
            summary.title = label;
            summary.setAttribute('aria-label', label);
        }
        if (!peers.size) {
            close();
            layer.remove();
        } else if (!layer.isConnected) document.body.append(layer);
        details.hidden = !peers.size;
        paint();
    }

    function paint() {
        const current = revision === version();
        for (const peer of peers.values()) {
            const address = current && peer.location && adapter?.describe(peer.location) || '';
            const description = address || (current ? 'No position shared' : 'Different saved version');
            if (peer.address.textContent !== description || !peer.button.title) {
                peer.address.textContent = description;
                peer.button.disabled = !address;
                peer.button.title = address ? 'Jump to ' + peer.name + ' at ' + address : peer.name + ', ' + description;
                peer.button.setAttribute('aria-label', peer.button.title);
            }
            const nodes = [];
            let label;
            if (address) {
                let markers;
                try { markers = adapter.markers(peer.location); }
                catch { markers = []; } // The editor may be replacing the measured nodes.
                for (const marker of markers) {
                    const bounds = clippedMarker(marker);
                    if (!bounds) continue;
                    nodes.push(bounds.node);
                    if (!label && marker.label !== false) label = bounds;
                }
            }
            if (label && (details.open || peer.highlight) && label.endY - label.y >= 20) nodes.push(nameTag(peer, label));
            peer.marks.replaceChildren(...nodes);
        }
    }

    return { show, paint, get empty() { return peers.size === 0; } };
}
