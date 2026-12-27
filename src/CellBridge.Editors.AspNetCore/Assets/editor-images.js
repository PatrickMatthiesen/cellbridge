export const pictureUploadLimit = Math.floor(1.4 * 1024 * 1024);
export const pictureUploadError = 'Choose a PNG or JPEG picture under 1.4 MiB.';

export function isDocumentImage(source) {
    if (typeof source !== 'string' || !source.startsWith('/') || source.startsWith('//')) return false;
    const prefix = document.body.dataset.apiUrl.replace(/\/$/, '') + '/images/';
    return source.startsWith(prefix) && /^[A-F0-9]{64}$/.test(source.slice(prefix.length));
}
