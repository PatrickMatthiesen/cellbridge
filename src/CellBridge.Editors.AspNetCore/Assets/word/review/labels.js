const reviewDateFormat = new Intl.DateTimeFormat(undefined, { dateStyle: 'medium', timeStyle: 'short' });
const reviewNames = {
    insert: 'Insertion', delete: 'Deletion', paragraphInsert: 'Inserted paragraph break',
    paragraphDelete: 'Deleted paragraph break',
};

export function reviewName(item) {
    return reviewNames[item.kind] ?? (item.parentId != null ? 'Reply' : item.resolved ? 'Resolved comment' : 'Comment');
}

export function reviewDate(item) {
    if (!item.date) return '';
    const date = new Date(item.date);
    return Number.isNaN(date.valueOf()) ? item.date : reviewDateFormat.format(date);
}

export function reviewTitle(item) {
    return [reviewName(item), item.author, reviewDate(item)].filter(Boolean).join(' · ');
}
