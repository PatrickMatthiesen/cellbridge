export function workbookSummary(values) {
    const decimal = /^[+-]?(?:(?:0|[1-9]\d*)(?:\.\d*)?|\.\d+)$/;
    let count = 0;
    let numericCount = 0;
    let sum = 0n;
    let scale = 0;

    for (const raw of values) {
        const value = raw.trim();
        if (value === "") continue;
        count++;
        if (!decimal.test(value) || !Number.isFinite(Number(value))) continue;

        // Add decimals as integers at a common scale to avoid rounding each addition.
        const point = value.indexOf(".");
        const places = point === -1 ? 0 : value.length - point - 1;
        if (places > scale) {
            sum *= 10n ** BigInt(places - scale);
            scale = places;
        }
        sum += BigInt(value.replace(".", "")) * 10n ** BigInt(scale - places);
        numericCount++;
    }

    const summary = `Count: ${count}`;
    if (numericCount === 0) return summary;

    const format = number => Number(number.toPrecision(15)).toString();
    const total = Number(`${sum}e-${scale}`);
    const average = total / numericCount;
    return `${summary} · Sum: ${format(total)} · Average: ${format(average)}`;
}
