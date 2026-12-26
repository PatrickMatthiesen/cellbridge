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
        const units = BigInt(point === -1 ? value : value.replace(".", ""));
        sum += places === scale ? units : units * 10n ** BigInt(scale - places);
        numericCount++;
    }

    const summary = `Count: ${count}`;
    if (numericCount === 0) return { text: summary, title: summary };

    const total = Number(`${sum}e-${scale}`);
    const average = total / numericCount;
    const format = render => `${summary} · Sum: ${render(total)} · Average: ${render(average)}`;
    // Keep repeating averages short in the footer. Preserve tiny values and
    // expose the full precision on hover without scanning the range twice.
    const compact = number => Math.abs(number) < 0.0001 || Math.abs(number) >= 1e10
        ? Number(number.toPrecision(5)).toString() : Number(number.toFixed(4)).toString();
    return { text: format(compact), title: format(number => Number(number.toPrecision(15)).toString()) };
}
