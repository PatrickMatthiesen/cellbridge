import assert from "node:assert/strict";
import { test } from "node:test";
import { workbookSummary } from "../../src/CellBridge.Editors.AspNetCore/Assets/workbook-summary.js";

test("counts nonempty values and calculates only with plain decimal entries", () => {
    function* selectedValues() {
        yield* ["", " \t", "notes", "=SUM(A1:A2)", "00123", "-01.25", "0x10", "1e3"];
        yield* [" 12.5 ", "-2", "+.5", "1.", "0"];
    }

    assert.equal(workbookSummary(selectedValues()).text, "Count: 11 · Sum: 12 · Average: 2.4");
});

test("keeps decimal arithmetic free of floating-point noise", () => {
    assert.equal(workbookSummary(["0.1", "0.2"]).text, "Count: 2 · Sum: 0.3 · Average: 0.15");
    assert.equal(workbookSummary(["0.1", "0.2", "-0.3"]).text, "Count: 3 · Sum: 0 · Average: 0");
    assert.equal(workbookSummary(["10", "0.1", "0.02", "-10.12"]).text, "Count: 4 · Sum: 0 · Average: 0");
    assert.deepEqual(workbookSummary(["-2", "0", "1"]), {
        text: "Count: 3 · Sum: -1 · Average: -0.3333",
        title: "Count: 3 · Sum: -1 · Average: -0.333333333333333",
    });
    assert.equal(workbookSummary(["0.00001", "0"]).text, "Count: 2 · Sum: 0.00001 · Average: 0.000005");
});

test("returns only the count when there are no numeric entries", () => {
    assert.equal(workbookSummary(["", "\t"]).text, "Count: 0");
    assert.equal(workbookSummary(["text", "=1+2", "007"]).text, "Count: 3");
});
