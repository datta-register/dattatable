import { describe, expect, it } from "vitest";
import { escapeRegex, escapeSearchValues, getColumns, getDefaultOrder } from "../src/dashboard/columnControl";

describe("columnControl helpers", () => {
    it("escapes regular-expression characters", () => {
        expect(escapeRegex("A.B [x] (y)|z")).toBe("A\\.B \\[x\\] \\(y\\)\\|z");
    });

    it("copies and escapes search values without mutating the input", () => {
        const values = ["A|B", "C.D"];

        expect(escapeSearchValues(values)).toEqual(["A\\|B", "C\\.D"]);
        expect(values).toEqual(["A|B", "C.D"]);
    });

    it("uses column names and defaults for generated columns", () => {
        expect(getColumns([
            { name: "Status", title: "Item Status", order: "asc", searchable: false }
        ])).toEqual([
            expect.objectContaining({
                data: "Status",
                name: "Status",
                title: "Item Status",
                visible: true,
                searchable: false
            })
        ]);

        expect(getDefaultOrder([
            { name: "Status", order: "asc" },
            { name: "Title", order: "desc" }
        ])).toEqual([[0, "asc"], [1, "desc"]]);
    });
});
