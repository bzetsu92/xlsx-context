import { describe, expect, it } from "vitest";
import { findDecorativeShapes } from "../../../../../src/structure/layout/shape-content.ts";

const shape = (text = "") => ({ text });
const target = (shapeIndex, fields = {}) => ({
    shapeIndex,
    text: null,
    targetShapeIndex: null,
    targetImageIndex: null,
    ...fields,
});

describe("findDecorativeShapes", () => {
    it("marks only shapes without text, connectors, or useful pointers", () => {
        const shapes = [
            shape("Start"), // 0: has text
            shape(), // 1: joined by connector 2
            shape(), // 2: connector from 0 to 1
            shape(), // 3: bare icon
            shape(), // 4: loose line that ends on empty cells
            shape(), // 5: callout-like shape that points at cell text
        ];
        const connectorEnds = new Map([
            [2, { from: 0, to: 1, arrow: "end" }],
            [4, { from: null, to: null, arrow: "end" }],
        ]);
        const targets = [target(4), target(5, { text: "Total" })];

        expect([...findDecorativeShapes(shapes, connectorEnds, targets)]).toEqual([3, 4]);
    });
});
