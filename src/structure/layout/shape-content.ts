/** Decides which shapes carry information for a reader. The AI IR uses this rule. */
import type { ParsedShapeAsset } from "../../model/index.js";
import type { OrientedConnection } from "./shape-graph.js";
import type { ShapeTarget } from "./shape-targets.js";

/**
 * Returns the indexes of decoration shapes: no text, no connector to another shape,
 * and no pointer that lands on text, a shape, or a picture.
 * Outputs leave them out, because a bare shape kind tells a reader or a model nothing.
 */
function findDecorativeShapes(
    shapes: ParsedShapeAsset[],
    connectorEnds: Map<number, OrientedConnection>,
    targets: ShapeTarget[]
): Set<number> {
    const joined = new Set<number>();
    for (const [connector, ends] of connectorEnds) {
        if (ends.from === null && ends.to === null) continue;
        joined.add(connector);
        if (ends.from !== null) joined.add(ends.from);
        if (ends.to !== null) joined.add(ends.to);
    }
    const pointing = new Set(
        targets
            .filter((target) => target.text || target.targetShapeIndex !== null || target.targetImageIndex !== null)
            .map((target) => target.shapeIndex)
    );
    const decorative = new Set<number>();
    shapes.forEach((shape, index) => {
        if (!shape || String(shape.text ?? "").trim()) return;
        if (!joined.has(index) && !pointing.has(index)) decorative.add(index);
    });
    return decorative;
}

export { findDecorativeShapes };
