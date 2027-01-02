import { EMU_PER_PX } from "./types";
import { attr, boolAttr, child, children, numAttr } from "./xml";

/** One a:path of a custom geometry, as SVG path data in the shape's own pixels. */
export interface CustomPath {
	d: string;
	/** False for `fill="none"`: an outline with nothing inside it. */
	filled: boolean;
	/** False for `stroke="0"`: a filled area the outline leaves alone. */
	stroked: boolean;
}

interface Point {
	x: number;
	y: number;
}

/**
 * Read the outline an a:custGeom draws inside a frame of `w` by `h` pixels.
 *
 * Returns null when there is no outline to read, or when it is written in terms
 * of guide formulas (a:gdLst), which are not evaluated. The caller then falls
 * back to the plain rectangle.
 */
export function parseCustomPaths(spPr: Element | null, w: number, h: number): CustomPath[] | null {
	const paths = children(child(child(spPr, "custGeom"), "pathLst"), "path");
	if (paths.length === 0) return null;
	const out: CustomPath[] = [];
	for (const path of paths) {
		const d = pathData(path, w, h);
		if (d === null) return null;
		out.push({
			d,
			filled: attr(path, "fill") !== "none",
			stroked: boolAttr(path, "stroke") ?? true,
		});
	}
	return out;
}

/**
 * Pixels per path unit on each axis.
 *
 * `@w` and `@h` stretch the path over the frame. Either may be zero or absent,
 * and the points need not agree: exporters write `w="194" h="0"` for a vertical
 * rule whose points still run down to y=56. Such an axis says nothing about its
 * own scale, so it takes the other one's. With neither, the points are in EMU.
 */
function pathScale(path: Element, w: number, h: number): Point {
	const pathW = numAttr(path, "w") ?? 0;
	const pathH = numAttr(path, "h") ?? 0;
	const x = pathW > 0 ? w / pathW : null;
	const y = pathH > 0 ? h / pathH : null;
	return { x: x ?? (y || 1 / EMU_PER_PX), y: y ?? (x || 1 / EMU_PER_PX) };
}

function pathData(path: Element, w: number, h: number): string | null {
	const scale = pathScale(path, w, h);
	const out: string[] = [];
	const put = (p: Point): string => `${round(p.x * scale.x)} ${round(p.y * scale.y)}`;

	let start: Point | null = null;
	let current: Point | null = null;
	for (let n = path.firstElementChild; n; n = n.nextElementSibling) {
		if (n.localName === "moveTo") {
			const pts = points(n, 1);
			if (!pts) return null;
			start = current = pts[0];
			out.push(`M${put(pts[0])}`);
			continue;
		}
		// Everything else continues from a point, so there has to be one.
		if (!current) return null;
		switch (n.localName) {
			case "lnTo":
			case "quadBezTo":
			case "cubicBezTo": {
				const [letter, count] = SEGMENTS[n.localName];
				const pts = points(n, count);
				if (!pts) return null;
				current = pts[count - 1];
				out.push(`${letter}${pts.map(put).join(" ")}`);
				break;
			}
			case "arcTo": {
				const arc = arcPoints(n, current);
				if (!arc) return null;
				const radii = `${round(arc.rx * scale.x)} ${round(arc.ry * scale.y)}`;
				for (const p of arc.points) out.push(`A${radii} 0 0 ${arc.sweep} ${put(p)}`);
				current = arc.points[arc.points.length - 1];
				break;
			}
			case "close":
				current = start;
				out.push("Z");
				break;
		}
	}
	return out.join("");
}

const SEGMENTS = {
	lnTo: ["L", 1],
	quadBezTo: ["Q", 2],
	cubicBezTo: ["C", 3],
} as const;

/** The command's points, or null unless there are `count` of them, all plain numbers. */
function points(command: Element, count: number): Point[] | null {
	const out: Point[] = [];
	for (const pt of children(command, "pt")) {
		const x = numAttr(pt, "x");
		const y = numAttr(pt, "y");
		if (x === null || y === null) return null;
		out.push({ x, y });
	}
	return out.length === count ? out : null;
}

/**
 * An a:arcTo, which gives radii and angles where SVG wants end points.
 *
 * It is split in two, because SVG draws nothing for an arc that ends where it
 * began, and that is how a full ellipse is written.
 */
function arcPoints(
	command: Element,
	from: Point,
): { rx: number; ry: number; sweep: 0 | 1; points: [Point, Point] } | null {
	const rx = numAttr(command, "wR");
	const ry = numAttr(command, "hR");
	const startAngle = numAttr(command, "stAng");
	const swing = numAttr(command, "swAng");
	if (rx === null || ry === null || startAngle === null || swing === null) return null;

	const first = (startAngle / 60000) * (Math.PI / 180);
	const turn = Math.max(-360, Math.min(360, swing / 60000)) * (Math.PI / 180);
	const t0 = ellipseParameter(first, rx, ry);
	const t1 = ellipseParameter(first + turn, rx, ry);
	const at = (t: number): Point => ({
		x: from.x + rx * (Math.cos(t) - Math.cos(t0)),
		y: from.y + ry * (Math.sin(t) - Math.sin(t0)),
	});
	return { rx, ry, sweep: turn >= 0 ? 1 : 0, points: [at((t0 + t1) / 2), at(t1)] };
}

/**
 * OOXML measures an arc's angles as seen from the centre; the ellipse equation
 * wants its own parameter, which differs unless the radii are equal.
 */
function ellipseParameter(angle: number, rx: number, ry: number): number {
	const t = Math.atan2(rx * Math.sin(angle), ry * Math.cos(angle));
	return t + 2 * Math.PI * Math.round((angle - t) / (2 * Math.PI));
}

function round(n: number): number {
	return Math.round(n * 1000) / 1000;
}
