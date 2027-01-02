/**
 * Custom geometry: the outline is drawn, not the box around it.
 *
 * Exporters write hairline rules as an a:custGeom whose frame is a whole table
 * cell and whose path is a one-unit sliver along its edge. Filling the frame
 * instead buried the text underneath (issue #51, 92 of them in one deck).
 */
import { strict as assert } from "node:assert";
import { describe, it } from "node:test";
import { installDom } from "../../scripts/dom-shim";

installDom();

import { parseCustomPaths } from "../../src/pptx/customPath";
import { rebuildDeck } from "../../src/pptx/parse";
import { renderSlide } from "../../src/render/renderSlide";
import { A_NS, miniDeck } from "./miniDeck";

const pt = (x: number | string, y: number | string): string => `<a:pt x="${x}" y="${y}"/>`;
const move = (x: number | string, y: number | string): string => `<a:moveTo>${pt(x, y)}</a:moveTo>`;
const line = (x: number, y: number): string => `<a:lnTo>${pt(x, y)}</a:lnTo>`;
const box = (x0: number, y0: number, x1: number, y1: number): string =>
	`${move(x0, y0)}${line(x1, y0)}${line(x1, y1)}${line(x0, y1)}<a:close/>`;

const custGeom = (paths: string): string => `<a:custGeom><a:pathLst>${paths}</a:pathLst></a:custGeom>`;

function parse(paths: string, w: number, h: number) {
	const spPr = new DOMParser().parseFromString(
		`<a:spPr xmlns:a="${A_NS}">${custGeom(paths)}</a:spPr>`,
		"application/xml",
	).documentElement;
	return parseCustomPaths(spPr, w, h);
}

const data = (paths: string, w: number, h: number): string[] | undefined =>
	parse(paths, w, h)?.map((p) => p.d);

describe("parseCustomPaths", () => {
	it("stretches the path over the frame", () => {
		assert.deepEqual(data(`<a:path w="100" h="10">${box(0, 9, 100, 10)}</a:path>`, 200, 50), [
			"M0 45L200 45L200 50L0 50Z",
		]);
	});

	it("keeps the height of a vertical rule that declares h=0", () => {
		assert.deepEqual(data(`<a:path w="194" h="0">${box(193, 0, 194, 56)}</a:path>`, 194, 56), [
			"M193 0L194 0L194 56L193 56Z",
		]);
	});

	it("does the same for a horizontal rule that declares w=0", () => {
		assert.deepEqual(data(`<a:path w="0" h="36">${box(0, 35, 354, 36)}</a:path>`, 708, 72), [
			"M0 70L708 70L708 72L0 72Z",
		]);
	});

	it("reads points as EMU when the path declares no size", () => {
		assert.deepEqual(data(`<a:path>${move(0, 0)}${line(952500, 95250)}</a:path>`, 100, 10), [
			"M0 0L100 10",
		]);
	});

	it("keeps every number finite in a frame with no width", () => {
		assert.deepEqual(data(`<a:path w="0" h="10">${move(0, 0)}${line(0, 10)}</a:path>`, 0, 50), [
			"M0 0L0 50",
		]);
		assert.deepEqual(data(`<a:path w="10" h="0">${move(0, 0)}${line(10, 0)}</a:path>`, 0, 0), [
			"M0 0L0 0",
		]);
	});

	it("carries curves over", () => {
		const d = `${move(0, 0)}<a:cubicBezTo>${pt(1, 0)}${pt(2, 1)}${pt(2, 2)}</a:cubicBezTo><a:quadBezTo>${pt(1, 2)}${pt(0, 0)}</a:quadBezTo>`;
		assert.deepEqual(data(`<a:path w="2" h="2">${d}</a:path>`, 20, 20), [
			"M0 0C10 0 20 10 20 20Q10 20 0 0",
		]);
	});

	it("draws a full turn as two arcs, since SVG drops one that ends where it began", () => {
		const d = `${move(0, 5)}<a:arcTo wR="10" hR="5" stAng="10800000" swAng="21600000"/><a:close/>`;
		assert.deepEqual(data(`<a:path w="20" h="10">${d}</a:path>`, 40, 20), [
			"M0 10A20 10 0 0 1 40 10A20 10 0 0 1 0 10Z",
		]);
	});

	it("turns an arc the other way for a negative swing", () => {
		const d = `${move(10, 0)}<a:arcTo wR="10" hR="10" stAng="0" swAng="-5400000"/>`;
		const [out] = data(`<a:path w="10" h="10">${d}</a:path>`, 10, 10) ?? [];
		assert.match(out, /^M10 0A10 10 0 0 0 7\.071 -7\.071A10 10 0 0 0 0 -10$/);
	});

	it("measures an ellipse's angles from its centre", () => {
		// 45° as seen from the centre of a 20×10 ellipse is the point where x = y.
		const d = `${move(20, 0)}<a:arcTo wR="20" hR="10" stAng="0" swAng="2700000"/>`;
		const [out] = data(`<a:path w="1" h="1">${d}</a:path>`, 1, 1) ?? [];
		assert.match(out, / 8\.944 8\.944$/);
	});

	it("notes which paths are filled and which are stroked", () => {
		const paths = parse(
			`<a:path w="1" h="1" fill="none">${move(0, 0)}</a:path><a:path w="1" h="1" stroke="0">${move(0, 0)}</a:path>`,
			1,
			1,
		);
		assert.deepEqual(
			paths?.map((p) => [p.filled, p.stroked]),
			[
				[false, true],
				[true, false],
			],
		);
	});

	it("gives up on what it cannot read rather than drawing half of it", () => {
		assert.equal(parseCustomPaths(null, 10, 10), null);
		assert.equal(parse("", 10, 10), null);
		assert.equal(parse(`<a:path w="1" h="1">${move("x1", 0)}</a:path>`, 10, 10), null);
		assert.equal(parse(`<a:path w="1" h="1">${line(1, 1)}</a:path>`, 10, 10), null);
	});
});

describe("rendering a custom geometry", () => {
	const SOLID = '<a:solidFill><a:srgbClr val="D6E4CE"/></a:solidFill>';
	const LINE = '<a:ln w="9525"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>';

	function render(paths: string, style: string): HTMLElement {
		const shapes =
			'<p:sp><p:nvSpPr><p:cNvPr id="5" name="Freeform"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
			'<p:spPr><a:xfrm><a:off x="333375" y="866775"/><a:ext cx="1847850" cy="533400"/></a:xfrm>' +
			`${custGeom(paths)}${style}</p:spPr>` +
			"<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Hi</a:t></a:r></a:p></p:txBody></p:sp>";
		const deck = rebuildDeck(miniDeck([{ shapes }]), "Deck");
		const el = renderSlide(deck, deck.slides[0]).querySelector<HTMLElement>(".pptx-shape");
		assert.ok(el);
		return el;
	}

	it("fills the sliver and leaves the frame and its text unpainted and unclipped", () => {
		const el = render(`<a:path w="194" h="0">${box(193, 0, 194, 56)}</a:path>`, SOLID);
		assert.equal(el.style.background, "");
		assert.equal(el.style.clipPath, "");
		assert.equal(el.style.width, "194px");

		const layers = el.querySelectorAll<HTMLElement>(".pptx-fill");
		assert.equal(layers.length, 1);
		assert.ok(layers[0].style.background);
		assert.equal(layers[0].querySelector(".pptx-text"), null);
		assert.equal(el.lastElementChild?.className, "pptx-text");
	});

	it("strokes the outline instead of putting a border round the frame", () => {
		const el = render(
			`<a:path w="194" h="56" fill="none">${move(0, 0)}${line(194, 56)}</a:path>`,
			SOLID + LINE,
		);
		assert.equal(el.style.border, "");
		assert.equal(el.querySelectorAll(".pptx-fill").length, 0);
		assert.equal(el.querySelector("svg path")?.getAttribute("d"), "M0 0L194 56");
	});

	it("still fills the frame when the outline cannot be read", () => {
		const el = render(`<a:path w="1" h="1">${move("x1", 0)}</a:path>`, SOLID);
		assert.ok(el.style.background);
	});
});
