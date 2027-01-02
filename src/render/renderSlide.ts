import { geometryCss } from "../pptx/geometry";
import { safeHref } from "./links";
import { renderChart } from "./renderChart";
import { t } from "../i18n";
import type { CustomPath } from "../pptx/customPath";
import type {
	ChartShape,
	Deck,
	Fill,
	Frame,
	GroupShape,
	ImageShape,
	LineShape,
	Paragraph,
	Run,
	Shape,
	Slide,
	Stroke,
	TableShape,
	TextBody,
	TextShape,
} from "../pptx/types";

/** Fallbacks appended to every font stack so CJK and symbol runs still resolve. */
const FONT_FALLBACK =
	'"Helvetica Neue", Helvetica, Arial, "Hiragino Sans", "Hiragino Kaku Gothic ProN", "Yu Gothic", Meiryo, "Segoe UI", sans-serif';

/**
 * Rendered element -> model object. The edit layer needs to get from a DOM node
 * the user clicked back to the XML it came from; a WeakMap keeps that link
 * without putting non-serialisable junk on the elements themselves (which would
 * also leak into PNG export).
 */
export const textBodyRegistry = new WeakMap<HTMLElement, TextBody>();
export const paragraphRegistry = new WeakMap<HTMLElement, Paragraph>();
export const runRegistry = new WeakMap<HTMLElement, Run>();
/** Top-level, slide-owned shapes only — the ones that may be moved and resized. */
export const shapeRegistry = new WeakMap<HTMLElement, Shape>();

export interface RenderOptions {
	/** Draw a subtle border around the slide. */
	border?: boolean;
	/**
	 * Draw hyperlinks as links. Off during a slide show, where a click on the
	 * slide means "next" and must not also follow a link in the text.
	 */
	links?: boolean;
}

/**
 * The part whose text may be edited during the current render. Text inherited
 * from a layout or master is shown but not editable: changing it would silently
 * rewrite every slide built on that template.
 *
 * Rendering is synchronous and single-threaded, so a module-scoped value here is
 * safe and keeps an extra parameter out of every render function.
 */
let editablePart: string | null = null;

/** Whether the current render draws hyperlinks as links; set per render, like `editablePart`. */
let linksEnabled = true;

/**
 * Render one slide at its native pixel size. Callers scale the result with a CSS
 * transform, which keeps text crisp and makes zooming free.
 */
export function renderSlide(deck: Deck, slide: Slide, options: RenderOptions = {}): HTMLElement {
	const root = createDiv();
	root.addClass("pptx-slide");
	root.dataset.slideIndex = String(slide.index);
	root.setCssStyles({
		position: "relative",
		width: `${deck.width}px`,
		height: `${deck.height}px`,
		overflow: "hidden",
		boxSizing: "border-box",
		transformOrigin: "top left",
	});
	if (options.border) root.setCssStyles({ border: "1px solid rgba(0,0,0,0.12)" });
	applyFill(root, slide.background ?? { kind: "solid", color: "#ffffff" });

	editablePart = slide.partPath;
	linksEnabled = options.links ?? true;
	try {
		for (const shape of slide.shapes) {
			const el = renderShape(shape);
			if (!el) continue;
			// Layout and master artwork is drawn but not selectable: dragging it
			// would move the same logo on every slide using that template.
			if (shape.source && shape.sourcePart === slide.partPath) {
				el.dataset.selectable = "1";
				el.dataset.shapeId = shape.id;
				shapeRegistry.set(el, shape);
			}
			root.appendChild(el);
		}
	} finally {
		editablePart = null;
		linksEnabled = true;
	}
	return root;
}

function renderShape(shape: Shape): HTMLElement | null {
	if (shape.hidden) return null;
	switch (shape.kind) {
		case "shape":
			return renderTextShape(shape);
		case "image":
			return renderImage(shape);
		case "table":
			return renderTable(shape);
		case "chart":
			return renderChartShape(shape);
		case "group":
			return renderGroup(shape);
		case "line":
			return renderLine(shape);
	}
}

/** Position an element at a frame, applying rotation and flips. */
function positioned(frame: Frame, className: string): HTMLElement {
	const el = createDiv();
	el.addClass(className);
	el.setCssStyles({
		position: "absolute",
		left: `${frame.x}px`,
		top: `${frame.y}px`,
		width: `${frame.w}px`,
		height: `${frame.h}px`,
		boxSizing: "border-box",
	});
	const transforms: string[] = [];
	if (frame.rot) transforms.push(`rotate(${frame.rot}deg)`);
	if (frame.flipH) transforms.push("scaleX(-1)");
	if (frame.flipV) transforms.push("scaleY(-1)");
	if (transforms.length) {
		el.setCssStyles({ transform: transforms.join(" "), transformOrigin: "center center" });
	}
	return el;
}

function applyFill(el: HTMLElement, fill: Fill | null): void {
	if (!fill) return;
	switch (fill.kind) {
		case "solid":
			el.setCssStyles({ background: fill.color });
			break;
		case "gradient":
			el.setCssStyles({ background: fill.css });
			break;
		case "image":
			if (fill.url) {
				if (fill.mediaPath) el.dataset.mediaPath = fill.mediaPath;
				el.setCssStyles({
					backgroundImage: `url("${fill.url}")`,
					backgroundSize: "cover",
					backgroundPosition: "center",
				});
				if (fill.opacity < 1) el.setCssStyles({ opacity: String(fill.opacity) });
			}
			break;
		case "none":
			el.setCssStyles({ background: "transparent" });
			break;
	}
}

function applyStroke(el: HTMLElement, stroke: Stroke | null, clipped: boolean): void {
	if (!stroke) return;
	if (clipped) {
		// A CSS border would be clipped away with the corners, so approximate the
		// outline with a drop-shadow that follows the clip path.
		el.setCssStyles({ filter: `drop-shadow(0 0 ${stroke.width}px ${stroke.color})` });
		return;
	}
	el.setCssStyles({ border: `${stroke.width}px ${stroke.style} ${stroke.color}` });
}

// --------------------------------------------------------------- shapes

function renderTextShape(shape: TextShape): HTMLElement {
	const el = positioned(shape.frame, "pptx-shape");
	if (shape.placeholder) el.dataset.placeholder = shape.placeholder;

	if (shape.paths) {
		renderCustomPaths(el, shape, shape.paths);
	} else {
		const geo = geometryCss(shape.geom, shape.frame.w, shape.frame.h, shape.corner);
		if (geo.borderRadius) el.setCssStyles({ borderRadius: geo.borderRadius });
		if (geo.clipPath) el.setCssStyles({ clipPath: geo.clipPath });
		applyFill(el, shape.fill);
		applyStroke(el, shape.stroke, geo.clipped);
	}

	if (shape.text) el.appendChild(renderTextBody(shape.text));
	return el;
}

/**
 * Paint a custom outline behind the shape's text.
 *
 * The fill goes on layers of its own rather than on the shape's element: a clip
 * path there would cut the text as well. Each a:path gets its own layer because
 * they are painted one over another; even-odd across all of them would punch
 * holes where they overlap.
 */
function renderCustomPaths(el: HTMLElement, shape: TextShape, paths: CustomPath[]): void {
	if (shape.fill && shape.fill.kind !== "none") {
		for (const path of paths) {
			if (!path.filled) continue;
			const layer = createDiv();
			layer.addClass("pptx-fill");
			layer.setCssStyles({
				position: "absolute",
				inset: "0",
				clipPath: `path(evenodd, "${path.d}")`,
			});
			applyFill(layer, shape.fill);
			el.appendChild(layer);
		}
	}

	const outline = paths.filter((path) => path.stroked);
	if (!shape.stroke || outline.length === 0) return;
	// Sized in pixels with no viewBox, so a shape with no width or height of its
	// own, a straight rule, still draws.
	const svg = createSvg("svg");
	svg.setAttribute("width", String(Math.max(shape.frame.w, 1)));
	svg.setAttribute("height", String(Math.max(shape.frame.h, 1)));
	svg.setCssStyles({ position: "absolute", left: "0", top: "0", overflow: "visible" });
	for (const { d } of outline) {
		const path = createSvg("path");
		path.setAttribute("d", d);
		path.setAttribute("fill", "none");
		strokeSvg(path, shape.stroke);
		svg.appendChild(path);
	}
	el.appendChild(svg);
}

function renderTextBody(body: TextBody): HTMLElement {
	const box = createDiv();
	box.addClass("pptx-text");
	textBodyRegistry.set(box, body);
	if (body.source && body.sourcePart === editablePart) box.dataset.editable = "1";
	box.setCssStyles({
		position: "absolute",
		inset: "0",
		display: "flex",
		flexDirection: "column",
		justifyContent:
			body.anchor === "middle" ? "center" : body.anchor === "bottom" ? "flex-end" : "flex-start",
		paddingLeft: `${body.insets[0]}px`,
		paddingTop: `${body.insets[1]}px`,
		paddingRight: `${body.insets[2]}px`,
		paddingBottom: `${body.insets[3]}px`,
		boxSizing: "border-box",
		// Text that runs past its shape stays in view, which is also what lets
		// it be seen while it is being typed.
		overflow: "visible",
		whiteSpace: body.wrap ? "pre-wrap" : "pre",
		wordBreak: "break-word",
	});

	if (body.vertical === "vert") {
		box.setCssStyles({ writingMode: "vertical-rl" });
	} else if (body.vertical === "vert270") {
		box.setCssStyles({ writingMode: "vertical-rl", transform: "rotate(180deg)" });
	}

	// A shape that carries an empty a:txBody — the decoration a deck is full of,
	// a rule four pixels tall — still gets a run, with whatever size the style
	// chain hands down, and a line box that tall with it. Nothing is drawn, but
	// the height pushes the shape's contents around. Collapse the line for those,
	// and leave the paragraph in place so the shape stays somewhere to type.
	const blank = body.paragraphs.every((para) => para.runs.every((run) => run.text === ""));

	for (const para of body.paragraphs) {
		box.appendChild(renderParagraph(para, body, blank));
	}
	return box;
}

function renderParagraph(para: Paragraph, body: TextBody, blank = false): HTMLElement {
	const scale = body.fontScale;
	const el = createDiv();
	el.addClass("pptx-para");
	el.setCssStyles({
		textAlign: para.align,
		marginTop: `${para.spaceBefore * scale}px`,
		marginBottom: `${para.spaceAfter * scale}px`,
		paddingLeft: `${Math.max(0, para.marginLeft)}px`,
	});

	const spacing = para.lineSpacing;
	if (blank) {
		// Nothing to show, so take up nothing. The margins go too: they are
		// spacing between paragraphs that are not there.
		el.setCssStyles({ lineHeight: "0", marginTop: "0", marginBottom: "0" });
	} else if (spacing !== null) {
		el.setCssStyles({
			lineHeight:
				spacing < 0
					? `${-spacing * scale}px`
					: String(Math.max(0.5, spacing - body.lineSpaceReduction)),
		});
	} else {
		el.setCssStyles({ lineHeight: String(Math.max(0.5, 1.2 - body.lineSpaceReduction)) });
	}

	paragraphRegistry.set(el, para);

	const runsEl = createDiv();
	runsEl.addClass("pptx-runs");
	para.runs.forEach((run, i) => {
		runsEl.appendChild(renderRun(run, scale, i));
	});

	if (!para.bullet) {
		el.appendChild(runsEl);
		return el;
	}

	// Hanging indent: the bullet occupies the negative indent to the left of the text.
	const row = createDiv();
	row.setCssStyles({
		display: "flex",
		alignItems: "baseline",
		gap: "0",
	});
	const marker = createSpan();
	marker.addClass("pptx-bullet");
	// The glyph is generated from the list style, not typed, so keep it out of
	// the editable flow: the caret should never land inside a bullet.
	marker.contentEditable = "false";
	marker.setCssStyles({ userSelect: "none" });
	const firstSize = (para.runs[0]?.size ?? 18) * scale;
	marker.setCssStyles({
		flex: "0 0 auto",
		minWidth: `${Math.max(Math.abs(para.indent), firstSize * 0.9)}px`,
		color: para.bullet.color ?? para.runs[0]?.color ?? "inherit",
		fontSize: `${firstSize * para.bullet.scale}px`,
	});
	if (para.bullet.font) marker.setCssStyles({ fontFamily: `"${para.bullet.font}", ${FONT_FALLBACK}` });
	marker.setText(para.bullet.text);
	runsEl.setCssStyles({ flex: "1 1 auto", minWidth: "0" });
	row.appendChild(marker);
	row.appendChild(runsEl);
	el.appendChild(row);
	return el;
}

function renderRun(run: Run, scale: number, index: number): HTMLElement {
	const href = linksEnabled ? safeHref(run.link) : null;
	const el = createEl(href ? "a" : "span");
	el.dataset.run = String(index);
	runRegistry.set(el, run);
	if (href && el.instanceOf(HTMLAnchorElement)) {
		el.href = href;
		el.target = "_blank";
		el.rel = "noopener";
	}
	el.setCssStyles({
		fontSize: `${run.size * scale}px`,
		fontWeight: run.bold ? "700" : "400",
		fontStyle: run.italic ? "italic" : "normal",
		color: run.color,
		fontFamily: `"${run.font}", ${FONT_FALLBACK}`,
	});
	const decorations: string[] = [];
	if (run.underline) decorations.push("underline");
	if (run.strike) decorations.push("line-through");
	el.setCssStyles({ textDecoration: decorations.length ? decorations.join(" ") : "none" });
	if (run.spacing) el.setCssStyles({ letterSpacing: `${run.spacing * scale}px` });
	if (run.highlight) el.setCssStyles({ background: run.highlight });
	if (run.baseline > 0) el.setCssStyles({ verticalAlign: "super" });
	if (run.baseline < 0) el.setCssStyles({ verticalAlign: "sub" });
	if (run.baseline !== 0) el.setCssStyles({ fontSize: `${run.size * scale * 0.65}px` });
	el.textContent = run.text;
	return el;
}

function renderImage(shape: ImageShape): HTMLElement {
	const el = positioned(shape.frame, "pptx-image");
	el.setCssStyles({ overflow: "hidden" });
	const geo = geometryCss(shape.geom, shape.frame.w, shape.frame.h, shape.corner);
	if (geo.borderRadius) el.setCssStyles({ borderRadius: geo.borderRadius });
	if (geo.clipPath) el.setCssStyles({ clipPath: geo.clipPath });
	applyStroke(el, shape.stroke, geo.clipped);

	if (!shape.url) {
		// EMF/WMF and friends: show a labelled placeholder rather than a blank hole.
		el.setCssStyles({
			display: "flex",
			alignItems: "center",
			justifyContent: "center",
			background: "rgba(0,0,0,0.04)",
			border: "1px dashed rgba(0,0,0,0.25)",
			color: "rgba(0,0,0,0.55)",
			fontSize: "12px",
			padding: "4px",
			textAlign: "center",
		});
		el.setText(shape.label || t("render.unsupportedImage"));
		return el;
	}

	const img = createEl("img");
	img.src = shape.url;
	img.alt = shape.label;
	if (shape.mediaPath) img.dataset.mediaPath = shape.mediaPath;
	img.draggable = false;
	if (shape.crop) {
		const { l, t, r, b } = shape.crop;
		const wFactor = 1 - l - r;
		const hFactor = 1 - t - b;
		img.setCssStyles({
			position: "absolute",
			width: `${100 / Math.max(wFactor, 0.001)}%`,
			height: `${100 / Math.max(hFactor, 0.001)}%`,
			left: `${(-l / Math.max(wFactor, 0.001)) * 100}%`,
			top: `${(-t / Math.max(hFactor, 0.001)) * 100}%`,
			objectFit: "fill",
		});
	} else {
		img.setCssStyles({ width: "100%", height: "100%", objectFit: "fill" });
	}
	el.appendChild(img);
	return el;
}

function renderTable(shape: TableShape): HTMLElement {
	const el = positioned(shape.frame, "pptx-table");
	const table = createEl("table");
	table.setCssStyles({
		width: "100%",
		height: "100%",
		borderCollapse: "collapse",
		tableLayout: "fixed",
	});

	const colgroup = createEl("colgroup");
	for (const w of shape.table.columns) {
		const col = createEl("col");
		col.setCssStyles({ width: `${w}px` });
		colgroup.appendChild(col);
	}
	table.appendChild(colgroup);

	const tbody = createEl("tbody");
	shape.table.rows.forEach((row, rowIndex) => {
		const tr = createEl("tr");
		if (row.height) tr.setCssStyles({ height: `${row.height}px` });
		row.cells.forEach((cell, colIndex) => {
			if (cell.merged) return;
			const td = createEl("td");
			// Grid coordinates, so a click can be turned back into a cell.
			td.dataset.cellRow = String(rowIndex);
			td.dataset.cellCol = String(colIndex);
			if (cell.colSpan > 1) td.colSpan = cell.colSpan;
			if (cell.rowSpan > 1) td.rowSpan = cell.rowSpan;
			td.setCssStyles({
				verticalAlign:
					cell.anchor === "middle" ? "middle" : cell.anchor === "bottom" ? "bottom" : "top",
				padding: `${cell.margins[1]}px ${cell.margins[2]}px ${cell.margins[3]}px ${cell.margins[0]}px`,
				overflow: "hidden",
			});
			applyFill(td, cell.fill);
			for (const [side, stroke] of [
				["Left", cell.borders.left],
				["Top", cell.borders.top],
				["Right", cell.borders.right],
				["Bottom", cell.borders.bottom],
			] as const) {
				if (stroke) {
					td.setCssStyles({
						[`border${side}`]: `${stroke.width}px ${stroke.style} ${stroke.color}`,
					});
				}
			}
			if (cell.text) {
				const body = renderTextBody(cell.text);
				// Inside a table cell the text flows normally rather than filling a box.
				body.setCssStyles({ position: "static", inset: "auto", padding: "0" });
				td.appendChild(body);
			}
			tr.appendChild(td);
		});
		tbody.appendChild(tr);
	});
	table.appendChild(tbody);
	el.appendChild(table);
	return el;
}

function renderChartShape(shape: ChartShape): HTMLElement {
	const el = positioned(shape.frame, "pptx-chart");
	el.setCssStyles({ overflow: "hidden" });
	el.appendChild(renderChart(shape));
	return el;
}

function renderGroup(shape: GroupShape): HTMLElement {
	const el = positioned(shape.frame, "pptx-group");
	const inner = createDiv();
	const sx = shape.childOffset.w > 0 ? shape.frame.w / shape.childOffset.w : 1;
	const sy = shape.childOffset.h > 0 ? shape.frame.h / shape.childOffset.h : 1;
	inner.setCssStyles({
		position: "absolute",
		left: "0",
		top: "0",
		width: `${shape.childOffset.w || shape.frame.w}px`,
		height: `${shape.childOffset.h || shape.frame.h}px`,
		transformOrigin: "top left",
		transform: `scale(${sx}, ${sy}) translate(${-shape.childOffset.x}px, ${-shape.childOffset.y}px)`,
	});
	for (const kid of shape.children) {
		const kidEl = renderShape(kid);
		if (kidEl) inner.appendChild(kidEl);
	}
	el.appendChild(inner);
	return el;
}

/** Stroke an SVG element with a line's colour, width and dash pattern. */
function strokeSvg(el: SVGElement, stroke: Stroke): void {
	el.setAttribute("stroke", stroke.color);
	el.setAttribute("stroke-width", String(stroke.width));
	if (stroke.style === "dashed") {
		el.setAttribute("stroke-dasharray", `${stroke.width * 4} ${stroke.width * 3}`);
	} else if (stroke.style === "dotted") {
		el.setAttribute("stroke-linecap", "round");
		el.setAttribute("stroke-dasharray", `0 ${stroke.width * 2}`);
	}
}

function renderLine(shape: LineShape): HTMLElement {
	const el = positioned(shape.frame, "pptx-line");
	if (!shape.stroke) return el;
	const w = Math.max(shape.frame.w, 1);
	const h = Math.max(shape.frame.h, 1);
	const svg = createSvg("svg");
	svg.setAttribute("width", "100%");
	svg.setAttribute("height", "100%");
	svg.setAttribute("viewBox", `0 0 ${w} ${h}`);
	svg.setAttribute("preserveAspectRatio", "none");
	svg.setCssStyles({ overflow: "visible" });

	const line = createSvg("line");
	line.setAttribute("x1", "0");
	line.setAttribute("y1", "0");
	line.setAttribute("x2", String(w));
	line.setAttribute("y2", String(h));
	strokeSvg(line, shape.stroke);
	svg.appendChild(line);
	el.appendChild(svg);
	return el;
}
