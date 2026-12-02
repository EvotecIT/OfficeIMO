import { NotSupportedError, OfficeIMOError } from "../../core/errors.js";
import { checkAbort } from "../../core/iteration.js";
import { pdfNumber } from "../../pdf/objects.js";
import type { PdfDrawing, PdfDrawingClip, PdfDrawingElement, PdfDrawingFont, PdfDrawingImage, PdfDrawingPath, PdfDrawingText } from "../../pdf/drawing-types.js";
import { capturePdfLimits, pdfDrawingLimits, pdfDrawingMaxDepth } from "../../pdf/settings.js";
import { svgDataImage } from "./svg-image.js";
import type { SvgDataImage } from "./svg-image.js";
import { parseSvgMarkup } from "./svg-markup.js";
import type { SvgNode } from "./svg-markup.js";
import { apply, determinant, ellipse, identity, multiply, numbers, parsePathData, parseTransform, polyline, rectangle, scaleOf, transformCommands } from "./svg-geometry.js";
import type { Matrix, UserCommand } from "./svg-geometry.js";
import { alpha, flatten, length, parseColor, parseStyle } from "./svg-paint.js";
import type { Rgba } from "./svg-paint.js";
import type { ChartForgeXDiagnostic, ChartForgeXSvgOptions } from "./types.js";
import { winAnsiText } from "./winansi.js";

const inherited = new Set(["fill", "fill-opacity", "fill-rule", "stroke", "stroke-opacity", "stroke-width", "stroke-linecap", "stroke-linejoin", "stroke-miterlimit", "paint-order",
  "stroke-dasharray", "stroke-dashoffset", "font-size", "font-weight", "font-style", "text-anchor", "dominant-baseline", "alignment-baseline",
  "font-family", "font-stretch", "font-variant", "letter-spacing", "word-spacing", "direction", "writing-mode",
  "color", "visibility", "white-space"]);
const own = ["opacity", "display", "clip-path", "mask", "filter", "marker-start", "marker-mid", "marker-end", "vector-effect", "overflow"] as const;
const skipped = new Set(["defs", "clipPath", "mask", "marker", "pattern", "linearGradient", "radialGradient", "symbol", "script", "title", "desc",
  "metadata", "filter", "stop", "font", "font-face"]);
const containers = new Set(["svg", "symbol", "g", "a", "use", "switch"]);
const shapes = new Set(["path", "rect", "circle", "ellipse", "line", "polyline", "polygon"]);
const initial: ReadonlyMap<string, string> = new Map([["fill", "black"], ["stroke", "none"], ["stroke-width", "1"], ["font-size", "16"], ["color", "black"]]);

interface Context {
  readonly matrix: Matrix;
  readonly imageTransformValid: boolean;
  readonly userWidth: number;
  readonly userHeight: number;
  readonly viewportOriginZero: boolean;
  readonly clipDepth: number;
  readonly overflowVisible: boolean;
  readonly xmlSpace?: string;
  readonly style: ReadonlyMap<string, string>;
  readonly fontSize: number;
  readonly opacity: number;
  readonly localOpacity: number;
}
type ViewportSize = { readonly width: number | undefined; readonly height: number | undefined };
const nonUniform = (m: Matrix): boolean => {
  const tolerance = 1e-6, xScale = Math.hypot(m[0], m[1]), yScale = Math.hypot(m[2], m[3]);
  return Math.abs(xScale - yScale) > tolerance * Math.max(xScale, yScale) ||
    Math.abs(m[0] * m[2] + m[1] * m[3]) > tolerance * xScale * yScale;
};

/** Convert a resolved chart SVG into the PDF writer's portable drawing. Lengths become points (96 px = 72 pt). */
export function svgToPdfDrawing(svg: string, options: ChartForgeXSvgOptions, version: 1, signal?: AbortSignal): PdfDrawing<1>;
export function svgToPdfDrawing(svg: string, options: ChartForgeXSvgOptions, version: 2, signal?: AbortSignal): PdfDrawing<2>;
export function svgToPdfDrawing(svg: string, options: ChartForgeXSvgOptions, version: 1 | 2, signal?: AbortSignal): PdfDrawing<1> | PdfDrawing<2> {
  const limits = options.limits === undefined ? undefined : capturePdfLimits(options.limits);
  const maxElements = limits?.maxDrawingElements ?? pdfDrawingLimits.maxDrawingElements;
  const maxCommands = limits?.maxVectorCommands ?? pdfDrawingLimits.maxVectorCommands;
  const maxWork = Math.max(4096, 16 * Math.max(maxElements, maxCommands));
  let elementCount = 0, commandCount = 0, work = 0;
  const charge = (amount = 1): void => {
    checkAbort(signal);
    work += amount;
    if (work > maxWork) throw new OfficeIMOError("RESOURCE_LIMIT", "Chart SVG conversion work limit exceeded.");
  };
  const chargeText = (value: string | undefined): void => { if (value) charge(Math.ceil(value.length / 16)); };
  const addElement = (target: PdfDrawingElement<2>[], element: PdfDrawingElement<2>): void => {
    if (++elementCount > maxElements) throw new OfficeIMOError("RESOURCE_LIMIT", "maxDrawingElements exceeded.");
    target.push(element);
  };
  if (typeof svg === "string") charge(Math.ceil(svg.length / 16));
  const root = parseSvgMarkup(svg), ids = new Map<string, SvgNode>(), reported = new Set<string>();
  const fonts = new Set<PdfDrawingFont>(options.fonts ?? ["regular", "bold", "italic", "boldItalic"]), winAnsi = options.winAnsi !== false;
  const index = (node: SvgNode): void => {
    charge();
    const id = node.attributes.get("id");
    if (id !== undefined && !ids.has(id)) ids.set(id, node);
    for (const child of node.children) if (typeof child !== "string") index(child);
  };
  index(root);
  // Skippable effects are reported once per code; reject turns the first into an error.
  const diagnose = (code: string, element?: string): void => {
    if (options.unsupported === "reject") throw new NotSupportedError("Unsupported chart SVG feature: " + code + (element ? " (<" + element + ">)" : ""));
    if (reported.has(code)) return;
    reported.add(code);
    const diagnostic: ChartForgeXDiagnostic = element === undefined ? { code } : { code, element };
    options.onDiagnostic?.(diagnostic);
  };
  const attribute = (node: SvgNode, name: string): string | undefined => node.attributes.get(name);

  const viewport = (node: SvgNode, declared: ReadonlyMap<string, string>, fontSize: number, fallbackWidth: number, fallbackHeight: number,
    nested = false, size?: ViewportSize) => {
    const viewBox = attribute(node, "viewBox");
    chargeText(viewBox);
    const box = numbers(viewBox ?? ""), hasBox = box.length === 4 && box[2]! > 0 && box[3]! > 0;
    const referenceWidth = nested || !hasBox ? fallbackWidth : box[2]!, referenceHeight = nested || !hasBox ? fallbackHeight : box[3]!;
    const width = size?.width ?? geometryLength(node, declared, "width", fontSize, referenceWidth, true) ?? referenceWidth;
    const height = size?.height ?? geometryLength(node, declared, "height", fontSize, referenceHeight, true) ?? referenceHeight;
    if (!hasBox) return { width, height, userWidth: width, userHeight: height, originZero: true, matrix: identity };
    const aspect = (attribute(node, "preserveAspectRatio") ?? "xMidYMid meet").trim().split(/\s+/);
    let sx = width / box[2]!, sy = height / box[3]!, tx = 0, ty = 0;
    if (aspect[0] !== "none") {
      const scale = aspect[1] === "slice" ? Math.max(sx, sy) : Math.min(sx, sy), align = aspect[0] ?? "xMidYMid";
      tx = (width - box[2]! * scale) * (align.includes("xMid") ? .5 : align.includes("xMax") ? 1 : 0);
      ty = (height - box[3]! * scale) * (align.includes("YMid") ? .5 : align.includes("YMax") ? 1 : 0);
      sx = sy = scale;
    }
    const matrix: Matrix = [sx, 0, 0, sy, tx - box[0]! * sx, ty - box[1]! * sy];
    return { width, height, userWidth: box[2]!, userHeight: box[3]!, originZero: box[0] === 0 && box[1] === 0, matrix };
  };

  const rootStyle = declarations(root), defaultFontSize = 16;
  const rootFontSize = fontSizeOf(rootStyle.get("font-size") ?? attribute(root, "font-size"), defaultFontSize);
  const outer = viewport(root, rootStyle, rootFontSize, 0, 0);
  if (!(outer.width > 0 && outer.height > 0)) throw new TypeError("Chart SVG needs a positive width and height or viewBox.");
  // Points at 96 CSS px per inch, reduced further only when the drawing would exceed the PDF drawing bounds.
  const unit = Math.min(.75, 14400 / outer.width, 14400 / outer.height);
  const drawingWidth = Math.min(14400, outer.width * unit), drawingHeight = Math.min(14400, outer.height * unit);
  const elements: PdfDrawingElement<2>[] = [];

  function declarations(node: SvgNode): Map<string, string> {
    const inline = attribute(node, "style");
    chargeText(inline);
    return parseStyle(inline);
  }
  function geometryLength(node: SvgNode, declared: ReadonlyMap<string, string>, name: string, fontSize: number,
    reference: number, auto = false): number | undefined {
    const css = declared.get(name);
    if (css !== undefined) {
      if (auto && ["auto", "initial", "unset"].includes(css)) return undefined;
      if (!auto && (css === "initial" || css === "unset")) return 0;
      const resolved = length(css, fontSize, reference);
      if (resolved === undefined) diagnose("CSS_GEOMETRY_IGNORED", node.local);
      else if (Number.parseFloat(css) >= 0 || !["width", "height", "r", "rx", "ry"].includes(name)) return resolved;
      // Negative sizes are invalid CSS declarations. Presentation attributes still participate in the cascade.
    }
    return length(attribute(node, name), fontSize, reference);
  }
  function localTransform(node: SvgNode, declared: ReadonlyMap<string, string>, parent: Context, fontSize: number): Matrix | undefined {
    const read = (name: string): string | undefined => declared.get(name) ?? attribute(node, name);
    const value = read("transform");
    chargeText(value);
    const matrix = parseTransform(value);
    if (!matrix) { diagnose("TRANSFORM_UNSUPPORTED", node.local); return undefined; }
    if (matrix[0] === 1 && matrix[1] === 0 && matrix[2] === 0 && matrix[3] === 1) return matrix;
    const box = read("transform-box") ?? "view-box";
    if (parent.viewportOriginZero && ["view-box", "initial", "unset"].includes(box)) {
      const origin = read("transform-origin");
      if (origin === undefined) return matrix;
      chargeText(origin);
      const [first, second, third, extra] = origin.trim().split(/\s+/, 4);
      const x = length(first, fontSize, parent.userWidth), y = length(second, fontSize, parent.userHeight);
      if (x !== undefined && y !== undefined && (third === undefined || /^0(?:px)?$/.test(third)) && extra === undefined)
        return [matrix[0], matrix[1], matrix[2], matrix[3], matrix[4] + x - matrix[0] * x - matrix[2] * y,
          matrix[5] + y - matrix[1] * x - matrix[3] * y];
    }
    diagnose("TRANSFORM_ORIGIN_IGNORED", node.local);
    return undefined;
  }
  function cascadePresentation(node: SvgNode, parent: Context) {
    const declared = node === root ? rootStyle : declarations(node), values = new Map<string, string>();
    let style = parent.style, changed = false;
    const read = (name: string): string | undefined => declared.get(name) ?? attribute(node, name);
    for (const name of inherited) {
      const authored = read(name);
      if (authored === undefined || authored === "inherit" || authored === "unset") continue;
      const value = authored === "initial" ? initial.get(name) : authored;
      if (value === parent.style.get(name)) continue;
      if (!changed) { style = new Map(parent.style); changed = true; }
      if (value === undefined) (style as Map<string, string>).delete(name);
      else (style as Map<string, string>).set(name, value);
    }
    for (const name of own) { const value = read(name); if (value !== undefined) values.set(name, value); }
    if (values.get("display") === "none") return undefined;
    const fontSize = fontSizeOf(read("font-size"), parent.fontSize);
    const opacityValue = values.get("opacity");
    const localOpacity = version === 2 && opacityValue?.trim() === "inherit" ? parent.localOpacity : alpha(opacityValue) ?? 1;
    const xmlSpace = attribute(node, "xml:space");
    const context: Context = { ...parent, style, fontSize, localOpacity, opacity: parent.opacity * localOpacity,
      ...(xmlSpace === undefined ? {} : { xmlSpace }) };
    return { context, own: values, declared };
  }
  function cascade(node: SvgNode, parent: Context) {
    const presentation = cascadePresentation(node, parent);
    if (!presentation) return undefined;
    const { context, own: values, declared } = presentation;
    const transform = localTransform(node, declared, parent, context.fontSize);
    const overflow = values.get("overflow")?.trim();
    const clipOverflowByDefault = node.local === "image" || ((node.local === "svg" || node.local === "symbol") && node !== root);
    const overflowVisible = overflow === "inherit" ? parent.overflowVisible :
      overflow === undefined || overflow === "revert" ? !clipOverflowByDefault : /^(?:visible(?:\s+visible)?|initial|unset)$/.test(overflow);
    const { localOpacity } = context;
    const groupOpacity = version === 2 && containers.has(node.local) && localOpacity > 0 && localOpacity < 1;
    if (!groupOpacity && localOpacity < 1 && localOpacity > 0 && node.local !== "image") diagnose("OPACITY_FLATTENED", node.local);
    return { ...presentation, context: { ...context, matrix: multiply(parent.matrix, transform ?? identity),
      imageTransformValid: parent.imageTransformValid && transform !== undefined, overflowVisible }, groupOpacity };
  }
  function fontSizeOf(value: string | undefined, parent: number): number {
    if (value === undefined) return parent;
    if (value === "initial") return defaultFontSize;
    const keywords: Readonly<Record<string, number>> = { "xx-small": 9, "x-small": 10, small: 13, medium: 16, large: 18, "x-large": 24, "xx-large": 32 };
    const size = keywords[value.trim()] ?? length(value, parent, parent);
    return size !== undefined && size > 0 ? size : parent;
  }

  function paint(value: string | undefined, context: Context, opacityName: string, element: string): string | undefined {
    if (value === undefined || value === "none") return undefined;
    charge(Math.ceil(value.length / 16));
    let color: Rgba | undefined;
    const reference = /^url\(\s*["']?#([^"')]+)["']?\s*\)\s*(.*)$/.exec(value.trim());
    if (reference) {
      const target = ids.get(reference[1]!), fallback = reference[2]!.trim();
      if (target && (target.local === "linearGradient" || target.local === "radialGradient")) {
        color = gradientColor(target);
        diagnose("GRADIENT_FLATTENED", element);
      } else if (fallback && fallback !== "none") color = parseColor(fallback);
      else { diagnose("PAINT_UNSUPPORTED", element); return undefined; }
    } else if (value.trim().toLowerCase() === "currentcolor") {
      const current = context.style.get("color") ?? "black";
      chargeText(current);
      color = parseColor(current);
    } else color = parseColor(value);
    if (!color) { diagnose("COLOR_UNSUPPORTED", element); return undefined; }
    const effective = (alpha(context.style.get(opacityName)) ?? 1) * context.opacity;
    if (color.a * effective < 1 && color.a * effective >= .002) diagnose("OPACITY_FLATTENED", element);
    return flatten(color, effective);
  }
  function gradientColor(node: SvgNode): Rgba | undefined {
    const seen = new Set<SvgNode>();
    let current: SvgNode | undefined = node;
    while (current && !seen.has(current)) {
      charge();
      seen.add(current);
      for (const child of current.children) {
        charge();
        if (typeof child === "string" || child.local !== "stop") continue;
        const declared = declarations(child);
        const stop = declared.get("stop-color") ?? attribute(child, "stop-color") ?? "black";
        charge(Math.ceil(stop.length / 16));
        const color = parseColor(stop);
        const opacity = alpha(declared.get("stop-opacity") ?? attribute(child, "stop-opacity")) ?? 1;
        return color && { ...color, a: color.a * opacity };
      }
      const href: string | undefined = (attribute(current, "href") ?? attribute(current, "xlink:href"))?.replace(/^#/, "");
      current = href === undefined ? undefined : ids.get(href);
    }
    return undefined;
  }

  // Consecutive paths with identical paint merge into one element, which keeps dense scatter and bar charts within drawing
  // budgets. Only strokes and simple shapes of one winding merge, so a nonzero fill never gains a hole.
  const mergeKeys = new WeakMap<PdfDrawingElement, string>();
  function pushPath(target: PdfDrawingElement<2>[], path: PdfDrawingPath, key: string | undefined): void {
    const last = target[target.length - 1];
    if (key !== undefined && last && last.kind === "path" && mergeKeys.get(last) === key && last.commands.length + path.commands.length <= 4096) {
      (last.commands as PdfDrawingPath["commands"][number][]).push(...path.commands); return;
    }
    if (key !== undefined) mergeKeys.set(path, key);
    addElement(target, path);
  }

  function shape(node: SvgNode, context: Context, target: PdfDrawingElement<2>[], values: ReadonlyMap<string, string>,
    declared: ReadonlyMap<string, string>): void {
    const { userWidth, userHeight } = context;
    const diagonal = Math.hypot(userWidth, userHeight) / Math.SQRT2;
    const a = (name: string, reference = 0, auto = false): number | undefined => geometryLength(node, declared, name, context.fontSize, reference, auto);
    let commands: UserCommand[];
    switch (node.local) {
      case "rect": {
        const width = a("width", userWidth, true) ?? 0, height = a("height", userHeight, true) ?? 0;
        if (!(width > 0 && height > 0)) return;
        const rx = a("rx", userWidth, true), ry = a("ry", userHeight, true);
        commands = rectangle(a("x", userWidth) ?? 0, a("y", userHeight) ?? 0, width, height, rx ?? ry ?? 0, ry ?? rx ?? 0); break;
      }
      case "circle": { const r = a("r", diagonal) ?? 0; if (!(r > 0)) return; commands = ellipse(a("cx", userWidth) ?? 0, a("cy", userHeight) ?? 0, r, r); break; }
      case "ellipse": {
        const rx = a("rx", userWidth, true), ry = a("ry", userHeight, true), horizontal = rx ?? ry ?? 0, vertical = ry ?? rx ?? 0;
        if (!(horizontal > 0 && vertical > 0)) return;
        commands = ellipse(a("cx", userWidth) ?? 0, a("cy", userHeight) ?? 0, horizontal, vertical); break;
      }
      case "line": {
        const point = (name: string, reference: number) => length(attribute(node, name), context.fontSize, reference) ?? 0;
        commands = [{ op: "move", x: point("x1", userWidth), y: point("y1", userHeight) },
          { op: "line", x: point("x2", userWidth), y: point("y2", userHeight) }]; break;
      }
      case "polyline": case "polygon": {
        const points = attribute(node, "points") ?? "";
        charge(Math.ceil(points.length / 4));
        commands = polyline(numbers(points), node.local === "polygon"); break;
      }
      default: {
        const css = declared.get("d");
        if (css === "none" || css === "initial" || css === "unset") return;
        if (css !== undefined) diagnose("CSS_GEOMETRY_IGNORED", node.local);
        const data = attribute(node, "d") ?? "";
        charge(Math.ceil(data.length / 4));
        const parsed = parsePathData(data);
        if (parsed.malformed) diagnose("PATH_DATA_TRUNCATED", "path");
        commands = parsed.commands;
      }
    }
    if (!commands.length) return;
    for (const marker of ["marker-start", "marker-mid", "marker-end"]) if (values.get(marker) && values.get(marker) !== "none") diagnose("MARKER_IGNORED", node.local);
    const fill = node.local === "line" ? undefined : paint(context.style.get("fill"), context, "fill-opacity", node.local);
    const stroke = paint(context.style.get("stroke"), context, "stroke-opacity", node.local);
    if (fill === undefined && stroke === undefined) return;
    const fixedStroke = values.get("vector-effect") === "non-scaling-stroke";
    const scale = fixedStroke ? unit : scaleOf(context.matrix);
    const width = (length(context.style.get("stroke-width"), context.fontSize, diagonal) ?? 1) * scale;
    if (stroke !== undefined && !(width > 0) && fill === undefined) return;
    commandCount += commands.length;
    if (commandCount > maxCommands) throw new OfficeIMOError("RESOURCE_LIMIT", "maxVectorCommands exceeded.");
    const path: { -readonly [K in keyof PdfDrawingPath]: PdfDrawingPath[K] } = { kind: "path", commands: transformCommands(commands, context.matrix) };
    if (fill !== undefined) { path.fill = fill; if (context.style.get("fill-rule") === "evenodd") path.fillRule = "evenodd"; }
    if (stroke !== undefined && width > 0) {
      if (!fixedStroke && nonUniform(context.matrix)) diagnose("STROKE_DISTORTED", node.local);
      path.stroke = stroke; path.strokeWidth = width;
      const cap = context.style.get("stroke-linecap"), join = context.style.get("stroke-linejoin");
      if (cap === "round" || cap === "square") path.lineCap = cap;
      if (join === "round" || join === "bevel") path.lineJoin = join;
      else {
        const limit = Number(context.style.get("stroke-miterlimit") ?? "4");
        if (limit >= 0 && limit < 1) path.lineJoin = "bevel";
        else if (limit >= 1 && limit <= 1000000) path.miterLimit = limit;
        else { diagnose("MITER_LIMIT_UNSUPPORTED", node.local); path.miterLimit = 4; }
      }
      const paintOrder = context.style.get("paint-order");
      if (fill !== undefined && paintOrder && paintOrder !== "normal") {
        chargeText(paintOrder);
        const order = paintOrder.split(/\s+/), fillIndex = order.indexOf("fill"), strokeIndex = order.indexOf("stroke");
        if (strokeIndex >= 0 && (fillIndex < 0 || strokeIndex < fillIndex)) diagnose("PAINT_ORDER_IGNORED", node.local);
      }
      const dashValue = context.style.get("stroke-dasharray");
      chargeText(dashValue);
      const dash = dashValue?.trim();
      if (dash !== "none" && dash) {
        const parts = dash.split(/[\s,]+/, 17).map(part => length(part, context.fontSize, diagonal));
        if (parts.every(part => part !== undefined && part >= 0) && parts.some(part => part! > 0)) {
          const list = parts.map(part => part! * scale);
          const offsetValue = context.style.get("stroke-dashoffset");
          chargeText(offsetValue);
          const offset = (length(offsetValue, context.fontSize, diagonal) ?? 0) * scale;
          if (list.length <= 16 && list.every(part => part <= 14400) && list.some(part => pdfNumber(part) !== "0") && Math.abs(offset) <= 1000000) {
            path.dash = list;
            if (offset) path.dashOffset = offset;
          } else diagnose("DASH_UNSUPPORTED", node.local);
        } else if (parts.some(part => part === undefined || part < 0)) diagnose("DASH_UNSUPPORTED", node.local);
      }
    }
    if (path.fill === undefined && path.stroke === undefined) return;
    const mergeable = path.fill === undefined ||
      (path.stroke === undefined || path.stroke === path.fill) && path.fillRule === undefined && ["rect", "circle", "ellipse"].includes(node.local);
    const det = determinant(context.matrix);
    pushPath(target, path, mergeable ? JSON.stringify([path.fill, det < 0, path.stroke, path.strokeWidth, path.lineCap, path.lineJoin, path.miterLimit, path.dash, path.dashOffset]) : undefined);
  }

  const transparentPaint = new Map<string, boolean>();
  function textRuns(node: SvgNode, context: Context, declared: ReadonlyMap<string, string>, target: PdfDrawingElement<2>[]): void {
    // A run starts at the text element and at each explicitly positioned tspan; unpositioned tspans continue the run in its
    // starting style, because the drawing cannot measure where earlier text ends.
    type Run = { x: number; y: number; text: string; context: Context; preserve: boolean };
    const runs: Run[] = [];
    let x = 0, y = 0, current: Run | undefined;
    let hiddenAdvance = false, hiddenSpace = false;
    const strokeWidth = (at: Context): number =>
      length(at.style.get("stroke-width"), at.fontSize, Math.hypot(at.userWidth, at.userHeight) / Math.SQRT2) ?? 1;
    const hasPaint = (at: Context, property: "fill" | "stroke"): boolean => {
      const value = at.style.get(property);
      if (value === undefined || value === "none" || (alpha(at.style.get(property + "-opacity")) ?? 1) <= 0) return false;
      const color = value.trim().toLowerCase() === "currentcolor" ? at.style.get("color") ?? "black" : value;
      let transparent = transparentPaint.get(color);
      if (transparent === undefined) {
        chargeText(color);
        transparent = parseColor(color)?.a === 0;
        transparentPaint.set(color, transparent);
      }
      // Gradients and unsupported paints still reach the renderer and its diagnostics.
      return !transparent;
    };
    const visible = (at: Context): boolean => at.style.get("visibility") !== "hidden" && at.style.get("visibility") !== "collapse" &&
      at.opacity > 0 && (hasPaint(at, "fill") || hasPaint(at, "stroke") && strokeWidth(at) > 0);
    const hasPaintedText = (element: SvgNode, parent: Context): boolean => {
      charge();
      const presentation = cascadePresentation(element, parent);
      if (!presentation || presentation.context.opacity <= 0) return false;
      const { context: at } = presentation;
      for (const child of element.children) {
        if (typeof child === "string") {
          charge(1 + Math.ceil(child.length / 16));
          if (/\S/.test(child) && visible(at)) return true;
        } else if ((child.local === "tspan" || child.local === "a") && hasPaintedText(child, at)) return true;
      }
      return false;
    };
    const finishRun = (): void => {
      const anchor = current?.context.style.get("text-anchor");
      if (hiddenAdvance && current?.text && (anchor === "middle" || anchor === "end")) diagnose("TEXT_POSITIONS_SIMPLIFIED", "text");
    };
    const walk = (element: SvgNode, at: Context, css: ReadonlyMap<string, string>, first: boolean, adjusted = false, decorated = false): void => {
      charge();
      adjusted ||= attribute(element, "textLength") !== undefined;
      const decoration = css.get("text-decoration-line") ?? css.get("text-decoration") ?? attribute(element, "text-decoration");
      decorated ||= decoration !== undefined && /\b(?:underline|overline|line-through|blink)\b/.test(decoration);
      const preserve = at.xmlSpace === "preserve" || /^pre/.test(at.style.get("white-space") ?? "");
      const list = (name: string, reference: number): number[] => (attribute(element, name) ?? "").trim().split(/[\s,]+/).filter(Boolean)
        .map(item => length(item, at.fontSize, reference)).filter((item): item is number => item !== undefined);
      const xs = list("x", at.userWidth), ys = list("y", at.userHeight), dxs = list("dx", at.userWidth), dys = list("dy", at.userHeight);
      if (visible(at) && (xs.length > 1 || ys.length > 1 || dxs.length > 1 || dys.length > 1 || attribute(element, "rotate") !== undefined))
        diagnose("TEXT_POSITIONS_SIMPLIFIED", element.local);
      const positioned = first || xs.length > 0 || ys.length > 0 || dxs.length > 0 || dys.length > 0;
      // Without x, a move is relative to where the unmeasured earlier text ends.
      if (!first && positioned && !xs.length && current?.text.trim()) diagnose("TEXT_POSITIONS_SIMPLIFIED", element.local);
      if (positioned) {
        finishRun();
        if (xs.length) { x = xs[0]!; hiddenAdvance = false; hiddenSpace = false; }
        if (ys.length) y = ys[0]!;
        x += dxs[0] ?? 0; y += dys[0] ?? 0;
        current = { x, y, text: "", context: at, preserve }; runs.push(current);
      }
      for (const child of element.children) {
        if (typeof child === "string") {
          charge(1 + Math.ceil(child.length / 16));
          if (!current) continue;
          const advances = preserve && child.length > 0 || /[^\t\r\n ]/.test(child);
          if (!visible(at)) {
            hiddenAdvance ||= advances;
            hiddenSpace ||= /[ \t]/.test(child) && /[^\t\r\n ]$/.test(current.text);
            continue;
          }
          if (!advances && !visible(current.context)) continue;
          if (advances) {
            const style = at.style;
            const family = style.get("font-family")?.split(",", 1)[0]?.trim().replace(/^["']|["']$/g, "");
            if (family && !/^(?:inherit|initial|unset|sans-serif|Helvetica|Arial)$/i.test(family))
              diagnose("TEXT_FONT_FAMILY_UNMAPPED", element.local);
            const spacing = ["letter-spacing", "word-spacing"].some(name => {
              const value = style.get(name);
              return value !== undefined && value !== "normal" && length(value, at.fontSize) !== 0;
            });
            if (adjusted || spacing || !["normal", "100%"].includes(style.get("font-stretch") ?? "normal") ||
              (style.get("font-variant") ?? "normal") !== "normal" || (style.get("direction") ?? "ltr") !== "ltr" ||
              !["horizontal-tb", "lr", "lr-tb"].includes(style.get("writing-mode") ?? "horizontal-tb"))
              diagnose("TEXT_METRICS_SIMPLIFIED", element.local);
            if (decorated) diagnose("TEXT_DECORATION_IGNORED", element.local);
            const lostCollapsedSpace = hiddenSpace && /[^\t\r\n ]$/.test(current.text) && /^[^\t\r\n ]/.test(child);
            if (hiddenAdvance || lostCollapsedSpace) diagnose("TEXT_POSITIONS_SIMPLIFIED", element.local);
            hiddenAdvance = hiddenSpace = false;
          }
          if (!visible(current.context)) { current.context = at; current.preserve = preserve; }
          const from = current.context;
          if (current.preserve !== preserve && /[\t\r\n ]/.test(child)) diagnose("TEXT_WHITESPACE_SIMPLIFIED", element.local);
          if (advances && from.matrix.some((component, i) => component !== at.matrix[i])) diagnose("TEXT_TRANSFORM_IGNORED", element.local);
          if ((from.style !== at.style || from.fontSize !== at.fontSize || from.opacity !== at.opacity) && /\S/.test(child))
            diagnose("TEXT_STYLE_MERGED", element.local);
          current.text += child;
          continue;
        }
        if (child.local !== "tspan" && child.local !== "a") {
          if (child.local === "textPath" && hasPaintedText(child, at)) diagnose("TEXT_PATH_IGNORED", "textPath");
          continue;
        }
        const nested = cascade(child, at);
        if (nested) walk(child, nested.context, nested.declared, false, adjusted, decorated);
      }
    };
    walk(node, context, declared, true);
    finishRun();
    for (const run of runs) {
      const style = run.context.style, { preserve } = run;
      let text = run.text.replace(/\t/g, " ").replace(/[\r\n]/g, preserve ? " " : "");
      if (!preserve) text = text.replace(/ {2,}/g, " ");
      if (run === runs[0] && !preserve) text = text.replace(/^ +/, "");
      if (run === runs[runs.length - 1] && !preserve) text = text.replace(/ +$/, "");
      if (!text) continue;
      if (style.get("visibility") === "hidden" || style.get("visibility") === "collapse") continue;
      if (strokeWidth(run.context) > 0 && hasPaint(run.context, "stroke") &&
        paint(style.get("stroke"), run.context, "stroke-opacity", "text") !== undefined) diagnose("TEXT_STROKE_IGNORED", "text");
      const color = paint(style.get("fill"), run.context, "fill-opacity", "text");
      if (color === undefined) continue;
      const m = run.context.matrix, scale = scaleOf(m);
      if (nonUniform(m) || determinant(m) < 0) diagnose("TEXT_DISTORTED", "text");
      const size = run.context.fontSize * scale;
      if (!(size > 0)) continue;
      const baseline = style.get("dominant-baseline") ?? style.get("alignment-baseline") ?? "auto";
      const shift = baseline === "middle" || baseline === "central" ? .35 : baseline === "hanging" || baseline === "text-before-edge" || baseline === "text-top" ? .8 :
        baseline === "text-after-edge" || baseline === "ideographic" || baseline === "text-bottom" ? -.2 : 0;
      const [px, py] = apply(m, run.x, run.y + shift * run.context.fontSize), rotation = Math.atan2(m[1], m[0]) * 180 / Math.PI;
      const weight = style.get("font-weight") ?? "normal", italic = /italic|oblique/.test(style.get("font-style") ?? "");
      const bold = weight === "bold" || weight === "bolder" || Number(weight) >= 600;
      let slot: PdfDrawingFont = bold && italic ? "boldItalic" : bold ? "bold" : italic ? "italic" : "regular";
      if (!fonts.has(slot)) slot = "regular";
      const anchor = style.get("text-anchor");
      const painted = winAnsi ? winAnsiText(text, () => diagnose("TEXT_SUBSTITUTED", "text")) : text.normalize("NFC");
      const element: { -readonly [K in keyof PdfDrawingText]: PdfDrawingText[K] } = {
        kind: "text", text: painted, x: px, y: py, font: slot, fontSize: size, color
      };
      if (!element.text) continue;
      if (anchor === "middle" || anchor === "end") element.anchor = anchor;
      if (Math.abs(rotation) > 1e-6) element.rotation = Math.round(rotation * 1e6) / 1e6;
      addElement(target, element);
    }
  }
  function hasText(node: SvgNode): boolean {
    return node.children.some(child => {
      charge(typeof child === "string" ? 1 + Math.ceil(child.length / 16) : 1);
      return typeof child === "string" ? /\S/.test(child) : hasText(child);
    });
  }
  function rectangularClip(matrix: Matrix, x: number, y: number, width: number, height: number): PdfDrawingClip | null | undefined {
    if (width <= 0 || height <= 0) return null;
    const axisAligned = Math.abs(matrix[1]) <= 1e-9 && Math.abs(matrix[2]) <= 1e-9;
    const axesSwapped = Math.abs(matrix[0]) <= 1e-9 && Math.abs(matrix[3]) <= 1e-9;
    if (!axisAligned && !axesSwapped) return undefined;
    const [x1, y1] = apply(matrix, x, y), [x2, y2] = apply(matrix, x + width, y + height);
    const left = Math.max(0, Math.min(x1, x2)), top = Math.max(0, Math.min(y1, y2));
    const right = Math.min(drawingWidth, Math.max(x1, x2)), bottom = Math.min(drawingHeight, Math.max(y1, y2));
    if (![left, top, right, bottom].every(Number.isFinite)) return undefined;
    if (right <= left || bottom <= top) return null;
    return { x: left, y: top, width: right - left, height: bottom - top };
  }
  function clipFor(value: string | undefined, context: Context, element: string): PdfDrawingClip | null | undefined {
    if (value === undefined || value === "none") return undefined;
    chargeText(value);
    const id = /^url\(\s*["']?#([^"')]+)["']?\s*\)$/.exec(value.trim())?.[1], clip = id === undefined ? undefined : ids.get(id);
    if (clip?.local !== "clipPath") {
      diagnose("CLIP_IGNORED", element); return undefined;
    }
    const clipStyle = declarations(clip);
    const clipVisibility = clipStyle.get("visibility") ?? attribute(clip, "visibility");
    let rect: SvgNode | undefined;
    let rectStyle: ReadonlyMap<string, string> = initial;
    for (const child of clip.children) {
      charge();
      if (typeof child === "string") continue;
      const style = declarations(child);
      if ((style.get("display") ?? attribute(child, "display")) === "none") continue;
      const localVisibility = style.get("visibility") ?? attribute(child, "visibility");
      const visibility = localVisibility === undefined || localVisibility === "inherit" || localVisibility === "unset" ? clipVisibility : localVisibility;
      if (visibility === "hidden" || visibility === "collapse") continue;
      if (rect || child.local !== "rect") { diagnose("CLIP_IGNORED", element); return undefined; }
      rect = child;
      rectStyle = style;
    }
    if (!rect) return null;
    if (clip.attributes.get("clipPathUnits") === "objectBoundingBox") { diagnose("CLIP_IGNORED", element); return undefined; }
    const a = (name: string, reference: number, auto = false): number | undefined =>
      geometryLength(rect, rectStyle, name, context.fontSize, reference, auto);
    const width = a("width", context.userWidth, true) ?? 0, height = a("height", context.userHeight, true) ?? 0;
    if (width <= 0 || height <= 0) return null;
    const rx = a("rx", context.userWidth, true), ry = a("ry", context.userHeight, true);
    if ((rx ?? ry ?? 0) > 0 && (ry ?? rx ?? 0) > 0) {
      diagnose("CLIP_IGNORED", element); return undefined;
    }
    const clipTransform = localTransform(clip, clipStyle, context, context.fontSize);
    const rectTransform = localTransform(rect, rectStyle, context, context.fontSize);
    if (!clipTransform || !rectTransform) return undefined;
    const r = multiply(context.matrix, multiply(clipTransform, rectTransform));
    const x = a("x", context.userWidth) ?? 0, y = a("y", context.userHeight) ?? 0;
    const shape = rectangularClip(r, x, y, width, height);
    if (shape === undefined) diagnose("CLIP_IGNORED", element);
    return shape;
  }

  // One decoded source per distinct data URL, so repeated artwork shares one PDF image.
  const decoded = new Map<string, SvgDataImage | null>();
  function placeImage(node: SvgNode, context: Context, declared: ReadonlyMap<string, string>, target: PdfDrawingElement<2>[]): void {
    const m = context.matrix;
    // Embedded images are placed upright and require a fully resolved transform.
    if (!context.imageTransformValid || Math.abs(m[1]) > 1e-9 || Math.abs(m[2]) > 1e-9 || !(m[0] > 0) || !(m[3] > 0)) {
      diagnose("IMAGE_SKIPPED", "image"); return;
    }
    const href = (attribute(node, "href") ?? attribute(node, "xlink:href"))?.trim();
    let source = href === undefined ? null : decoded.get(href);
    if (href !== undefined && source === undefined) {
      charge(Math.ceil(href.length / 16));
      source = svgDataImage(href) ?? null; decoded.set(href, source);
    }
    if (!source) { diagnose("IMAGE_SKIPPED", "image"); return; }
    const a = (name: string, reference: number, auto = false): number | undefined =>
      geometryLength(node, declared, name, context.fontSize, reference, auto);
    const x = a("x", context.userWidth) ?? 0, y = a("y", context.userHeight) ?? 0;
    const declaredWidth = a("width", context.userWidth, true), declaredHeight = a("height", context.userHeight, true);
    const width = declaredWidth ?? (declaredHeight === undefined ? source.width : declaredHeight * source.width / source.height);
    const height = declaredHeight ?? (declaredWidth === undefined ? source.height : declaredWidth * source.height / source.width);
    if (!(width > 0 && height > 0)) return;
    let placed = { x, y, width, height }, crop: PdfDrawingClip | null | undefined;
    const aspect = attribute(node, "preserveAspectRatio")?.trim().replace(/^defer(?:\s+|$)/, "");
    const [align = "xMidYMid", fit = "meet"] = (aspect || "xMidYMid meet").split(/\s+/);
    if (align !== "none") {
      const sx = width / source.width, sy = height / source.height, scale = fit === "slice" ? Math.max(sx, sy) : Math.min(sx, sy);
      const fittedWidth = source.width * scale, fittedHeight = source.height * scale;
      placed = { x: x + (width - fittedWidth) * (align.includes("xMid") ? .5 : align.includes("xMax") ? 1 : 0),
        y: y + (height - fittedHeight) * (align.includes("YMid") ? .5 : align.includes("YMax") ? 1 : 0), width: fittedWidth, height: fittedHeight };
      if (fit === "slice" && !context.overflowVisible) { crop = rectangularClip(m, x, y, width, height); if (crop === null) return; }
    }
    const [left, top] = apply(m, placed.x, placed.y), [right, bottom] = apply(m, placed.x + placed.width, placed.y + placed.height);
    const element: PdfDrawingImage = { kind: "image", image: source.image, x: left, y: top, width: right - left, height: bottom - top,
      ...(context.opacity < 1 ? { opacity: context.opacity } : {}) };
    if (![left, top, element.width, element.height].every(value => Number.isFinite(value) && Math.abs(value) <= 1000000) || !(element.width > 0 && element.height > 0)) {
      diagnose("IMAGE_SKIPPED", "image"); return;
    }
    if (crop && context.clipDepth + 1 < pdfDrawingMaxDepth) {
      const group: PdfDrawingElement<2>[] = [];
      addElement(group, element); addElement(target, { kind: "group", clip: crop, elements: group });
    } else {
      if (crop) diagnose("CLIP_DEPTH_IGNORED", "image");
      addElement(target, element);
    }
  }

  // A group with one image can use that image's opacity, even through nested rectangular clips.
  function singleImage(elements: readonly PdfDrawingElement<2>[], start: number): boolean {
    if (elements.length !== start + 1) return false;
    const element = elements[start]!;
    return element.kind === "image" || (element.kind === "group" && singleImage(element.elements, 0));
  }

  const active = new Set<SvgNode>();
  function render(node: SvgNode, parent: Context, target: PdfDrawingElement<2>[], depth: number, useSize?: ViewportSize): void {
    charge();
    if (skipped.has(node.local) && !(node.local === "symbol" && useSize)) return;
    if (depth > 512) throw new NotSupportedError("Chart SVG nesting is too deep.");
    if (node.local === "image" && version === 1) { diagnose("IMAGE_SKIPPED", "image"); return; }
    if (node.local === "foreignObject") { diagnose("FOREIGN_OBJECT_SKIPPED", "foreignObject"); return; }
    if (node.local === "style") { if (hasText(node)) diagnose("STYLESHEET_IGNORED", "style"); return; }
    const cascaded = cascade(node, parent);
    if (!cascaded || cascaded.context.opacity <= 0) return;
    let { context } = cascaded;
    const values = cascaded.own;
    if (values.get("mask") && values.get("mask") !== "none") diagnose("MASK_IGNORED", node.local);
    if (values.get("filter") && values.get("filter") !== "none") diagnose("FILTER_IGNORED", node.local);
    let viewportClip: PdfDrawingClip | undefined;
    if ((node.local === "svg" || node.local === "symbol") && node !== root) {
      const nested = viewport(node, cascaded.declared, context.fontSize, context.userWidth, context.userHeight, true, useSize);
      if (!(nested.width > 0 && nested.height > 0)) return;
      const x = geometryLength(node, cascaded.declared, "x", context.fontSize, context.userWidth) ?? 0;
      const y = geometryLength(node, cascaded.declared, "y", context.fontSize, context.userHeight) ?? 0;
      const placed = multiply(context.matrix, [1, 0, 0, 1, x, y]);
      if (!context.overflowVisible) {
        const clip = rectangularClip(placed, 0, 0, nested.width, nested.height);
        if (clip === null) return;
        viewportClip = clip;
        if (!viewportClip) diagnose("CLIP_IGNORED", node.local);
      }
      context = { ...context, userWidth: nested.userWidth, userHeight: nested.userHeight, viewportOriginZero: nested.originZero,
        matrix: multiply(placed, nested.matrix) };
    }
    let clip = clipFor(values.get("clip-path"), context, node.local);
    if (clip === null) return;
    if (clip && viewportClip) {
      const x = Math.max(clip.x, viewportClip.x), y = Math.max(clip.y, viewportClip.y);
      const width = Math.min(clip.x + clip.width, viewportClip.x + viewportClip.width) - x;
      const height = Math.min(clip.y + clip.height, viewportClip.y + viewportClip.height) - y;
      if (width <= 0 || height <= 0) return;
      clip = { x, y, width, height };
    } else clip ??= viewportClip;
    if (clip) {
      if (context.clipDepth + 1 >= pdfDrawingMaxDepth) {
        diagnose("CLIP_DEPTH_IGNORED", node.local);
        clip = undefined;
      } else context = { ...context, clipDepth: context.clipDepth + 1 };
    }
    const output: PdfDrawingElement<2>[] = clip ? [] : target, start = output.length;
    const visible = context.style.get("visibility") !== "hidden" && context.style.get("visibility") !== "collapse";
    if (shapes.has(node.local)) { if (visible) shape(node, context, output, values, cascaded.declared); }
    else if (node.local === "text") textRuns(node, context, cascaded.declared, output);
    else if (node.local === "image") { if (visible) placeImage(node, context, cascaded.declared, output); }
    else if (node.local === "use") {
      const href = (attribute(node, "href") ?? attribute(node, "xlink:href"))?.replace(/^#/, ""), referenced = href === undefined ? undefined : ids.get(href);
      if (!referenced || active.has(referenced)) diagnose("USE_UNRESOLVED", "use");
      else {
        const x = geometryLength(node, cascaded.declared, "x", context.fontSize, context.userWidth) ?? 0;
        const y = geometryLength(node, cascaded.declared, "y", context.fontSize, context.userHeight) ?? 0;
        const placed = { ...context, matrix: multiply(context.matrix, [1, 0, 0, 1, x, y]) };
        active.add(referenced);
        const useSize = { width: geometryLength(node, cascaded.declared, "width", context.fontSize, context.userWidth, true),
          height: geometryLength(node, cascaded.declared, "height", context.fontSize, context.userHeight, true) };
        render(referenced, placed, output, depth + 1, useSize);
        active.delete(referenced);
      }
    } else if (node.local === "switch") {
      for (const child of node.children) {
        charge();
        if (typeof child === "string") continue;
        if (["systemLanguage", "requiredExtensions", "requiredFeatures"].some(name => child.attributes.has(name))) {
          diagnose("SWITCH_CONDITION_IGNORED", child.local);
          continue;
        }
        render(child, context, output, depth + 1);
        break;
      }
    } else if (containers.has(node.local)) {
      for (const child of node.children) { if (typeof child === "string") charge(); else render(child, context, output, depth + 1); }
    } else diagnose("ELEMENT_SKIPPED", node.local);
    if (cascaded.groupOpacity && output.length > start && !singleImage(output, start)) diagnose("OPACITY_FLATTENED", node.local);
    if (clip && output.length) addElement(target, { kind: "group", clip, elements: output });
  }
  render(root, { matrix: [unit * outer.matrix[0], 0, 0, unit * outer.matrix[3], unit * outer.matrix[4], unit * outer.matrix[5]],
    userWidth: outer.userWidth, userHeight: outer.userHeight, viewportOriginZero: outer.originZero, clipDepth: 0,
    overflowVisible: true, imageTransformValid: true, style: initial, fontSize: defaultFontSize, opacity: 1, localOpacity: 1 }, elements, 0);
  // Image elements can only be added when rendering version 2.
  return { version, width: drawingWidth, height: drawingHeight, elements, standardFonts: true } as PdfDrawing<1> | PdfDrawing<2>;
}
