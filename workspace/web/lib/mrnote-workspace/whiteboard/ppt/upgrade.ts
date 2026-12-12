/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import type { PresentationBlock } from "@/components/console/editor/native-document/documentCommands";
import { equationTextBoxBlock } from "@/lib/presentation-equation-buttons";
import type { PresentationEquation } from "@/lib/presentation-equation-box";
import { textBoxBlock } from "@/lib/presentation-shape-buttons";
import { designPxToPoints } from "@/lib/presentation/text-units";
import { officeWordArtRecipe } from "@/lib/office-wordart-gallery";
import { mergeRuns, runsFromText, textFromRuns, type TextRun } from "@/lib/presentation-runs";

import { textFromDoc, type BoardElement, type BoardOp } from "../model";
import { flattenSmartArt } from "../smartart-text";
import { keyBetween } from "../z-key";
import { EMU_PER_PX } from "./canvas-deck-host";
import { boardConnectorUpgrade, boardLegacyView, boardPictureUpgrade, boardPptObjects } from "./block-element";
import { connectorBlock, connectorPutAsBlock, roughEnds } from "./canvas-connectors";
import { iconBlock, pictureBlock } from "./picture";
import { smartArtMemberOps } from "./smartart";

/** The kinds this phase upgrades. */
export const UPGRADED_KINDS: ReadonlySet<string> = new Set(["shape", "text", "equation", "image", "icon"]);

/** An element's own keys that stay the element's (its turn, mirror, lock, words for a reader, window, backdrop). */
const ELEMENT_KEYS = ["rotation", "flip_h", "flip_v", "lock", "alt_text", "decorative", "lock_aspect", "over_window", "layer"] as const;

/** The board's own five shapes and the older server list, as the deck's preset names. */
const SHAPE_PRESETS: Readonly<Record<string, string>> = {
  rect: "rectangle",
  round_rect: "rounded-rectangle",
  ellipse: "ellipse",
  diamond: "diamond",
  triangle: "triangle",
  right_arrow: "right-arrow",
  left_arrow: "left-arrow",
  hexagon: "hexagon",
  star5: "star",
  cloud: "cloud",
  line: "line",
};

const HEX = /^#[0-9a-f]{6}$/i;

function wordsOf(data: Record<string, unknown>): TextRun[] {
  const words = textFromDoc(data.doc);
  if (Array.isArray(data.runs)) {
    const runs = mergeRuns((data.runs as unknown[]).filter((run): run is TextRun => Boolean(run) && typeof (run as TextRun).text === "string"));
    if (textFromRuns(runs) === words || !data.doc) return runs;
  }
  return words ? runsFromText(words) : [];
}

function shapeBlock(element: BoardElement): PresentationBlock {
  const data = element.data;
  const stroke = (data.stroke ?? {}) as { color?: unknown; width?: unknown; dash?: unknown };
  const runs = wordsOf(data);
  const text = textFromRuns(runs);
  const preset = typeof data.preset === "string" ? data.preset : SHAPE_PRESETS[String(data.type ?? "rect")] ?? "rectangle";
  return {
    id: element.id,
    type: "shape",
    shape: preset,
    // the board's shape without a fill is see-through (the deck's would take the theme's)
    fill: typeof data.fill === "string" ? data.fill : "transparent",
    // the deck's shape line (`stroke`, `strokeWidth`, `strokeStyle`: PresentationShapeBlock's)
    stroke: typeof stroke.color === "string" ? stroke.color : "#3b5bdb",
    strokeWidth: typeof stroke.width === "number" ? stroke.width : 2,
    ...(stroke.dash === "dash" ? { strokeStyle: "dashed" } : stroke.dash === "dot" ? { strokeStyle: "dotted" } : {}),
    ...(data.adjust && typeof data.adjust === "object" ? { adjustments: data.adjust as Record<string, number> } : {}),
    ...(text ? { text, runs } : {}),
    // its words' size, in points as a canvas text box's (without it every upgraded shape's words took the deck's default)
    ...(typeof data.font_size === "number" ? { textFontSizeUnit: "point" } : {}),
    style: {
      align: "center",
      verticalAlign: "middle",
      ...(typeof data.font_size === "number" ? { fontSize: designPxToPoints(data.font_size) } : {}),
      ...(typeof data.text_color === "string" && HEX.test(data.text_color) ? { color: data.text_color } : {}),
    },
  } as unknown as PresentationBlock;
}

function textBlock(element: BoardElement): PresentationBlock {
  const data = element.data;
  const [, , w, h] = element.xywh;
  const box = textBoxBlock(element.id, { left: 0, top: 0, width: w, height: h });
  const wordart = typeof (data.wordart as { style?: unknown } | undefined)?.style === "string" ? officeWordArtRecipe((data.wordart as { style: string }).style) : null;
  const runs = wordsOf(data).map((run) => (wordart ? { ...run, style: { ...(run.style ?? {}), textPaint: wordart.paint } } : run)) as TextRun[];
  const sizePx = typeof data.font_size === "number" ? data.font_size : wordart ? 40 : 24;
  const color = typeof data.text_fill === "string" && HEX.test(data.text_fill) ? data.text_fill : typeof data.color === "string" && HEX.test(data.color) ? data.color : undefined;
  const { left: _l, top: _t, width: _w, height: _h, ...rest } = box as unknown as Record<string, unknown>;
  void _l;
  void _t;
  void _w;
  void _h;
  return {
    ...rest,
    text: textFromRuns(runs),
    ...(runs.length ? { runs } : {}),
    // a box made in a WordArt style has no words yet to wear it: the block keeps the paint its words take (the deck's
    // rule, presentation-run-text-paint: a run without its own wears the block's), in the gallery's bold
    ...(wordart && !runs.length ? { textPaint: { ...wordart.paint } } : {}),
    style: {
      ...((box.style ?? {}) as Record<string, unknown>),
      fontSize: designPxToPoints(sizePx),
      ...(wordart && !runs.length ? { bold: true } : {}),
      ...(typeof data.font === "string" ? { fontFamily: data.font } : {}),
      ...(data.bold === true ? { bold: true } : {}),
      ...(data.italic === true ? { italic: true } : {}),
      ...(data.underline === true ? { underline: true } : {}),
      ...(data.align === "center" || data.align === "right" ? { align: data.align } : {}),
      ...(color ? { color } : {}),
    },
  } as unknown as PresentationBlock;
}

/** The equations a board's upgrade needs, each as the deck keeps it: its LaTeX and the characters its run draws in the
 *  line (Office's linear text, read by the server: `fetchPresentationEquationText`). An equation that cannot be read
 *  is left out, and its element is not upgraded. */
export type UpgradeEquations = ReadonlyMap<string, PresentationEquation>;

/** The LaTeX of each equation element that is to be upgraded (to ask the server for their line text). */
export function equationsToRead(elements: Iterable<BoardElement>): { id: string; latex: string }[] {
  const out: { id: string; latex: string }[] = [];
  for (const element of elements) {
    if (element.kind === "equation" && !element.data.legacy && typeof element.data.latex === "string" && element.data.latex.trim()) out.push({ id: element.id, latex: element.data.latex });
  }
  return out;
}

function equationBlock(element: BoardElement, equation: PresentationEquation | undefined): PresentationBlock | null {
  if (!equation) return null;
  const data = element.data;
  const [, , w, h] = element.xywh;
  const sizePx = typeof data.font_size === "number" ? data.font_size : 28;
  const block = equationTextBoxBlock(element.id, { width: w, height: h }, { ...equation, display: true }, { left: 0, top: 0, width: w, height: h }, sizePx);
  if (!block) return null;
  const { left: _l, top: _t, width: _w, height: _h, ...rest } = block as unknown as Record<string, unknown>;
  void _l;
  void _t;
  void _w;
  void _h;
  const color = typeof data.color === "string" && HEX.test(data.color) ? data.color : null;
  return (color ? { ...rest, style: { ...((rest.style ?? {}) as Record<string, unknown>), color } } : rest) as unknown as PresentationBlock;
}

/** The deck's block an element of an older kind becomes (null: this phase leaves it as it is). */
export function upgradedBlock(element: BoardElement, equations: UpgradeEquations = new Map()): PresentationBlock | null {
  if (element.kind === "shape") return shapeBlock(element);
  if (element.kind === "text") return textBlock(element);
  if (element.kind === "equation") return equationBlock(element, equations.get(element.id));
  // P3: a picture (its attachment stays beside it) and an icon (PowerPoint's SVG graphic, its library id beside it)
  // a video's first frame (mrlab «画布创作», data.video) is left as it is: the deck's picture block carries no video;
  // nor a picture made by AI that keeps how it was made (data.recipe: a node that can be made again)
  if (element.kind === "image")
    return typeof element.data.attachment === "string" && element.data.attachment && !element.data.video && !element.data.recipe ? pictureBlock(element) : null;
  if (element.kind === "icon") return typeof element.data.icon === "string" && ICON_ID.test(element.data.icon) ? iconBlock(element) : null;
  return null;
}

/** An icon library id as the server keeps it (validate.py REF_ID). */
const ICON_ID = /^[a-z0-9][a-z0-9._:-]{0,95}$/u;

/** What an upgraded element keeps beside its block: a picture its attachment, an icon its library id. */
function besideBlock(element: BoardElement): Record<string, unknown> {
  if (element.kind === "image") return { attachment: element.data.attachment };
  if (element.kind === "icon") return { icon: element.data.icon };
  return {};
}

/** The one batch that upgrades a board (empty when there is nothing to upgrade). */
export function upgradeOps(elements: Iterable<BoardElement>, equations: UpgradeEquations = new Map(), options: { pictures?: boolean; connectors?: boolean } = { pictures: true }): BoardOp[] {
  const ops: BoardOp[] = [];
  const all = [...elements];
  // P4: a wire becomes the deck's connector, glued to the blocks its ends are on (those this batch makes as well)
  if (options.connectors) {
    const byId = new Map(all.map((each) => [each.id, each] as const));
    const becomesBlock = (each: BoardElement | undefined) =>
      Boolean(each) && (each!.kind === "block" || (UPGRADED_KINDS.has(each!.kind) && !((each!.kind === "image" || each!.kind === "icon") && options.pictures === false)));
    for (const element of all) {
      if (element.kind !== "connector" || element.data.legacy) continue;
      const made = connectorBlock(element, roughEnds(element.data, (id) => byId.get(id)?.xywh), (id) => becomesBlock(byId.get(id)));
      const kept: Record<string, unknown> = {};
      for (const key of ELEMENT_KEYS) if (element.data[key] !== undefined) kept[key] = element.data[key];
      ops.push({
        op: "put",
        id: element.id,
        kind: "block",
        xywh: made.xywh,
        z: element.z,
        group_id: element.group_id,
        data: { ...kept, ...made.data, legacy: { kind: element.kind, data: element.data } },
        base_version: element.version,
      } as BoardOp);
    }
  }
  // a video's first frame, or a picture that keeps how it was made, that a page from before those existed made a
  
  // stands now. The server refuses that upgrade from now on (ops.py), so it is not made a block again.
  for (const element of all) {
    const legacy = element.kind === "block" ? (element.data.legacy as { kind?: unknown; data?: Record<string, unknown> } | undefined) : undefined;
    if (!legacy || legacy.kind !== "image" || !legacy.data || !(legacy.data.video || legacy.data.recipe)) continue;
    ops.push({ op: "put", id: element.id, kind: "image", xywh: element.xywh, z: element.z, group_id: element.group_id, data: legacy.data, base_version: element.version } as BoardOp);
  }
  for (const element of all) {
    if (!UPGRADED_KINDS.has(element.kind) || element.data.legacy) continue;
    // (pictures and icons, P3, only while their switch is on)
    if ((element.kind === "image" || element.kind === "icon") && options.pictures === false) continue;
    const block = upgradedBlock(element, equations);
    if (!block) continue;
    const kept: Record<string, unknown> = {};
    for (const key of ELEMENT_KEYS) if (element.data[key] !== undefined) kept[key] = element.data[key];
    ops.push({
      op: "put",
      id: element.id,
      kind: "block",
      xywh: element.xywh,
      z: element.z,
      group_id: element.group_id,
      data: { ...kept, ...besideBlock(element), block: block as unknown as Record<string, unknown>, legacy: { kind: element.kind, data: element.data } },
      base_version: element.version,
    } as BoardOp);
  }
  return ops;
}

/** `work` on each of `items`, at most `atOnce` at a time; a throw is that item's alone. */
export async function eachAtOnce<T>(items: readonly T[], atOnce: number, work: (item: T) => Promise<void>): Promise<void> {
  let next = 0;
  const worker = async () => {
    while (next < items.length) {
      const item = items[next++]!;
      try {
        await work(item);
      } catch {
        // that item stays as it is
      }
    }
  };
  await Promise.all(Array.from({ length: Math.max(1, Math.min(atOnce, items.length)) }, worker));
}

/** At most this many equation reads in flight while a board upgrades. */
export const EQUATION_READS_AT_ONCE = 4;

/**
 * The line text of a board's equations, read `atOnce` at a time and each distinct formula once (a board repeats its
 * formulas); an equation whose read fails is left out (it stays as it is). One read after another made a board of
 * many equations wait a round trip for each before any of it upgraded.
 */
export async function readUpgradeEquations(
  wanted: readonly { id: string; latex: string }[],
  read: (latex: string) => Promise<{ ok: true; equation: { text: string; latex: string; display?: boolean } } | { ok: false }>,
  atOnce: number = EQUATION_READS_AT_ONCE,
): Promise<Map<string, { text: string; latex: string; display?: boolean }>> {
  const formulas = [...new Set(wanted.map((each) => each.latex))];
  const answers = new Map<string, { text: string; latex: string; display?: boolean }>();
  // (unread: its equations stay as they are)
  await eachAtOnce(formulas, atOnce, async (latex) => {
    const answer = await read(latex);
    if (answer.ok) answers.set(latex, answer.equation);
  });
  const out = new Map<string, { text: string; latex: string; display?: boolean }>();
  for (const { id, latex } of wanted) {
    const answer = answers.get(latex);
    if (answer) out.set(id, answer);
  }
  return out;
}


/** The older SmartArt elements a board's upgrade lays out as the deck's graphics (P2). */
export function smartArtsToUpgrade(elements: Iterable<BoardElement>): BoardElement[] {
  const out: BoardElement[] = [];
  for (const element of elements) if (element.kind === "smartart" && !element.data.legacy && typeof element.data.layout === "string") out.push(element);
  return out;
}

/** The view an older SmartArt is laid out on: its own box (its members' EMU are from its corner). */
export function smartArtUpgradeView(element: BoardElement): { x: number; y: number; width: number; height: number } {
  const [x, y, w, h] = element.xywh;
  return { x, y, width: Math.max(1, w), height: Math.max(1, h) };
}

/**
 * What the engine is asked to lay an older SmartArt out from (`presentation.build`): its words and levels (its own, or
 * the layout's seed when it has none), its layout alias, quick style and colour variation, and the colours a Change
 * Colors pick gave it, in its own box. `kind` is the catalog's kind for its layout (the caller resolves it).
 */
export function smartArtUpgradeArgs(
  element: BoardElement,
  kind: string,
  seed: { items: string[]; levels?: number[] } | null,
  baseStyle: { nodeFill: string; nodeStroke: string; connector: string; textColor: string; fontSize: number },
): Record<string, unknown> {
  const own = flattenSmartArt(element.data.nodes);
  const items = own.items.length ? own.items : (seed?.items ?? []);
  const levels = own.items.length ? own.levels : seed?.levels;
  const view = smartArtUpgradeView(element);
  const paint = (element.data.paint ?? {}) as { node_fill?: unknown; node_stroke?: unknown; connector?: unknown; text_color?: unknown };
  const color = (value: unknown, fallback: string) => (typeof value === "string" && /^#[0-9a-f]{6}$/iu.test(value) ? value : fallback);
  const painted = ["node_fill", "node_stroke", "connector", "text_color"].some((key) => (paint as Record<string, unknown>)[key] !== undefined);
  return {
    kind,
    items,
    ...(levels && levels.some((level) => level > 0) ? { levels } : {}),
    ...(typeof element.data.layout_urn === "string" ? { layoutUrn: element.data.layout_urn } : {}),
    ...(typeof element.data.style === "string" ? { styleId: element.data.style } : {}),
    ...(typeof element.data.colors === "string" ? { colorsId: element.data.colors } : {}),
    style: painted
      ? { ...baseStyle, nodeFill: color(paint.node_fill, baseStyle.nodeFill), nodeStroke: color(paint.node_stroke, baseStyle.nodeStroke), connector: color(paint.connector, baseStyle.connector), textColor: color(paint.text_color, baseStyle.textColor) }
      : baseStyle,
    bounds: { width: Math.round(view.width * EMU_PER_PX), height: Math.round(view.height * EMU_PER_PX) },
    geometry: { left: 0, top: 0, width: Math.round(view.width * EMU_PER_PX), height: Math.round(view.height * EMU_PER_PX) },
  };
}


/**
 * The upgrade of one older SmartArt: under its own id a group (the graphic's frame: its kind, layout alias, style and
 * colours; what it was kept whole in `data.legacy`, which the revert puts back and its members with it), then its
 * members (the engine's answer) in it, ordered just above it and under whatever was above it (`nextZ`).
 */
export function smartArtUpgradeOps(element: BoardElement, kind: string, members: readonly PresentationBlock[], nextZ: string | null): BoardOp[] {
  if (!members.length) return [];
  const kept: Record<string, unknown> = {};
  for (const key of ELEMENT_KEYS) if (element.data[key] !== undefined) kept[key] = element.data[key];
  let key = element.z;
  const nextKey = () => {
    key = keyBetween(key, nextZ);
    return key;
  };
  const smartart: Record<string, unknown> = { kind };
  if (typeof element.data.layout_urn === "string") smartart.layoutUrn = element.data.layout_urn;
  if (typeof element.data.style === "string") smartart.styleId = element.data.style;
  if (typeof element.data.colors === "string") smartart.colorsId = element.data.colors;
  return [
    {
      op: "put",
      id: element.id,
      kind: "group",
      xywh: element.xywh,
      z: element.z,
      group_id: element.group_id,
      data: { ...kept, smartart, legacy: { kind: element.kind, data: element.data } },
      base_version: element.version,
    } as BoardOp,
    ...smartArtMemberOps(members, smartArtUpgradeView(element), element.id, nextKey),
  ];
}

/**
 * Things made now as the deck's (the board's tools, Insert, Ink to Shape / Text): each new shape, text box, picture or
 * icon put becomes its block by the same rule the upgrade uses, and each new wire a connector -- not the older kind the
 * board would upgrade only when next opened (they were drawn by the older renderer beside the deck's objects until
 * then). Nothing is kept to put back: they never were anything else. With the switches off, the ops are as they came.
 */
export function deckMade(ops: readonly BoardOp[], board: { get(id: string): BoardElement | undefined }): BoardOp[] {
  if (!boardPptObjects() || boardLegacyView()) return [...ops];
  const pictures = boardPictureUpgrade();
  const connectors = boardConnectorUpgrade();
  const made = new Map<string, Extract<BoardOp, { op: "put" }>>();
  for (const op of ops) if (op.op === "put") made.set(op.id, op);
  const kindOf = (id: string) => {
    const put = made.get(id);
    if (put) return put.kind === "shape" || put.kind === "text" || ((put.kind === "image" || put.kind === "icon") && pictures) ? "block" : put.kind;
    return board.get(id)?.kind;
  };
  const rectOf = (id: string) => made.get(id)?.xywh ?? board.get(id)?.xywh;
  return ops.map((op) => {
    if (op.op !== "put") return op;
    if (op.kind === "connector") return connectors ? connectorPutAsBlock(op, (id) => kindOf(id) === "block", rectOf) : op;
    if (op.kind !== "shape" && op.kind !== "text" && !((op.kind === "image" || op.kind === "icon") && pictures)) return op;
    const element = { id: op.id, kind: op.kind, xywh: op.xywh, z: op.z, group_id: op.group_id ?? null, version: 0, data: op.data } as BoardElement;
    const block = upgradedBlock(element);
    if (!block) return op;
    const kept: Record<string, unknown> = {};
    for (const key of ELEMENT_KEYS) if (element.data[key] !== undefined) kept[key] = element.data[key];
    return { ...op, kind: "block", data: { ...kept, ...besideBlock(element), block: block as unknown as Record<string, unknown> } };
  });
}
