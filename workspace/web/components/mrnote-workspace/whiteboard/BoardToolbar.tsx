"use client";





/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import type { ReactNode } from "react";
import { useTranslations } from "next-intl";

import { SHAPE_TYPES, STICKY_COLORS, type BoardShapeType } from "@/lib/mrnote-workspace/whiteboard/model";

import styles from "./whiteboard.module.css";

import type { BoardTool } from "@/lib/mrnote-workspace/whiteboard/events";

export type { BoardTool };

interface Props {
  /** The canvas's dock holds the tools (CONTRACTS §16): this bar shows what applies to the selection only. */
  contextOnly?: boolean;
  /** Coming or going (lib/use-menu-presence): the shared menu motion. */
  motionState?: "open" | "closed";
  /** Where it stands: centred on this x, its foot this far from the window's bottom (above the creating dock). */
  anchor?: { left: number; offset: number; bottom: number } | null;
  tool: BoardTool;
  shapeType: BoardShapeType;
  editable: boolean;
  hasSelection: boolean;
  /** One connector is selected: its own line, ends and words stand where the fill colours would (ConnectorBar). */
  connector?: ReactNode;
  canUndo: boolean;
  canRedo: boolean;
  onTool(tool: BoardTool): void;
  onInsert(): void;
  onGroup(): void;
  onShapeType(type: BoardShapeType): void;
  /** Whether anything selected takes a colour (unset: any selection does). */
  canColor?: boolean;
  onColor(fill: string): void;
  onDelete(): void;
  onUndo(): void;
  onRedo(): void;
  onFront(): void;
  onBack(): void;
  onClose(): void;
}

const ICONS: Record<string, string> = {
  select: "M6 3l12 9-5.5 1 3 6-2.5 1-3-6L6 18z",
  sticky: "M5 4h14v10l-5 6H5z M14 20v-6h5",
  undo: "M9 7L4 12l5 5 M4 12h10a6 6 0 0 1 0 12",
  redo: "M15 7l5 5-5 5 M20 12H10a6 6 0 0 0 0 12",
  delete: "M5 7h14 M9 7V4h6v3 M7 7l1 13h8l1-13",
  front: "M8 8h12v12H8z M4 4h12v2 M4 4v12h2",
  back: "M4 4h12v12H4z M18 8h2v12H8v-2",
  close: "M6 6l12 12 M18 6L6 18",
  connector: "M5 19L19 5 M19 5h-6 M19 5v6",
  pen: "M4 20l4-1 11-11-3-3L5 16z M14 6l3 3",
  eraser: "M8 20h12 M4 16l9-9 6 6-7 7H8z",
  group: "M4 4h7v7H4z M13 13h7v7h-7z M3 3h18v18H3z",
  insert: "M4 5h10v10H4z M17 9v8H9 M18 3v5 M15.5 5.5h5",
};

const SHAPE_ICONS: Record<BoardShapeType, string> = {
  rect: "M4 6h16v12H4z",
  round_rect: "M7 6h10a3 3 0 0 1 3 3v6a3 3 0 0 1-3 3H7a3 3 0 0 1-3-3V9a3 3 0 0 1 3-3z",
  ellipse: "M12 6c4.4 0 8 2.7 8 6s-3.6 6-8 6-8-2.7-8-6 3.6-6 8-6z",
  diamond: "M12 4l8 8-8 8-8-8z",
  triangle: "M12 5l8 14H4z",
};

function Icon({ d }: { d: string }) {
  return (
    <svg viewBox="0 0 24 24" width="20" height="20" aria-hidden="true" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round">
      <path d={d} />
    </svg>
  );
}

export function BoardToolbar(props: Props) {
  const t = useTranslations("console-notebooks");
  const k = (key: string) => t(`mrnoteWorkspace.whiteboard.${key}`);
  const command = (id: string, label: string, onClick: () => void, options: { pressed?: boolean; disabled?: boolean; shortcut?: string; icon?: string } = {}) => (
    <button
      key={id}
      type="button"
      className={styles.command}
      aria-label={label}
      title={options.shortcut ? `${label} (${options.shortcut})` : label}
      aria-pressed={options.pressed}
      aria-keyshortcuts={options.shortcut}
      disabled={options.disabled}
      onClick={onClick}
      data-testid={`whiteboard-${id}`}
    >
      <Icon d={options.icon ?? ICONS[id] ?? ""} />
    </button>
  );
  return (
    <div className={styles.toolbar} role="toolbar" aria-label={k("toolbar")} data-whiteboard-toolbar="" data-context-only={props.contextOnly ? "" : undefined} data-motion={props.motionState} style={props.anchor ? { left: props.anchor.left, bottom: props.anchor.bottom, transform: `translateX(calc(-50% + ${props.anchor.offset}px))` } : undefined}>
      {!props.editable ? <span className={styles.readOnly}>{k("readOnly")}</span> : null}
      {props.editable && !props.contextOnly ? (
        <>
          {command("select", k("tool.select"), () => props.onTool("select"), { pressed: props.tool === "select", shortcut: "V" })}
          {command("sticky", k("tool.sticky"), () => props.onTool("sticky"), { pressed: props.tool === "sticky", shortcut: "N" })}
          {SHAPE_TYPES.map((type) =>
            command(`shape-${type}`, k(`shape.${type}`), () => props.onShapeType(type), {
              pressed: props.tool === "shape" && props.shapeType === type,
              shortcut: type === "rect" ? "R" : undefined,
              icon: SHAPE_ICONS[type],
            }),
          )}
          {command("connector", k("tool.connector"), () => props.onTool("connector"), { pressed: props.tool === "connector", shortcut: "C" })}
          {command("pen", k("tool.pen"), () => props.onTool("pen"), { pressed: props.tool === "pen", shortcut: "P" })}
          {command("eraser", k("tool.eraser"), () => props.onTool("eraser"), { pressed: props.tool === "eraser", shortcut: "E" })}
          {command("insert", k("tool.insert"), props.onInsert, { shortcut: "/" })}
          <span className={styles.separator} aria-hidden="true" />
        </>
      ) : null}
      {props.editable ? (
        <>
          {props.connector ?? (
          <span className={styles.swatches} role="group" aria-label={k("color")}>
            {STICKY_COLORS.map((color) => (
              <button
                key={color}
                type="button"
                className={styles.swatch}
                style={{ background: color }}
                aria-label={`${k("color")} ${color}`}
                title={k("color")}
                disabled={!props.hasSelection || props.canColor === false}
                onClick={() => props.onColor(color)}
              />
            ))}
          </span>
          )}
          <span className={styles.separator} aria-hidden="true" />
          {command("group", k("group"), props.onGroup, { disabled: !props.hasSelection, shortcut: "Control+G" })}
          {command("front", k("front"), props.onFront, { disabled: !props.hasSelection })}
          {command("back", k("back"), props.onBack, { disabled: !props.hasSelection })}
          {command("delete", k("delete"), props.onDelete, { disabled: !props.hasSelection, shortcut: "Delete" })}
          <span className={styles.separator} aria-hidden="true" />
          {command("undo", k("undo"), props.onUndo, { disabled: !props.canUndo, shortcut: "Control+Z" })}
          {command("redo", k("redo"), props.onRedo, { disabled: !props.canRedo, shortcut: "Control+Shift+Z" })}
        </>
      ) : null}
      {props.contextOnly ? null : (
        <>
          <span className={styles.separator} aria-hidden="true" />
          {command("close", k("toggleClose"), props.onClose)}
        </>
      )}
    </div>
  );
}
