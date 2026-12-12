/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import type { ReactNode } from "react";

export interface DockAction {
  id: string;
  /** A 20-24 px single-colour icon (currentColor). */
  icon: ReactNode;
  /** One of the dock's own pictures (DockArtwork's kind) to stand among the creating items instead, at their size
   *  and with their rise on hover; unknown names fall back to `icon` among the actions. */
  art?: string;
  label: string;
  /** What the button opened is showing (a menu, a panel): the bar says so, and keeps its own tooltip off it. */
  open?: boolean;
  /** Pressed (with the button's box on screen). */
  run(anchor: DOMRect): void;
}

let actions: readonly DockAction[] = [];
const listeners = new Set<() => void>();

function changed(next: readonly DockAction[]): void {
  actions = next;
  listeners.forEach((listener) => listener());
}

export function registerDockAction(action: DockAction): () => void {
  changed([...actions.filter((each) => each.id !== action.id), action]);
  return () => {
    if (actions.includes(action)) changed(actions.filter((each) => each !== action));
  };
}

export function dockActions(): readonly DockAction[] {
  return actions;
}

export function subscribeDockActions(listener: () => void): () => void {
  listeners.add(listener);
  return () => listeners.delete(listener);
}
