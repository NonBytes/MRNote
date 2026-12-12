/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import type { PresentationTextBlock } from "@mrnote/core/web/components/console/editor/native-document/documentCommands.ts";
import { resolveSlideMaster, type SlideMaster } from "@mrnote/core/web/lib/presentation-master.ts";
import { nativeLayoutStyleUnderTheme } from "@mrnote/core/web/lib/presentation-native-theme-follow.ts";
import { presentationBlockText3d, presentationBlockWithText3d } from "@mrnote/core/web/lib/presentation-run-text-paint.ts";
import {
  presentationEditableText,
  selectedTextRange,
  textBlockWithFormattingCleared,
  type LiveTextSelection,
} from "@mrnote/core/web/lib/presentation-text-buttons.ts";
import type { DeckTheme } from "@mrnote/core/web/lib/presentation-theme.ts";

export interface PresentationDeckLook {
  readonly slide: unknown;
  readonly theme: DeckTheme | undefined;
  readonly masters: readonly SlideMaster[] | null | undefined;
}

/** `block` with its list levels' colour and fonts as the deck's theme and the slide's master give them now. */
function withLevelStylesUnderTheme(block: PresentationTextBlock, deck: PresentationDeckLook): PresentationTextBlock {
  const ladder = block.source?.nativeLevelStyles;
  if (!Array.isArray(ladder)) return block;
  const master = resolveSlideMaster(deck.slide as Parameters<typeof resolveSlideMaster>[0], deck.masters as SlideMaster[] | undefined);
  const themed = ladder.map((level) =>
    level && typeof level === "object"
      ? nativeLayoutStyleUnderTheme(level as Record<string, unknown>, block, deck.slide, deck.theme, master)
      : level,
  );
  return { ...block, source: { ...block.source, nativeLevelStyles: themed } };
}

/** The box after Clear All Formatting on `selection` (null: all of it); null when nothing changes. */
export function presentationTextBlockCleared(
  block: PresentationTextBlock,
  selection: LiveTextSelection,
  deck: PresentationDeckLook,
): PresentationTextBlock | null {
  const cleared = textBlockWithFormattingCleared(withLevelStylesUnderTheme(block, deck), selection);
  if (!cleared) return null;
  // The levels the page holds are the ones its file was read with.
  const next = { ...cleared } as PresentationTextBlock;
  if (block.source === undefined) delete next.source;
  else next.source = block.source;
  const text = presentationEditableText(block) ?? "";
  const [from, to] = selectedTextRange(block.id, text, selection);
  const text3d = from > 0 || to < text.length ? presentationBlockText3d(block) : undefined;
  return text3d ? presentationBlockWithText3d(next, text3d) : next;
}
