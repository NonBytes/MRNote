"use client";












/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useEffect, useMemo, useRef, useState } from "react";
import { useClosingSurface } from "@/lib/use-menu-presence";
import { createPortal } from "react-dom";

import { sidebarOverlayHost } from "@/lib/mrnote-workspace/workspace/overlay-host";
import { useLocale, useTranslations } from "next-intl";

import { PageTypeArtwork } from "@/components/notebook/PageTypeArtwork";
import {
  BarChart3,
  PanelsTopLeft,
  Copy,
  ExternalLink,
  Folder,
  FolderInput,
  Globe,
  Link2,
  Pencil,
  RotateCcw,
  Search,
  Star,
  Trash2,
  Unlink,
  X,
  Zap,
} from "@/components/office-ribbon/icons/houseIcons";
import PointerContextMenu, { type PointerContextMenuEntry } from "@/components/ui/PointerContextMenu";
import ConfirmDialog from "@/components/ui/ConfirmDialog";
import { Select } from "@/components/ui/FieldControls";
import { fuzzyRank } from "@/lib/workspace-objects/fuzzy";
import { deleteForever, listTrash, previewTrashed, restoreFromTrash, type TrashItem } from "@/lib/mrnote-workspace/workspace/page-actions";

import { DeletedRows } from "@/components/databases/DeletedRows";
import { DeletedAgents } from "@/components/mrnote-workspace/agents/DeletedAgents";
import styles from "./WorkspaceTreeMenus.module.css";
import type { WorkspaceSidebarPage } from "./WorkspaceSidebar";

export interface PageMenuActions {
  readonly favorite: boolean;
  readonly canEdit: boolean;
  readonly toggleFavorite: () => void;
  readonly duplicate: () => void;
  readonly copyLink: () => void;
  readonly rename: () => void;
  readonly moveTo: () => void;
  /** Into one of the notebook's folders (drawn at the head of "Private"): only when there is one. */
  readonly moveToFolder?: () => void;
  readonly trash: () => void;
  readonly openInNewTab: () => void;
  readonly openInWindow: () => void;
  /** A database page's automations and buttons (SPEC §5). */
  readonly automations?: () => void;
   
  readonly analytics?: () => void;
  /** Publish as a web page (its link copied): the `/` menu's "action" item's home (CONTRACTS 11.3). */
  readonly publish?: () => void;
  /** Stop publishing: offered once the page is known to be published. */
  readonly unpublish?: () => void;
}

 
export function PageMenu({
  page,
  editedBy,
  at,
  actions,
  onClose,
}: {
  readonly page: WorkspaceSidebarPage & { readonly last_edited_at?: string };
   
  readonly editedBy?: { readonly name: string; readonly at: string | null };
  readonly at: { x: number; y: number };
  readonly actions: PageMenuActions;
  readonly onClose: () => void;
}) {
  const t = useTranslations("console-notebooks");
  const locale = useLocale();
  const edited = editedBy?.at || page.last_edited_at || page.updated_at;
  const when = edited ? new Intl.DateTimeFormat(locale, { dateStyle: "medium", timeStyle: "short" }).format(new Date(edited)) : null;
  const heading = when
    ? editedBy?.name
      ? t("mrnoteWorkspace.workspace.menu.editedBy", { name: editedBy.name, when })
      : t("mrnoteWorkspace.workspace.menu.edited", { when })
    : undefined;
  const icon = (glyph: typeof Star) => {
    const Glyph = glyph;
    return <Glyph size={16} strokeWidth={1.8} aria-hidden="true" />;
  };
  const entries: PointerContextMenuEntry[] = [
    {
      id: "favorite",
      label: t(actions.favorite ? "mrnoteWorkspace.workspace.favorite.remove" : "mrnoteWorkspace.workspace.favorite.add"),
      icon: icon(Star),
      onSelect: actions.toggleFavorite,
      testId: "workspace-page-menu-favorite",
    },
    { id: "sep-1", separator: true },
    { id: "duplicate", label: t("mrnoteWorkspace.workspace.menu.duplicate"), icon: icon(Copy), onSelect: actions.duplicate, disabled: !actions.canEdit, testId: "workspace-page-menu-duplicate" },
    { id: "copy-link", label: t("mrnoteWorkspace.workspace.menu.copyLink"), icon: icon(Link2), onSelect: actions.copyLink, testId: "workspace-page-menu-copy-link" },
    ...(actions.analytics ? [{ id: "analytics", label: t("mrnoteWorkspace.workspace.analytics.title"), icon: icon(BarChart3), onSelect: actions.analytics, disabled: !actions.canEdit, testId: "workspace-page-menu-analytics" }] : []),
    ...(actions.publish
      ? [{ id: "publish", label: t("mrnoteWorkspace.publish.title"), icon: icon(Globe), onSelect: actions.publish, disabled: !actions.canEdit, testId: "workspace-page-menu-publish" }]
      : []),
    ...(actions.unpublish
      ? [{ id: "unpublish", label: t("mrnoteWorkspace.publish.unpublish"), icon: icon(Unlink), onSelect: actions.unpublish, disabled: !actions.canEdit, testId: "workspace-page-menu-unpublish" }]
      : []),
    { id: "rename", label: t("mrnoteWorkspace.workspace.menu.rename"), icon: icon(Pencil), shortcut: "F2", onSelect: actions.rename, disabled: !actions.canEdit, testId: "workspace-page-menu-rename" },
    { id: "move", label: t("mrnoteWorkspace.workspace.menu.moveTo"), icon: icon(FolderInput), onSelect: actions.moveTo, disabled: !actions.canEdit, testId: "workspace-page-menu-move" },
    ...(actions.moveToFolder
      ? [{ id: "move-folder", label: t("sidebar.moveToFolder"), icon: icon(Folder), onSelect: actions.moveToFolder, disabled: !actions.canEdit, testId: "workspace-page-menu-move-folder" }]
      : []),
    { id: "trash", label: t("mrnoteWorkspace.workspace.menu.trash"), icon: icon(Trash2), onSelect: actions.trash, disabled: !actions.canEdit, danger: true, testId: "workspace-page-menu-trash" },
    { id: "sep-2", separator: true },
    { id: "new-tab", label: t("mrnoteWorkspace.workspace.menu.newTab"), icon: icon(ExternalLink), onSelect: actions.openInNewTab, testId: "workspace-page-menu-new-tab" },
    { id: "window", label: t("mrnoteWorkspace.workspace.menu.window"), icon: icon(PanelsTopLeft), onSelect: actions.openInWindow, testId: "workspace-page-menu-window" },
    ...(actions.automations
      ? [
          { id: "sep-3", separator: true as const },
          { id: "automations", label: t("mrnoteWorkspace.workspace.menu.automations"), icon: icon(Zap), onSelect: actions.automations, testId: "workspace-page-menu-automations" },
        ]
      : []),
  ];
  return (
    <PointerContextMenu
      x={at.x}
      y={at.y}
      label={page.title || t("common.untitled")}
      heading={heading}
      entries={entries}
      onClose={onClose}
      testId="workspace-page-menu"
    />
  );
}

/** "Move to…": a searchable list of the notebook's pages; the chosen one takes the page inside it. */
export function MoveToPicker<P extends WorkspaceSidebarPage>({
  page,
  pages,
  onChoose,
  onClose,
}: {
  readonly page: P;
  readonly pages: readonly P[];
  readonly onChoose: (targetId: string | null) => void;
  readonly onClose: () => void;
}) {
  const t = useTranslations("console-notebooks");
  // the shared dialog motion: it leaves the way it arrived (lib/use-menu-presence)
  const { state: motion, close } = useClosingSurface(onClose);
  const [query, setQuery] = useState("");
  const inputRef = useRef<HTMLInputElement | null>(null);
  useEffect(() => inputRef.current?.focus(), []);
  // the page itself and everything under it are no place to move it to
  const blocked = useMemo(() => {
    const out = new Set([page.id]);
    let grew = true;
    while (grew) {
      grew = false;
      for (const entry of pages) {
        if (entry.parent_page_id && out.has(entry.parent_page_id) && !out.has(entry.id)) {
          out.add(entry.id);
          grew = true;
        }
      }
    }
    return out;
  }, [page.id, pages]);
  const candidates = useMemo(() => {
    const open = pages.filter((entry) => !blocked.has(entry.id) && !entry.pending);
    return (query.trim() ? fuzzyRank(open, query, (entry) => ({ label: entry.title || "" })) : open).slice(0, 50);
  }, [blocked, pages, query]);
  // a portal: the sidebar card is a containing block for fixed layers (it would hold this one inside it);
  // into the themed root, which keeps the console tokens
  return createPortal(
    <div className={styles.layer} data-state={motion} role="presentation" onPointerDown={(event) => event.target === event.currentTarget && close()}>
      <div className={styles.dialog} data-state={motion} role="dialog" aria-modal="true" aria-label={t("mrnoteWorkspace.workspace.menu.moveTo")} data-testid="workspace-move-to">
        <div className={styles.field}>
          <Search size={15} strokeWidth={1.8} aria-hidden="true" />
          <input
            ref={inputRef}
            value={query}
            maxLength={200}
            placeholder={t("mrnoteWorkspace.workspace.move.placeholder")}
            aria-label={t("mrnoteWorkspace.workspace.move.placeholder")}
            onChange={(event) => setQuery(event.target.value)}
            onKeyDown={(event) => event.key === "Escape" && close()}
          />
        </div>
        <ul className={styles.list}>
          {page.parent_page_id ? (
            <li>
              <button type="button" className={styles.item} onClick={() => onChoose(null)} data-testid="workspace-move-to-top">
                <span className={styles.itemTitle}>{t("mrnoteWorkspace.workspace.move.top")}</span>
              </button>
            </li>
          ) : null}
          {candidates.map((entry) => (
            <li key={entry.id}>
              <button type="button" className={styles.item} onClick={() => onChoose(entry.id)} data-testid="workspace-move-to-page">
                <PageTypeArtwork pageType={entry.page_type} variant={entry.page_variant} className={styles.itemArt} />
                <span className={styles.itemTitle}>{entry.title || t("common.untitled")}</span>
              </button>
            </li>
          ))}
        </ul>
      </div>
    </div>,
    sidebarOverlayHost() ?? document.body,
  );
}

/** The Trash: search, restore, delete forever (asked first). */
export function TrashPanel({
  notebookId,
  onClose,
  onRestored,
}: {
  readonly notebookId: string;
  readonly onClose: () => void;
  readonly onRestored?: (pageId: string) => void;
}) {
  const t = useTranslations("console-notebooks");
  // the shared dialog motion: it leaves the way it arrived (lib/use-menu-presence)
  const { state: motion, close } = useClosingSurface(onClose);
  const locale = useLocale();
  const [query, setQuery] = useState("");
  const [items, setItems] = useState<TrashItem[] | null>(null);
  const [confirm, setConfirm] = useState<TrashItem | null>(null);
  const confirmOpenRef = useRef(false);
  useEffect(() => { confirmOpenRef.current = confirm !== null; }, [confirm]);
  const previewOpenRef = useRef(false);
  
  const [previewing, setPreviewing] = useState<{ item: TrashItem; html: string | null } | null>(null);
  useEffect(() => { previewOpenRef.current = previewing !== null; }, [previewing]);
  const [busy, setBusy] = useState<string | null>(null);
  // Escape closes the panel wherever focus is in it (after a click on a row it is no longer in the search field),
  // as the inbox panel and the sidebar's other surfaces do; the delete confirmation, when open, takes it first,
  // and a key another surface inside handled (defaultPrevented) is left to it
  useEffect(() => {
    const key = (event: KeyboardEvent) => {
      if (event.key !== "Escape" || event.defaultPrevented || confirmOpenRef.current) return;
      // a page opened to read goes back to the Trash's list first
      if (previewOpenRef.current) {
        setPreviewing(null);
        return;
      }
      close();
    };
    document.addEventListener("keydown", key);
    return () => document.removeEventListener("keydown", key);
  }, [close]);
  const [failed, setFailed] = useState(false);
  const openPreview = (item: TrashItem) => {
    setPreviewing({ item, html: null });
    previewTrashed(item.page_id, { noAccess: t("mrnoteWorkspace.workspace.trash.noAccess"), deleted: t("mrnoteWorkspace.workspace.trash.deletedRef") }).then(
      (answer) => setPreviewing((now) => (now?.item.page_id === item.page_id ? { item, html: answer.html } : now)),
      () => {
        setPreviewing(null);
        setFailed(true);
      },
    );
  };
  
  const [deletedBy, setDeletedBy] = useState("anyone");
  const [where, setWhere] = useState("anywhere");
  const trashers = useMemo(() => {
    const named = new Map<string, string>();
    for (const item of items ?? []) if (item.trashed_by) named.set(item.trashed_by, item.trashed_by_name || t("common.untitled"));
    return [...named.entries()].sort((a, b) => a[1].localeCompare(b[1]));
  }, [items, t]);
  const places = useMemo(() => {
    const named = new Map<string, string>();
    for (const item of items ?? []) if (item.parent_page_id) named.set(item.parent_page_id, item.parent_title || t("common.untitled"));
    return [...named.entries()].sort((a, b) => a[1].localeCompare(b[1]));
  }, [items, t]);
  const shown = useMemo(
    () => (items ?? []).filter((item) =>
      (deletedBy === "anyone" || item.trashed_by === deletedBy) &&
      (where === "anywhere" || (where === "top" ? !item.parent_page_id && !item.parent_title : item.parent_page_id === where))),
    [deletedBy, items, where],
  );
  useEffect(() => {
    let live = true;
    const timer = window.setTimeout(() => {
      listTrash(notebookId, query)
        .then((next) => live && setItems(next))
        .catch(() => live && setItems([]));
    }, query ? 180 : 0);
    return () => {
      live = false;
      window.clearTimeout(timer);
    };
  }, [notebookId, query]);
  const run = async (item: TrashItem, action: () => Promise<void>) => {
    setBusy(item.page_id);
    setFailed(false);
    try {
      await action();
      setItems((current) => current?.filter((entry) => entry.page_id !== item.page_id) ?? current);
    } catch {
      setFailed(true);
    } finally {
      setBusy(null);
    }
  };
  const when = new Intl.DateTimeFormat(locale, { dateStyle: "medium" });
  // a portal: the sidebar card is a containing block for fixed layers (it would hold this one inside it);
  // into the themed root, which keeps the console tokens
  return createPortal(
    <div className={styles.layer} data-state={motion} role="presentation" onPointerDown={(event) => event.target === event.currentTarget && close()}>
      <div className={styles.dialog} data-state={motion} data-previewing={previewing ? "" : undefined} role="dialog" aria-modal="true" aria-label={t("mrnoteWorkspace.workspace.trash.title")} data-testid="workspace-trash">
        <div className={styles.head}>
          <strong>{t("mrnoteWorkspace.workspace.trash.title")}</strong>
          <button type="button" className={styles.close} aria-label={t("mrnoteWorkspace.workspace.invite.dismiss")} onClick={close}>
            <X size={14} aria-hidden="true" />
          </button>
        </div>
        {previewing ? (
          <div className={styles.preview} data-testid="workspace-trash-preview">
            <div className={styles.previewHead}>
              <button type="button" className={styles.textLink} onClick={() => setPreviewing(null)} data-testid="workspace-trash-preview-back">
                ← {t("mrnoteWorkspace.workspace.trash.back")}
              </button>
              <strong className={styles.itemTitle}>{previewing.item.title || t("common.untitled")}</strong>
            </div>
            <div className={styles.trashBanner} role="status">
              <span>{t("mrnoteWorkspace.workspace.trash.inTrash")}</span>
              <span className={styles.trashBannerActions}>
                <button type="button" className={styles.bannerButton} disabled={!previewing.item.can_restore || busy === previewing.item.page_id}
                  data-testid="workspace-trash-preview-restore"
                  onClick={() => {
                    const item = previewing.item;
                    void run(item, async () => {
                      await restoreFromTrash(notebookId, item.page_id);
                      setPreviewing(null);
                      onRestored?.(item.page_id);
                    });
                  }}>
                  {t("mrnoteWorkspace.workspace.trash.restore")}
                </button>
                <button type="button" className={styles.bannerButton} data-danger="" disabled={!previewing.item.can_restore || busy === previewing.item.page_id}
                  data-testid="workspace-trash-preview-delete" onClick={() => setConfirm(previewing.item)}>
                  {t("mrnoteWorkspace.workspace.trash.deleteForever")}
                </button>
              </span>
            </div>
            {previewing.html === null ? (
              <div className={styles.loading} aria-busy="true" />
            ) : (
              // the stored page as a published page draws it: no script runs (an empty sandbox), nothing to edit
              <iframe className={styles.previewFrame} sandbox="" srcDoc={previewing.html} title={previewing.item.title || t("common.untitled")}
                referrerPolicy="no-referrer" data-testid="workspace-trash-preview-frame" />
            )}
          </div>
        ) : null}
        <div className={styles.field} hidden={Boolean(previewing)}>
          <Search size={15} strokeWidth={1.8} aria-hidden="true" />
          <input
            value={query}
            maxLength={200}
            placeholder={t("mrnoteWorkspace.workspace.trash.search")}
            aria-label={t("mrnoteWorkspace.workspace.trash.search")}
            onChange={(event) => setQuery(event.target.value)}
            autoFocus
          />
        </div>
        {previewing ? null : items && (trashers.length > 1 || places.length > 0) ? (
          <div className={styles.trashFilters} role="group" aria-label={t("mrnoteWorkspace.workspace.quickFind.filters")}>
            <Select className={styles.trashChip} aria-label={t("mrnoteWorkspace.workspace.trash.deletedBy")} value={deletedBy} data-testid="workspace-trash-deleted-by"
              onChange={(event) => setDeletedBy(event.target.value)}>
              <option value="anyone">{t("mrnoteWorkspace.workspace.trash.deletedBy")}: {t("mrnoteWorkspace.workspace.quickFind.anyone")}</option>
              {trashers.map(([id, name]) => <option key={id} value={id}>{t("mrnoteWorkspace.workspace.trash.deletedBy")}: {name}</option>)}
            </Select>
            <Select className={styles.trashChip} aria-label={t("mrnoteWorkspace.workspace.trash.in")} value={where} data-testid="workspace-trash-in"
              onChange={(event) => setWhere(event.target.value)}>
              <option value="anywhere">{t("mrnoteWorkspace.workspace.trash.in")}: {t("mrnoteWorkspace.workspace.trash.anywhere")}</option>
              <option value="top">{t("mrnoteWorkspace.workspace.trash.in")}: {t("mrnoteWorkspace.workspace.trash.topLevel")}</option>
              {places.map(([id, title]) => <option key={id} value={id}>{t("mrnoteWorkspace.workspace.trash.in")}: {title}</option>)}
            </Select>
          </div>
        ) : null}
        {previewing ? null : items === null ? (
          <div className={styles.loading} aria-busy="true" />
        ) : shown.length === 0 ? (
          <p className={styles.note}>{t("mrnoteWorkspace.workspace.trash.empty")}</p>
        ) : (
          <ul className={styles.list}>
            {shown.map((item) => (
              <li key={item.page_id} className={styles.trashRow} data-testid="workspace-trash-row">
                <PageTypeArtwork pageType={item.page_type} variant={item.page_variant} className={styles.itemArt} />
                <span className={styles.trashText}>
                  <button type="button" className={styles.trashOpen} onClick={() => openPreview(item)} data-testid="workspace-trash-open">
                    <span className={styles.itemTitle}>{item.title || t("common.untitled")}</span>
                  </button>
                  <span className={styles.trashWhere}>
                    {[item.parent_title, item.pages > 1 ? t("mrnoteWorkspace.workspace.trash.withPages", { count: String(item.pages - 1) }) : null, item.trashed_at ? when.format(new Date(item.trashed_at)) : null,
                      item.purge_at ? t("mrnoteWorkspace.workspace.trash.purgeIn", { days: String(Math.max(0, Math.ceil((Date.parse(item.purge_at) - Date.now()) / 86_400_000))) }) : null]
                      .filter(Boolean)
                      .join(" · ")}
                  </span>
                </span>
                <button
                  type="button"
                  className={styles.iconButton}
                  disabled={!item.can_restore || busy === item.page_id}
                  aria-label={t("mrnoteWorkspace.workspace.trash.restore")}
                  title={t("mrnoteWorkspace.workspace.trash.restore")}
                  onClick={() =>
                    void run(item, async () => {
                      await restoreFromTrash(notebookId, item.page_id);
                      onRestored?.(item.page_id);
                    })
                  }
                  data-testid="workspace-trash-restore"
                >
                  <RotateCcw size={14} aria-hidden="true" />
                </button>
                <button
                  type="button"
                  className={styles.iconButton}
                  data-danger=""
                  disabled={!item.can_restore || busy === item.page_id}
                  aria-label={t("mrnoteWorkspace.workspace.trash.deleteForever")}
                  title={t("mrnoteWorkspace.workspace.trash.deleteForever")}
                  onClick={() => setConfirm(item)}
                  data-testid="workspace-trash-delete"
                >
                  <Trash2 size={14} aria-hidden="true" />
                </button>
              </li>
            ))}
          </ul>
        )}
        { }
        {previewing ? null : <DeletedRows notebookId={notebookId} query={query} classes={{ list: styles.list, heading: styles.note, row: styles.trashRow, art: styles.itemArt,
          text: styles.trashText, title: styles.itemTitle, where: styles.trashWhere, button: styles.iconButton }} />}
        { }
        {previewing ? null : <DeletedAgents notebookId={notebookId} query={query} classes={{ list: styles.list, heading: styles.note, row: styles.trashRow, art: styles.itemArt,
          text: styles.trashText, title: styles.itemTitle, where: styles.trashWhere, button: styles.iconButton }} />}
        {failed ? <p className={styles.note} role="alert">{t("mrnoteWorkspace.workspace.trash.failed")}</p> : null}
      </div>
      {confirm ? (
        <ConfirmDialog
          open
          title={t("mrnoteWorkspace.workspace.trash.confirmTitle")}
          body={t("mrnoteWorkspace.workspace.trash.confirmBody", { title: confirm.title || t("common.untitled") })}
          confirmLabel={t("mrnoteWorkspace.workspace.trash.deleteForever")}
          confirmVariant="destructive"
          autoFocusConfirm={false}
          onConfirm={() => {
            const item = confirm;
            setConfirm(null);
            setPreviewing((now) => (now?.item.page_id === item.page_id ? null : now));
            void run(item, () => deleteForever(notebookId, item.page_id));
          }}
          onCancel={() => setConfirm(null)}
        />
      ) : null}
    </div>,
    sidebarOverlayHost() ?? document.body,
  );
}
