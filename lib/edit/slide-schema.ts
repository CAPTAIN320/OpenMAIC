/**
 * SlideContent schema versioning. Slide-surface PRs will iterate the
 * on-disk shape; this module is the single chokepoint for normalizing
 * any incoming SlideContent (API response, snapshot restore, future
 * localStorage restore, PPTX reimport) to the current version.
 *
 * Conventions:
 *   - `migrateSlideContent` is pure (returns a new reference only when
 *     it has to change something) and idempotent (running it twice is
 *     identical to running it once).
 *   - Each schema bump appends a step keyed by the previous version's
 *     number. v1 needed no per-step migration body — just the guarantee that
 *     the field is present. v2 moves saved courses onto Open Sans (see
 *     `migrateSlideFontsToOpenSans`).
 */

import {
  makeScene,
  type InteractiveContent,
  type Scene,
  type SceneContent,
  type SlideContent,
} from '@/lib/types/stage';

export const CURRENT_SLIDE_CONTENT_SCHEMA_VERSION = 2;

/** The font saved courses are moved onto by the v1 -> v2 migration. */
const OPEN_SANS = 'Open Sans';

type Mutable = Record<string, unknown>;

function isRecord(value: unknown): value is Mutable {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

/**
 * v2 element step. Clears any explicit `defaultFontName` (including the one on
 * `shape.text`) so the element inherits the slide theme font, and moves
 * table-cell `style.fontname` overrides onto Open Sans. Returns the same
 * reference when nothing needs to change; never mutates the input.
 */
function migrateElementFonts<T>(element: T): T {
  if (!isRecord(element)) return element;
  let next: Mutable = element;

  if (typeof element.defaultFontName === 'string' && element.defaultFontName !== '') {
    next = { ...next, defaultFontName: '' };
  }

  const text = element.text;
  if (isRecord(text) && typeof text.defaultFontName === 'string' && text.defaultFontName !== '') {
    next = { ...next, text: { ...text, defaultFontName: '' } };
  }

  if (element.type === 'table' && Array.isArray(element.data)) {
    let dataChanged = false;
    const data = element.data.map((row: unknown) => {
      if (!Array.isArray(row)) return row;
      let rowChanged = false;
      const cells = row.map((cell: unknown) => {
        if (!isRecord(cell) || !isRecord(cell.style)) return cell;
        const fontname = cell.style.fontname;
        if (typeof fontname !== 'string' || fontname === '' || fontname === OPEN_SANS) return cell;
        rowChanged = true;
        return { ...cell, style: { ...cell.style, fontname: OPEN_SANS } };
      });
      if (!rowChanged) return row;
      dataChanged = true;
      return cells;
    });
    if (dataChanged) next = { ...next, data };
  }

  return next as T;
}

/**
 * v2 slide step: theme font -> Open Sans (only where a theme object exists; no
 * theme is fabricated) and per-element font overrides cleared. Works on both a
 * full `Slide` and a theme-less whiteboard slide. Returns the same reference
 * when nothing changes.
 */
function migrateSlideFontsToOpenSans<T>(slide: T): T {
  if (!isRecord(slide)) return slide;
  let next: Mutable = slide;

  if (isRecord(slide.theme) && slide.theme.fontName !== OPEN_SANS) {
    next = { ...next, theme: { ...slide.theme, fontName: OPEN_SANS } };
  }

  if (Array.isArray(slide.elements)) {
    let changed = false;
    const elements = slide.elements.map((element: unknown) => {
      const migrated = migrateElementFonts(element);
      if (migrated !== element) changed = true;
      return migrated;
    });
    if (changed) next = { ...next, elements };
  }

  return next as T;
}

function needsMigration(content: SlideContent): boolean {
  return (
    content.schemaVersion === undefined ||
    content.schemaVersion < CURRENT_SLIDE_CONTENT_SCHEMA_VERSION
  );
}

export function migrateSlideContent(content: SlideContent): SlideContent {
  // Forward-compatibility: if a future client has written content with a
  // newer schemaVersion than we know about, return it untouched rather than
  // silently downgrading. The slide may not render correctly here, but its
  // on-disk shape stays intact for the next compatible client.
  if (!needsMigration(content)) {
    return content;
  }
  // Legacy data (no schemaVersion) and any older intermediate versions
  // fall through here. As schema versions accumulate, walk versions in
  // order and apply each step's body before stamping the final version.
  let canvas = content.canvas;
  // v1 -> v2: existing courses render in Open Sans.
  if (content.schemaVersion === undefined || content.schemaVersion < 2) {
    canvas = migrateSlideFontsToOpenSans(canvas);
  }
  return {
    ...content,
    canvas,
    schemaVersion: CURRENT_SLIDE_CONTENT_SCHEMA_VERSION,
  };
}

/**
 * InteractiveContent migration. The legacy widget-actions pipeline persisted a
 * `teacherActions` authoring layer alongside the materialized `actions` stream;
 * that field is now dead (playback reads only `scene.actions`). Legacy documents
 * carry it in two places — at the top level and nested inside `widgetConfig`
 * (every WidgetConfig variant used to declare it) — so drop both on load. Pure +
 * idempotent: returns the same reference when there's nothing to drop. No
 * schemaVersion is needed yet — the sole change is removing an inert field,
 * which is naturally idempotent.
 */
export function migrateInteractiveContent(content: InteractiveContent): InteractiveContent {
  const legacy = content as InteractiveContent & {
    teacherActions?: unknown;
    widgetConfig?: Record<string, unknown> & { teacherActions?: unknown };
  };
  const hasTop = 'teacherActions' in legacy;
  const hasNested = legacy.widgetConfig != null && 'teacherActions' in legacy.widgetConfig;
  if (!hasTop && !hasNested) {
    return content;
  }
  const { teacherActions: _top, widgetConfig, ...rest } = legacy;
  const next = rest as InteractiveContent & { widgetConfig?: Record<string, unknown> };
  if (widgetConfig !== undefined) {
    if (hasNested) {
      const { teacherActions: _nested, ...widgetRest } = widgetConfig;
      next.widgetConfig = widgetRest;
    } else {
      next.widgetConfig = widgetConfig;
    }
  }
  return next;
}

/**
 * Top-level scene migrator — dispatches by scene-content type. SlideContent is
 * versioned; InteractiveContent drops its legacy `teacherActions` field; other
 * content types pass through. Future surfaces declare their own migrators and
 * wire them in here.
 */
export function migrateScene(scene: Scene): Scene {
  const migratedContent = migrateSceneContent(scene.content);
  if (migratedContent === scene.content) {
    return scene;
  }
  // Scene-level whiteboards belong to a slide scene; they carry no version of
  // their own, so they ride the slide's v2 step (the only time the content
  // changes here) and are migrated in lockstep with it.
  if (scene.content.type === 'slide' && Array.isArray(scene.whiteboards)) {
    const whiteboards = scene.whiteboards.map(migrateSlideFontsToOpenSans);
    const whiteboardsChanged = whiteboards.some((w, i) => w !== scene.whiteboards?.[i]);
    return makeScene(whiteboardsChanged ? { ...scene, whiteboards } : scene, migratedContent);
  }
  return makeScene(scene, migratedContent);
}

function migrateSceneContent(content: SceneContent): SceneContent {
  if (content.type === 'slide') {
    return migrateSlideContent(content);
  }
  if (content.type === 'interactive') {
    return migrateInteractiveContent(content);
  }
  return content;
}
