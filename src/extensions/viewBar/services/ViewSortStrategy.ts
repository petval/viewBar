import { IViewItem, SortMode } from '../models/IViewBarModels';

/**
 * Sorts views according to the active sort strategy.
 * Phase 1 uses SharePoint's natural order ('default'); Phase 2 plugs in session-storage
 * usage ordering ('mostUsed') and an alphabetical toggle ('alphabetical') here.
 */
export function sortViews(
  views: readonly IViewItem[],
  mode: SortMode,
  _listId: string
): IViewItem[] {
  const copy: IViewItem[] = views.slice();

  if (mode === 'alphabetical') {
    copy.sort((a: IViewItem, b: IViewItem): number => a.title.localeCompare(b.title));
  }

  return copy;
}
