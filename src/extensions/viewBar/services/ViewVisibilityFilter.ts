import { Constants } from '../constants/Constants';
import { IRawSpView } from '../models/IViewBarModels';

function extractFileName(serverRelativeUrl: string): string {
  const normalized: string = (serverRelativeUrl || '').trim().toLowerCase();
  const queryStart: number = normalized.indexOf('?');
  const pathWithoutQuery: string = queryStart >= 0 ? normalized.slice(0, queryStart) : normalized;
  const lastSlash: number = pathWithoutQuery.lastIndexOf('/');
  return lastSlash >= 0 ? pathWithoutQuery.slice(lastSlash + 1) : pathWithoutQuery;
}

/**
 * Filters raw SharePoint views for display in ViewBar.
 * Personal views and internal SharePoint plumbing views are always excluded;
 * Hidden views are retained only for Site Collection Admins and privileged SharePoint groups.
 */
export function filterVisibleViews(
  rawViews: readonly IRawSpView[],
  canSeeHiddenViews: boolean
): IRawSpView[] {
  const visible: IRawSpView[] = [];

  for (let i: number = 0; i < rawViews.length; i++) {
    const view: IRawSpView = rawViews[i];

    if (view.PersonalView) {
      continue;
    }

    if (!view.Title || view.Title.trim().length === 0) {
      continue;
    }

    const fileName: string = extractFileName(view.ServerRelativeUrl);
    if (Constants.SYSTEM_HIDDEN_VIEW_FILE_NAMES.indexOf(fileName) !== -1) {
      continue;
    }

    if (view.Hidden && !canSeeHiddenViews) {
      continue;
    }

    visible.push(view);
  }

  return visible;
}
