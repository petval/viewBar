import { Constants } from '../constants/Constants';
import {
  IActiveListLocation,
  IListDetectionContext,
  IViewBarApplicationCustomizerProperties,
  IViewItem
} from '../models/IViewBarModels';

const FORM_PAGE_REGEX: RegExp = /\/(dispform|editform|newform|upload)\.aspx$/i;
const LAYOUTS_PATH_FRAGMENT: string = '/_layouts/15/';

/**
 * Normalizes a SharePoint GUID string by trimming, stripping curly braces, and lowercasing.
 */
export function normalizeGuid(guid?: string): string | undefined {
  if (!guid) {
    return undefined;
  }

  const trimmed: string = guid.trim().replace(/^\{+|\}+$/g, '').toLowerCase();
  return trimmed.length > 0 ? trimmed : undefined;
}

/**
 * Safely decodes URI components without throwing on malformed percent sequences.
 */
export function safeDecodeUriComponent(value: string): string {
  try {
    return decodeURIComponent(value);
  } catch {
    return value;
  }
}

/**
 * Normalizes a server-relative path with a single leading slash and no trailing slash (except '/').
 */
export function normalizeServerRelativePath(path: string): string {
  const decoded: string = safeDecodeUriComponent(path).trim();
  if (!decoded) {
    return '/';
  }

  const withLeadingSlash: string = decoded.charAt(0) === '/' ? decoded : `/${decoded}`;
  if (withLeadingSlash.length > 1 && withLeadingSlash.charAt(withLeadingSlash.length - 1) === '/') {
    return withLeadingSlash.slice(0, -1);
  }

  return withLeadingSlash;
}

/**
 * Extracts the internal list or document library URL segment from its server-relative URL.
 * Example: '/sites/app/Lists/scOrders' -> 'scOrders'; '/sites/app/scContracts' -> 'scContracts'.
 */
export function extractListInternalUrlName(
  webServerRelativeUrl: string,
  listServerRelativeUrl: string
): string {
  const normalizedWeb: string = normalizeServerRelativePath(webServerRelativeUrl);
  const normalizedList: string = normalizeServerRelativePath(listServerRelativeUrl);

  let relativePart: string = normalizedList;
  if (normalizedWeb !== '/' && normalizedList.toLowerCase().indexOf(normalizedWeb.toLowerCase() + '/') === 0) {
    relativePart = normalizedList.slice(normalizedWeb.length);
  } else if (normalizedWeb !== '/' && normalizedList.toLowerCase() === normalizedWeb.toLowerCase()) {
    relativePart = '';
  }

  const trimmedRelative: string = relativePart.replace(/^\/+/, '');
  const withoutListsPrefix: string = trimmedRelative.toLowerCase().indexOf('lists/') === 0
    ? trimmedRelative.slice('lists/'.length)
    : trimmedRelative;

  const firstSlashIndex: number = withoutListsPrefix.indexOf('/');
  return firstSlashIndex >= 0 ? withoutListsPrefix.slice(0, firstSlashIndex) : withoutListsPrefix;
}

function mergeNormalizedStrings(
  staticValues: readonly string[],
  propertyValues?: readonly string[]
): string[] {
  const merged: string[] = [];
  const addItems = (items?: readonly string[]): void => {
    if (!items) {
      return;
    }
    for (let i: number = 0; i < items.length; i++) {
      const normalized: string = items[i].trim().toLowerCase();
      if (normalized.length > 0 && merged.indexOf(normalized) === -1) {
        merged.push(normalized);
      }
    }
  };

  addItems(staticValues);
  addItems(propertyValues);
  return merged;
}

/**
 * Determines whether ViewBar is enabled for a list/library based on Constants and customizer properties.
 */
export function isListAllowed(
  listInternalUrlName: string,
  properties?: IViewBarApplicationCustomizerProperties
): boolean {
  const normalizedName: string = listInternalUrlName.trim().toLowerCase();
  if (!normalizedName) {
    return false;
  }

  const excluded: string[] = mergeNormalizedStrings(Constants.EXCLUDED_LIST_NAMES, properties?.excludedLists);
  if (excluded.indexOf(normalizedName) !== -1) {
    return false;
  }

  if (properties?.allowAllLists === true) {
    return true;
  }

  const included: string[] = mergeNormalizedStrings(Constants.INCLUDED_LIST_NAMES, properties?.includedLists);
  if (included.indexOf(normalizedName) !== -1) {
    return true;
  }

  for (let i: number = 0; i < Constants.ALLOWED_LIST_URL_PREFIXES.length; i++) {
    const prefix: string = Constants.ALLOWED_LIST_URL_PREFIXES[i].trim().toLowerCase();
    if (prefix.length > 0 && normalizedName.indexOf(prefix) === 0) {
      return true;
    }
  }

  return false;
}

/**
 * Evaluates whether the current SharePoint page represents an eligible list or library view.
 * Returns undefined on rendered site pages, item forms, layouts pages, or excluded lists.
 */
export function resolveActiveListLocation(
  ctx: IListDetectionContext,
  properties: IViewBarApplicationCustomizerProperties | undefined,
  currentUrl: URL
): IActiveListLocation | undefined {
  if (!ctx.list || !ctx.list.id || !ctx.list.serverRelativeUrl) {
    return undefined;
  }

  if (ctx.hasListItem) {
    return undefined;
  }

  const normalizedListId: string | undefined = normalizeGuid(ctx.list.id);
  if (!normalizedListId) {
    return undefined;
  }

  const currentPathname: string = normalizeServerRelativePath(currentUrl.pathname);
  const lowerPathname: string = currentPathname.toLowerCase();

  if (lowerPathname.indexOf(LAYOUTS_PATH_FRAGMENT) !== -1 || FORM_PAGE_REGEX.test(lowerPathname)) {
    return undefined;
  }

  const normalizedListUrl: string = normalizeServerRelativePath(ctx.list.serverRelativeUrl);
  const lowerListUrl: string = normalizedListUrl.toLowerCase();
  const isSitePagesLibrary: boolean =
    lowerListUrl.length >= '/sitepages'.length &&
    lowerListUrl.slice(-'/sitepages'.length) === '/sitepages';

  if (isSitePagesLibrary && lowerPathname.indexOf('/sitepages/forms/') === -1) {
    return undefined;
  }

  const listInternalUrlName: string = extractListInternalUrlName(ctx.webServerRelativeUrl, normalizedListUrl);
  if (!isListAllowed(listInternalUrlName, properties)) {
    return undefined;
  }

  const rawFolderParam: string | undefined =
    currentUrl.searchParams.get('id') || currentUrl.searchParams.get('RootFolder') || undefined;
  let currentFolderUrl: string | undefined;

  if (rawFolderParam) {
    const normalizedFolder: string = normalizeServerRelativePath(rawFolderParam);
    const lowerFolder: string = normalizedFolder.toLowerCase();
    if (lowerFolder.indexOf(lowerListUrl + '/') === 0 && lowerFolder.length > lowerListUrl.length + 1) {
      currentFolderUrl = normalizedFolder;
    }
  }

  const activeViewId: string | undefined = normalizeGuid(currentUrl.searchParams.get('viewid') || undefined);

  return {
    listId: normalizedListId,
    listTitle: ctx.list.title,
    listServerRelativeUrl: normalizedListUrl,
    listInternalUrlName,
    currentFolderUrl,
    activeViewId,
    currentPathname
  };
}

/**
 * Returns true when a SharePoint SP.ViewScope flattens folders (Recursive = 1, RecursiveAll = 2).
 */
export function isRecursiveScope(scope: number): boolean {
  return scope === 1 || scope === 2;
}

/**
 * Builds the target URL for a view pill, preserving the active subfolder for non-recursive views.
 */
export function buildViewNavigationUrl(
  view: Pick<IViewItem, 'id' | 'serverRelativeUrl' | 'scope'>,
  location: Pick<IActiveListLocation, 'currentFolderUrl'>
): string {
  if (location.currentFolderUrl && !isRecursiveScope(view.scope)) {
    return `${view.serverRelativeUrl}?id=${encodeURIComponent(location.currentFolderUrl)}&viewid=${encodeURIComponent(view.id)}`;
  }

  return view.serverRelativeUrl;
}

/**
 * Determines which view should be highlighted as active based on viewid query param, URL path, or default view.
 */
export function resolveActiveViewId(
  views: readonly IViewItem[],
  location: IActiveListLocation
): string | undefined {
  if (views.length === 0) {
    return undefined;
  }

  if (location.activeViewId) {
    for (let i: number = 0; i < views.length; i++) {
      if (views[i].id === location.activeViewId) {
        return views[i].id;
      }
    }
  }

  const targetPath: string = location.currentPathname.toLowerCase();
  for (let i: number = 0; i < views.length; i++) {
    const viewPath: string = normalizeServerRelativePath(views[i].serverRelativeUrl).toLowerCase();
    if (viewPath === targetPath) {
      return views[i].id;
    }
  }

  for (let i: number = 0; i < views.length; i++) {
    if (views[i].defaultView) {
      return views[i].id;
    }
  }

  return views[0].id;
}
