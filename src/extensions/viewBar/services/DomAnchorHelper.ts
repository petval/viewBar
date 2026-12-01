import { Constants } from '../constants/Constants';

const EXCLUDED_CHROME_SELECTORS: readonly string[] = [
  '#SuiteNavWrapper',
  '#spSiteHeader',
  '[data-automationid="SiteHeader"]',
  '[data-automationid="sp-appBar"]',
  '[role="banner"]',
  '#spLeftNav',
  '[role="navigation"]'
];

const LIST_HEADER_SELECTORS: readonly string[] = [
  '[data-automationid="list-header"]',
  '[data-automationid="ListHeader"]',
  '[data-automationid="listHeader"]',
  '.od-ListHeader',
  '.ms-List-header'
];

const COMMAND_BAR_SELECTORS: readonly string[] = [
  '[data-automationid="commandBar"]',
  '[data-automationid="CommandBar"]',
  '[data-automationid="appCommandBar"]',
  '.od-TopBar-commandBar',
  '.ms-CommandBar',
  '.fui-Toolbar',
  '[role="toolbar"]',
  '[role="menubar"]'
];

const HIGH_CONFIDENCE_COMMAND_BAR_SELECTORS: readonly string[] = [
  '[data-automationid="commandBar"]',
  '[data-automationid="CommandBar"]',
  '[data-automationid="appCommandBar"]',
  '.od-TopBar-commandBar',
  '.ms-CommandBar'
];

const LOWER_VIEW_HEADER_SELECTORS: readonly string[] = [
  '[role="tablist"]',
  '[data-automationid="listTitle"]',
  '[data-automationid="ListTitle"]',
  '[data-automationid="breadcrumb"]'
];

const LOWER_GRID_SELECTORS: readonly string[] = [
  '[role="grid"]',
  '[role="treegrid"]',
  '[data-automationid="DetailsList"]',
  '[data-automationid="list-content"]'
];

/**
 * Returns true when an element resides inside SharePoint site navigation/header chrome or ViewBar itself.
 */
export function isExcludedDomElement(element: Element): boolean {
  for (let i: number = 0; i < EXCLUDED_CHROME_SELECTORS.length; i++) {
    if (element.closest(EXCLUDED_CHROME_SELECTORS[i])) {
      return true;
    }
  }
  if (element.closest(`#${Constants.DOM_HOST_ID}`)) {
    return true;
  }
  return false;
}

function findContentElement(
  doc: Document,
  selectors: readonly string[],
  excludeInsideGrid: boolean
): HTMLElement | undefined {
  for (let i: number = 0; i < selectors.length; i++) {
    const matches: NodeListOf<Element> = doc.querySelectorAll(selectors[i]);
    for (let j: number = 0; j < matches.length; j++) {
      const candidate: Element = matches[j];
      if (candidate.nodeType !== 1) {
        continue;
      }
      if (isExcludedDomElement(candidate)) {
        continue;
      }
      if (excludeInsideGrid && candidate.closest('[role="grid"], [role="treegrid"]')) {
        continue;
      }
      return candidate as HTMLElement;
    }
  }
  return undefined;
}

function findFollowingLandmark(
  doc: Document,
  commandBar: HTMLElement,
  selectors: readonly string[]
): HTMLElement | undefined {
  for (let i: number = 0; i < selectors.length; i++) {
    const matches: NodeListOf<Element> = doc.querySelectorAll(selectors[i]);
    for (let j: number = 0; j < matches.length; j++) {
      const candidate: Element = matches[j];
      if (candidate.nodeType !== 1 || isExcludedDomElement(candidate)) {
        continue;
      }
      if (commandBar.contains(candidate)) {
        continue;
      }
      const isFollowing: boolean = Boolean(
        commandBar.compareDocumentPosition(candidate) & Node.DOCUMENT_POSITION_FOLLOWING
      );
      if (isFollowing) {
        return candidate as HTMLElement;
      }
    }
  }
  return undefined;
}

function resolveCommandBarRow(commandBar: HTMLElement): HTMLElement {
  const wrapper: Element | undefined =
    commandBar.closest('[data-automationid="commandBarWrapper"], .od-TopBar-commandBar, .od-TopBar') ||
    undefined;

  if (wrapper && wrapper.nodeType === 1 && !isExcludedDomElement(wrapper)) {
    return wrapper as HTMLElement;
  }

  return commandBar;
}

/**
 * Attempts to attach `host` into `doc` directly below the SharePoint list Command Bar row
 * and above the List Header / View Switcher / Grid. Returns the matched strategy name or undefined.
 */
export function attachHostToDocument(doc: Document, host: HTMLDivElement): string | undefined {
  const listHeader: HTMLElement | undefined = findContentElement(doc, LIST_HEADER_SELECTORS, true);
  if (listHeader && listHeader.parentElement) {
    if (host.nextElementSibling !== listHeader) {
      listHeader.insertAdjacentElement('beforebegin', host);
    }
    return 'list-header-beforebegin';
  }

  const commandBar: HTMLElement | undefined = findContentElement(doc, COMMAND_BAR_SELECTORS, true);
  if (commandBar) {
    const lowerLandmark: HTMLElement | undefined =
      findFollowingLandmark(doc, commandBar, LOWER_VIEW_HEADER_SELECTORS) ||
      findFollowingLandmark(doc, commandBar, LOWER_GRID_SELECTORS);

    if (lowerLandmark) {
      let row: HTMLElement = commandBar;
      while (row.parentElement && !row.parentElement.contains(lowerLandmark)) {
        row = row.parentElement;
      }

      if (row.parentElement && row.parentElement.contains(lowerLandmark) && !isExcludedDomElement(row)) {
        if (row.nextElementSibling !== host) {
          row.insertAdjacentElement('afterend', host);
        }
        return 'commandbar-lca-afterend';
      }
    }
  }

  const directCommandBar: HTMLElement | undefined = findContentElement(
    doc,
    HIGH_CONFIDENCE_COMMAND_BAR_SELECTORS,
    true
  );
  if (directCommandBar) {
    const commandBarRow: HTMLElement = resolveCommandBarRow(directCommandBar);
    if (commandBarRow.parentElement) {
      if (commandBarRow.nextElementSibling !== host) {
        commandBarRow.insertAdjacentElement('afterend', host);
      }
      return 'commandbar-direct-afterend';
    }
  }

  return undefined;
}
