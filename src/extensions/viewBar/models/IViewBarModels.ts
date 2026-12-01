export type CountStatus = 'loading' | 'loaded' | 'error';

export type SortMode = 'default' | 'mostUsed' | 'alphabetical';

export interface IRawSpView {
  Id: string;
  Title: string;
  ServerRelativeUrl: string;
  DefaultView: boolean;
  Hidden: boolean;
  PersonalView: boolean;
  ViewQuery?: string;
  Scope?: number;
}

export interface IViewItem {
  id: string;
  title: string;
  serverRelativeUrl: string;
  navigationUrl: string;
  defaultView: boolean;
  hidden: boolean;
  viewQuery: string;
  scope: number;
  countStatus: CountStatus;
  count?: number;
  isCapped?: boolean;
}

export interface IViewCountUpdate {
  countStatus: CountStatus;
  count?: number;
  isCapped?: boolean;
}

export interface IActiveListLocation {
  listId: string;
  listTitle: string;
  listServerRelativeUrl: string;
  listInternalUrlName: string;
  currentFolderUrl?: string;
  activeViewId?: string;
  currentPathname: string;
}

export interface IListContextSummary {
  id: string;
  title: string;
  serverRelativeUrl: string;
}

export interface IListDetectionContext {
  webServerRelativeUrl: string;
  list?: IListContextSummary;
  hasListItem: boolean;
}

export interface IViewBarApplicationCustomizerProperties {
  /**
   * When true (e.g. in config/serve.json for local debugging), bypasses prefix allowlist checks
   * unless a list is explicitly listed in excludedLists.
   */
  allowAllLists?: boolean;
  includedLists?: string[];
  excludedLists?: string[];
  privilegedGroups?: string[];
}
