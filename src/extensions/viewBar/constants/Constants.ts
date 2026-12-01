/**
 * Static, zero-latency configuration for the ViewBar Application Customizer.
 * Edit these arrays directly to control list/library targeting and privileged hidden-view access
 * without extra SharePoint REST configuration calls.
 */
export class Constants {
  /**
   * Case-insensitive URL segment prefixes of lists/libraries where ViewBar is shown.
   * Example: 'sc' matches 'scOrders', 'scDocuments', 'scContracts', etc.
   */
  public static readonly ALLOWED_LIST_URL_PREFIXES: readonly string[] = ['sc'];

  /**
   * Explicit case-insensitive internal URL names to include even if they do not match ALLOWED_LIST_URL_PREFIXES.
   * Example: ['SitePages']
   */
  public static readonly INCLUDED_LIST_NAMES: readonly string[] = ['ordinace'];

  /**
   * Explicit case-insensitive internal URL names to exclude even if they match ALLOWED_LIST_URL_PREFIXES.
   * Exclusions take precedence over prefix and inclusion rules.
   */
  public static readonly EXCLUDED_LIST_NAMES: readonly string[] = [];

  /**
   * SharePoint group titles or login names allowed to see hidden views (in addition to Site Collection Admins).
   */
  public static readonly PRIVILEGED_SP_GROUPS: readonly string[] = [];

  /**
   * Internal SharePoint plumbing view file names excluded even for administrators.
   */
  public static readonly SYSTEM_HIDDEN_VIEW_FILE_NAMES: readonly string[] = [
    'mergeform.aspx',
    'repair.aspx',
    'thumbnails.aspx',
    'filedlg.htm',
    'assetlibtemp.aspx'
  ];

  /**
   * Maximum items fetched per view when computing count badges. Counts >= this value render as "100+".
   */
  public static readonly COUNT_ROW_LIMIT: number = 100;

  /**
   * Maximum concurrent count requests per list/folder transition.
   */
  public static readonly COUNT_CONCURRENCY: number = 4;

  /**
   * DOM host element ID injected below the SharePoint list command bar.
   */
  public static readonly DOM_HOST_ID: string = 'spfx-viewbar-host';

  /**
   * Maximum time (ms) to wait for async Microsoft Lists canvas elements before falling back to Top placeholder.
   */
  public static readonly DOM_MOUNT_TIMEOUT_MS: number = 10000;

  /**
   * Session storage key prefix reserved for Phase 2 view usage tracking.
   */
  public static readonly SESSION_STORAGE_PREFIX: string = 'spfx:viewBar:v1';
}
