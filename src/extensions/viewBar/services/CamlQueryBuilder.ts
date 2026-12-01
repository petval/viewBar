/**
 * Maps SharePoint SP.ViewScope integer values to CAML <View Scope="..."> attributes.
 */
export function mapScopeToAttribute(scope: number): string {
  switch (scope) {
    case 1:
      return ' Scope="Recursive"';
    case 2:
      return ' Scope="RecursiveAll"';
    case 3:
      return ' Scope="FilesOnly"';
    default:
      return '';
  }
}

/**
 * Parses a view's inner ViewQuery CAML fragment and extracts only its top-level <Where> clause.
 * <OrderBy> and <GroupBy> are intentionally stripped so grouped views count actual items
 * rather than collapsed group headers, and unindexed sorts do not degrade count performance.
 */
export function extractWhereClauseXml(viewQuery?: string): string {
  if (!viewQuery || viewQuery.trim().length === 0) {
    return '';
  }

  const wrappedXml: string = `<Query>${viewQuery}</Query>`;
  const parser: DOMParser = new DOMParser();
  const doc: Document = parser.parseFromString(wrappedXml, 'application/xml');

  if (doc.getElementsByTagName('parsererror').length > 0 || !doc.documentElement) {
    return '';
  }

  const children: HTMLCollection = doc.documentElement.children;
  for (let i: number = 0; i < children.length; i++) {
    const child: Element = children[i];
    if (child.tagName.toLowerCase() === 'where') {
      return new XMLSerializer().serializeToString(child);
    }
  }

  return '';
}

/**
 * Builds a minimal CAML <View> query requesting only the ID field up to rowLimit rows.
 */
export function buildCountViewXml(
  viewQuery: string | undefined,
  scope: number,
  rowLimit: number
): string {
  const scopeAttr: string = mapScopeToAttribute(scope);
  const whereXml: string = extractWhereClauseXml(viewQuery);

  return `<View${scopeAttr}><ViewFields><FieldRef Name="ID"/></ViewFields><Query>${whereXml}</Query><RowLimit Paged="TRUE">${rowLimit}</RowLimit></View>`;
}
