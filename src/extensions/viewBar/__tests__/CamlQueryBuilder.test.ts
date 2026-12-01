/** @jest-environment jsdom */
import { buildCountViewXml, extractWhereClauseXml, mapScopeToAttribute } from '../services/CamlQueryBuilder';

describe('CamlQueryBuilder', () => {
  it('maps SharePoint view scopes to CAML Scope attributes', () => {
    expect(mapScopeToAttribute(0)).toBe('');
    expect(mapScopeToAttribute(1)).toBe(' Scope="Recursive"');
    expect(mapScopeToAttribute(2)).toBe(' Scope="RecursiveAll"');
    expect(mapScopeToAttribute(3)).toBe(' Scope="FilesOnly"');
  });

  it('retains Where while stripping OrderBy and GroupBy from ViewQuery', () => {
    const rawQuery: string =
      '<GroupBy Collapse="TRUE" GroupLimit="30"><FieldRef Name="Status"/></GroupBy>' +
      '<OrderBy><FieldRef Name="Modified" Ascending="FALSE"/></OrderBy>' +
      '<Where><Eq><FieldRef Name="Status"/><Value Type="Text">Open</Value></Eq></Where>';

    const whereOnly: string = extractWhereClauseXml(rawQuery);
    expect(whereOnly).toContain('<Where>');
    expect(whereOnly).toContain('<FieldRef Name="Status"/>');
    expect(whereOnly).not.toContain('OrderBy');
    expect(whereOnly).not.toContain('GroupBy');
  });

  it('builds minimal ID-only ViewXml with Paged RowLimit', () => {
    const xml: string = buildCountViewXml(
      '<OrderBy><FieldRef Name="ID"/></OrderBy><Where><IsNotNull><FieldRef Name="Title"/></IsNotNull></Where>',
      1,
      100
    );

    expect(xml).toBe(
      '<View Scope="Recursive"><ViewFields><FieldRef Name="ID"/></ViewFields><Query><Where><IsNotNull><FieldRef Name="Title"/></IsNotNull></Where></Query><RowLimit Paged="TRUE">100</RowLimit></View>'
    );
  });

  it('handles empty ViewQuery cleanly', () => {
    expect(buildCountViewXml('', 0, 100)).toBe(
      '<View><ViewFields><FieldRef Name="ID"/></ViewFields><Query></Query><RowLimit Paged="TRUE">100</RowLimit></View>'
    );
  });
});
