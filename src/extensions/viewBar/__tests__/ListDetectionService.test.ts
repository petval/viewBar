import {
  buildViewNavigationUrl,
  extractListInternalUrlName,
  isListAllowed,
  resolveActiveListLocation,
  resolveActiveViewId
} from '../services/ListDetectionService';
import { IListDetectionContext, IViewItem } from '../models/IViewBarModels';

describe('ListDetectionService', () => {
  const baseContext: IListDetectionContext = {
    webServerRelativeUrl: '/sites/portal',
    list: {
      id: '{11111111-2222-3333-4444-555555555555}',
      title: 'Orders',
      serverRelativeUrl: '/sites/portal/Lists/scOrders'
    },
    hasListItem: false
  };

  it('extracts list internal URL names for Lists and document libraries', () => {
    expect(extractListInternalUrlName('/sites/portal', '/sites/portal/Lists/scOrders')).toBe('scOrders');
    expect(extractListInternalUrlName('/sites/portal', '/sites/portal/scContracts')).toBe('scContracts');
    expect(extractListInternalUrlName('/', '/Lists/scItems')).toBe('scItems');
  });

  it('allows sc-prefixed lists and honors exclusions and allowAllLists', () => {
    expect(isListAllowed('scOrders')).toBe(true);
    expect(isListAllowed('SCContracts')).toBe(true);
    expect(isListAllowed('Documents')).toBe(false);
    expect(isListAllowed('Documents', { allowAllLists: true })).toBe(true);
    expect(isListAllowed('scOrders', { allowAllLists: true, excludedLists: ['scOrders'] })).toBe(false);
  });

  it('detects eligible list view and extracts subfolder and viewid', () => {
    const url: URL = new URL(
      'https://contoso.sharepoint.com/sites/portal/scContracts/Forms/AllItems.aspx?id=%2Fsites%2Fportal%2FscContracts%2FFolderA&viewid=%7BAAAAAAAA-BBBB-CCCC-DDDD-EEEEEEEEEEEE%7D'
    );
    const libContext: IListDetectionContext = {
      webServerRelativeUrl: '/sites/portal',
      list: {
        id: '11111111-2222-3333-4444-555555555555',
        title: 'Contracts',
        serverRelativeUrl: '/sites/portal/scContracts'
      },
      hasListItem: false
    };

    const result = resolveActiveListLocation(libContext, undefined, url);
    expect(result).toBeDefined();
    expect(result?.listInternalUrlName).toBe('scContracts');
    expect(result?.currentFolderUrl).toBe('/sites/portal/scContracts/FolderA');
    expect(result?.activeViewId).toBe('aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee');
  });

  it('rejects rendered modern pages, item forms, layouts pages, and hasListItem=true', () => {
    expect(
      resolveActiveListLocation(
        baseContext,
        undefined,
        new URL('https://contoso.sharepoint.com/sites/portal/Lists/scOrders/DispForm.aspx?ID=1')
      )
    ).toBeUndefined();

    expect(
      resolveActiveListLocation(
        baseContext,
        undefined,
        new URL('https://contoso.sharepoint.com/sites/portal/_layouts/15/viewlsts.aspx')
      )
    ).toBeUndefined();

    expect(
      resolveActiveListLocation(
        { ...baseContext, hasListItem: true },
        undefined,
        new URL('https://contoso.sharepoint.com/sites/portal/Lists/scOrders/AllItems.aspx')
      )
    ).toBeUndefined();

    expect(
      resolveActiveListLocation(
        {
          webServerRelativeUrl: '/sites/portal',
          list: {
            id: '11111111-2222-3333-4444-555555555555',
            title: 'Site Pages',
            serverRelativeUrl: '/sites/portal/SitePages'
          },
          hasListItem: false
        },
        { allowAllLists: true },
        new URL('https://contoso.sharepoint.com/sites/portal/SitePages/Home.aspx')
      )
    ).toBeUndefined();
  });

  it('preserves current subfolder only for non-recursive views', () => {
    const folderLocation = { currentFolderUrl: '/sites/portal/scContracts/SubA' };

    expect(
      buildViewNavigationUrl(
        {
          id: 'view-1',
          serverRelativeUrl: '/sites/portal/scContracts/Forms/Open.aspx',
          scope: 0
        },
        folderLocation
      )
    ).toBe('/sites/portal/scContracts/Forms/Open.aspx?id=%2Fsites%2Fportal%2FscContracts%2FSubA&viewid=view-1');

    expect(
      buildViewNavigationUrl(
        {
          id: 'view-2',
          serverRelativeUrl: '/sites/portal/scContracts/Forms/Flat.aspx',
          scope: 1
        },
        folderLocation
      )
    ).toBe('/sites/portal/scContracts/Forms/Flat.aspx');
  });

  it('resolves active view by viewid, pathname, then defaultView', () => {
    const views: IViewItem[] = [
      {
        id: 'v1',
        title: 'All',
        serverRelativeUrl: '/sites/portal/Lists/scOrders/AllItems.aspx',
        navigationUrl: '/sites/portal/Lists/scOrders/AllItems.aspx',
        defaultView: true,
        hidden: false,
        viewQuery: '',
        scope: 0,
        countStatus: 'loading'
      },
      {
        id: 'v2',
        title: 'Open',
        serverRelativeUrl: '/sites/portal/Lists/scOrders/Open.aspx',
        navigationUrl: '/sites/portal/Lists/scOrders/Open.aspx',
        defaultView: false,
        hidden: false,
        viewQuery: '',
        scope: 0,
        countStatus: 'loading'
      }
    ];

    expect(
      resolveActiveViewId(views, {
        listId: 'l1',
        listTitle: 'Orders',
        listServerRelativeUrl: '/sites/portal/Lists/scOrders',
        listInternalUrlName: 'scOrders',
        activeViewId: 'v2',
        currentPathname: '/sites/portal/Lists/scOrders/AllItems.aspx'
      })
    ).toBe('v2');

    expect(
      resolveActiveViewId(views, {
        listId: 'l1',
        listTitle: 'Orders',
        listServerRelativeUrl: '/sites/portal/Lists/scOrders',
        listInternalUrlName: 'scOrders',
        currentPathname: '/sites/portal/Lists/scOrders/Open.aspx'
      })
    ).toBe('v2');
  });
});
