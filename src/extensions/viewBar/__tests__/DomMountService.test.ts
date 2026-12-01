/** @jest-environment jsdom */
import { Constants } from '../constants/Constants';
import { attachHostToDocument } from '../services/DomAnchorHelper';

describe('DomMountService attachHostToDocument', () => {
  beforeEach(() => {
    document.body.innerHTML = '';
  });

  function createHost(): HTMLDivElement {
    const host: HTMLDivElement = document.createElement('div');
    host.id = Constants.DOM_HOST_ID;
    return host;
  }

  it('mounts between the Command Bar row and List Title / View Switcher row in Microsoft Lists V2 DOM', () => {
    document.body.innerHTML = `
      <div id="spSiteHeader">
        <div role="toolbar" aria-label="Site actions"></div>
      </div>
      <main id="lists-canvas">
        <div class="command-bar-row">
          <div class="fui-Toolbar" role="toolbar" aria-label="List commands"></div>
        </div>
        <div class="list-header-row">
          <span data-automationid="listTitle">Ordinace</span>
          <div role="tablist" aria-label="Views"></div>
        </div>
        <div class="list-grid-row">
          <div role="grid"></div>
        </div>
      </main>
    `;

    const host: HTMLDivElement = createHost();
    const strategy: string | undefined = attachHostToDocument(document, host);

    expect(strategy).toBe('commandbar-lca-afterend');

    const canvas: Element | undefined = document.getElementById('lists-canvas') || undefined;
    expect(canvas).toBeDefined();
    const childClasses: string[] = Array.from(canvas!.children).map(
      (el: Element): string => el.id || el.className
    );
    expect(childClasses).toEqual([
      'command-bar-row',
      Constants.DOM_HOST_ID,
      'list-header-row',
      'list-grid-row'
    ]);
  });

  it('mounts between nested Command Bar menubar and tablist inside a wrapper header', () => {
    document.body.innerHTML = `
      <section class="lists-app">
        <header class="lists-top">
          <div class="menubar-wrap">
            <div role="menubar"></div>
          </div>
          <div class="view-switcher-wrap">
            <div role="tablist"></div>
          </div>
        </header>
        <div role="treegrid"></div>
      </section>
    `;

    const host: HTMLDivElement = createHost();
    const strategy: string | undefined = attachHostToDocument(document, host);

    expect(strategy).toBe('commandbar-lca-afterend');

    const topHeader: Element | undefined = document.querySelector('.lists-top') || undefined;
    expect(topHeader).toBeDefined();
    const childOrder: string[] = Array.from(topHeader!.children).map(
      (el: Element): string => el.id || el.className
    );
    expect(childOrder).toEqual([
      'menubar-wrap',
      Constants.DOM_HOST_ID,
      'view-switcher-wrap'
    ]);
  });

  it('mounts beforebegin when an explicit list-header anchor is present', () => {
    document.body.innerHTML = `
      <div class="od-Files-content">
        <div class="od-TopBar-commandBar" data-automationid="commandBar"></div>
        <div data-automationid="list-header">Documents</div>
      </div>
    `;

    const host: HTMLDivElement = createHost();
    const strategy: string | undefined = attachHostToDocument(document, host);

    expect(strategy).toBe('list-header-beforebegin');
    expect(host.nextElementSibling?.getAttribute('data-automationid')).toBe('list-header');
  });
});
