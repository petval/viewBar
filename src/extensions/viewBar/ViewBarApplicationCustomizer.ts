import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { BaseApplicationCustomizer } from '@microsoft/sp-application-base';
import {
  IReadonlyTheme,
  ThemeChangedEventArgs,
  ThemeProvider
} from '@microsoft/sp-component-base';

import { ViewBar } from './components/ViewBar';
import {
  IActiveListLocation,
  IListDetectionContext,
  IViewBarApplicationCustomizerProperties,
  IViewCountUpdate,
  IViewItem
} from './models/IViewBarModels';
import { DomMountService } from './services/DomMountService';
import {
  buildViewNavigationUrl,
  extractListInternalUrlName,
  resolveActiveListLocation,
  resolveActiveViewId
} from './services/ListDetectionService';
import { logDebug, logError } from './services/Logger';
import { UrlNavigationObserver } from './services/UrlNavigationObserver';
import { ViewBarDataService } from './services/ViewBarDataService';
import { FluentBoundary } from './theme/FluentBoundary';
import { buildFluentThemeFromSpfx } from './theme/spfxFluentTheme';

export { IViewBarApplicationCustomizerProperties };

interface IActiveCustomizerRegistration {
  hasExplicitProperties: boolean;
  deactivate: () => void;
}

interface IViewBarWindowRegistry {
  __spfxViewBarActive?: IActiveCustomizerRegistration;
}

/**
 * Enhances SharePoint lists and document libraries with a fast, wrapped view switcher bar
 * showing lazy-loaded item counts (capped at 100+) directly below the command bar.
 */
export default class ViewBarApplicationCustomizer
  extends BaseApplicationCustomizer<IViewBarApplicationCustomizerProperties> {

  private _themeProvider?: ThemeProvider;
  private _currentTheme?: IReadonlyTheme;
  private _dataService?: ViewBarDataService;
  private _domMountService?: DomMountService;
  private _navigationObserver?: UrlNavigationObserver;
  private _registration?: IActiveCustomizerRegistration;

  private _reactRoot?: Root;
  private _mountedHostElement?: HTMLDivElement;

  private _activeLocation?: IActiveListLocation;
  private _views: IViewItem[] = [];
  private _activeViewId?: string;
  private _navigationVersion: number = 0;
  private _countAbortController?: AbortController;
  private _countStartRafId?: number;
  private _disposed: boolean = false;
  private _ignoredDuplicate: boolean = false;

  public onInit(): Promise<void> {
    const hasExplicitProperties: boolean = this._hasExplicitProperties();
    const registry: IViewBarWindowRegistry = window as IViewBarWindowRegistry;
    const existing: IActiveCustomizerRegistration | undefined = registry.__spfxViewBarActive;

    logDebug('onInit called', {
      webServerRelativeUrl: this.context.pageContext.web.serverRelativeUrl,
      listServerRelativeUrl: this.context.pageContext.list?.serverRelativeUrl,
      hasListItem: Boolean(this.context.pageContext.listItem),
      properties: this.properties
    });

    if (existing) {
      if (existing.hasExplicitProperties && !hasExplicitProperties) {
        logDebug('Skipping duplicate preloaded ViewBar instance in favor of active configured instance');
        this._ignoredDuplicate = true;
        return Promise.resolve();
      }

      logDebug('Replacing existing ViewBar instance with newer instance', { hasExplicitProperties });
      existing.deactivate();
    }

    this._registration = {
      hasExplicitProperties,
      deactivate: (): void => {
        this._teardownInternal();
      }
    };
    registry.__spfxViewBarActive = this._registration;

    this._themeProvider = this.context.serviceScope.consume(ThemeProvider.serviceKey);
    this._currentTheme = this._themeProvider.tryGetTheme();
    this._themeProvider.themeChangedEvent.add(this, this._handleThemeChanged);

    this._dataService = new ViewBarDataService(this.context);
    this._domMountService = new DomMountService(this.context.placeholderProvider, this);
    this._navigationObserver = new UrlNavigationObserver(
      this.context.application,
      this._handleLocationChanged
    );

    this._handleLocationChanged();

    return Promise.resolve();
  }

  public onDispose(): void {
    this._teardownInternal();
    super.onDispose();
  }

  private _hasExplicitProperties(): boolean {
    const props: IViewBarApplicationCustomizerProperties | undefined = this.properties;
    if (!props) {
      return false;
    }

    return Boolean(
      props.allowAllLists !== undefined ||
      (props.includedLists && props.includedLists.length > 0) ||
      (props.excludedLists && props.excludedLists.length > 0) ||
      (props.privilegedGroups && props.privilegedGroups.length > 0)
    );
  }

  private _teardownInternal(): void {
    if (this._disposed) {
      return;
    }
    this._disposed = true;
    this._navigationVersion += 1;

    const registry: IViewBarWindowRegistry = window as IViewBarWindowRegistry;
    if (!this._ignoredDuplicate && this._registration && registry.__spfxViewBarActive === this._registration) {
      delete registry.__spfxViewBarActive;
    }

    if (this._themeProvider) {
      this._themeProvider.themeChangedEvent.remove(this, this._handleThemeChanged);
      this._themeProvider = undefined;
    }

    if (this._navigationObserver) {
      this._navigationObserver.dispose();
      this._navigationObserver = undefined;
    }

    this._cancelPendingWork();
    this._unmountBar();

    if (this._domMountService) {
      this._domMountService.dispose();
      this._domMountService = undefined;
    }
  }

  private readonly _handleThemeChanged = (args: ThemeChangedEventArgs): void => {
    this._currentTheme = args.theme;
    if (this._mountedHostElement && this._mountedHostElement.isConnected && this._views.length > 0) {
      this._renderBar(this._mountedHostElement);
    }
  };

  private readonly _handleLocationChanged = (): void => {
    if (this._disposed || this._ignoredDuplicate) {
      return;
    }

    const detectionContext: IListDetectionContext = {
      webServerRelativeUrl: this.context.pageContext.web.serverRelativeUrl,
      list: this.context.pageContext.list
        ? {
            id: this.context.pageContext.list.id.toString(),
            title: this.context.pageContext.list.title,
            serverRelativeUrl: this.context.pageContext.list.serverRelativeUrl
          }
        : undefined,
      hasListItem: Boolean(this.context.pageContext.listItem)
    };

    const nextLocation: IActiveListLocation | undefined = resolveActiveListLocation(
      detectionContext,
      this.properties,
      new URL(window.location.href)
    );

    if (!nextLocation) {
      const listUrl: string | undefined = detectionContext.list?.serverRelativeUrl;
      logDebug('Page skipped by list detection', {
        pathname: window.location.pathname,
        hasList: Boolean(detectionContext.list),
        hasListItem: detectionContext.hasListItem,
        listInternalUrlName: listUrl
          ? extractListInternalUrlName(detectionContext.webServerRelativeUrl, listUrl)
          : undefined,
        allowAllLists: Boolean(this.properties?.allowAllLists)
      });

      this._navigationVersion += 1;
      this._cancelPendingWork();
      this._activeLocation = undefined;
      this._views = [];
      this._activeViewId = undefined;
      this._unmountBar();
      return;
    }

    logDebug('Active list detected', {
      listId: nextLocation.listId,
      listInternalUrlName: nextLocation.listInternalUrlName,
      currentFolderUrl: nextLocation.currentFolderUrl,
      activeViewId: nextLocation.activeViewId
    });

    const hostStillConnected: boolean = Boolean(
      this._domMountService && this._domMountService.isHostConnected
    );
    const sameList: boolean = Boolean(
      this._activeLocation &&
      this._activeLocation.listId === nextLocation.listId &&
      hostStillConnected &&
      this._views.length > 0
    );

    if (sameList) {
      const sameFolder: boolean =
        (this._activeLocation?.currentFolderUrl || '') === (nextLocation.currentFolderUrl || '');

      this._activeLocation = nextLocation;
      this._activeViewId = resolveActiveViewId(this._views, nextLocation);

      if (sameFolder) {
        if (this._mountedHostElement) {
          this._renderBar(this._mountedHostElement);
        }
        return;
      }

      this._navigationVersion += 1;
      const version: number = this._navigationVersion;
      this._cancelPendingWork();

      this._views = this._views.map((view: IViewItem): IViewItem => ({
        ...view,
        navigationUrl: buildViewNavigationUrl(view, nextLocation),
        countStatus: 'loading',
        count: undefined,
        isCapped: undefined
      }));

      if (this._mountedHostElement) {
        this._renderBar(this._mountedHostElement);
      }

      const abortController: AbortController = new AbortController();
      this._countAbortController = abortController;
      this._scheduleCountLoad(nextLocation, this._views, this._activeViewId, abortController.signal, version);
      return;
    }

    this._navigationVersion += 1;
    const version: number = this._navigationVersion;
    this._cancelPendingWork();
    this._activeLocation = nextLocation;

    this._loadListAndCounts(nextLocation, version).catch((error: unknown): void => {
      logError('Failed to load list views and mount ViewBar', error);
    });
  };

  private async _loadListAndCounts(location: IActiveListLocation, version: number): Promise<void> {
    if (!this._dataService || !this._domMountService) {
      return;
    }

    const abortController: AbortController = new AbortController();
    this._countAbortController = abortController;

    try {
      const isSiteAdmin: boolean = Boolean(this.context.pageContext.legacyPageContext?.isSiteAdmin);
      const privilegedGroups: readonly string[] = this.properties?.privilegedGroups || [];

      const [views, hostElement]: [IViewItem[], HTMLDivElement | undefined] = await Promise.all([
        this._dataService.getViewsForList(location, isSiteAdmin, privilegedGroups),
        this._domMountService.ensureMounted(abortController.signal)
      ]);

      if (this._disposed || version !== this._navigationVersion || abortController.signal.aborted) {
        return;
      }

      logDebug('Loaded views and resolved DOM host', {
        viewCount: views.length,
        hostMounted: Boolean(hostElement),
        mountStrategy: this._domMountService.lastMountStrategy
      });

      if (!hostElement || views.length === 0) {
        this._views = [];
        this._activeViewId = undefined;
        this._unmountBar();
        return;
      }

      this._views = views;
      this._activeViewId = resolveActiveViewId(views, location);
      this._renderBar(hostElement);

      this._scheduleCountLoad(location, views, this._activeViewId, abortController.signal, version);
    } catch (error: unknown) {
      logError('Error loading views or mounting ViewBar', error);
    }
  }

  private _scheduleCountLoad(
    location: IActiveListLocation,
    views: readonly IViewItem[],
    activeViewId: string | undefined,
    signal: AbortSignal,
    version: number
  ): void {
    this._countStartRafId = window.requestAnimationFrame((): void => {
      this._countStartRafId = undefined;
      if (this._disposed || signal.aborted || version !== this._navigationVersion || !this._dataService) {
        return;
      }

      this._dataService.loadCountsConcurrently(
        location,
        views,
        activeViewId,
        (viewId: string, update: IViewCountUpdate): void => {
          if (this._disposed || signal.aborted || version !== this._navigationVersion) {
            return;
          }

          this._views = this._views.map((view: IViewItem): IViewItem =>
            view.id === viewId
              ? {
                  ...view,
                  countStatus: update.countStatus,
                  count: update.count,
                  isCapped: update.isCapped
                }
              : view
          );

          if (this._mountedHostElement && this._mountedHostElement.isConnected) {
            this._renderBar(this._mountedHostElement);
          }
        },
        signal
      ).catch((error: unknown): void => {
        logError('Failed while loading view counts', error);
      });
    });
  }

  private _renderBar(hostElement: HTMLDivElement): void {
    if (this._disposed) {
      return;
    }

    if (this._mountedHostElement !== hostElement || !this._reactRoot) {
      if (this._reactRoot) {
        this._reactRoot.unmount();
      }
      this._mountedHostElement = hostElement;
      this._reactRoot = createRoot(hostElement);
    }

    const fluentTheme = buildFluentThemeFromSpfx(this._currentTheme);

    this._reactRoot.render(
      React.createElement(
        FluentBoundary,
        {
          targetDocument: hostElement.ownerDocument,
          theme: fluentTheme
        },
        React.createElement(ViewBar, {
          views: this._views,
          activeViewId: this._activeViewId
        })
      )
    );
  }

  private _cancelPendingWork(): void {
    if (this._countStartRafId !== undefined) {
      window.cancelAnimationFrame(this._countStartRafId);
      this._countStartRafId = undefined;
    }

    if (this._countAbortController) {
      this._countAbortController.abort();
      this._countAbortController = undefined;
    }
  }

  private _unmountBar(): void {
    if (this._reactRoot) {
      this._reactRoot.unmount();
      this._reactRoot = undefined;
    }
    this._mountedHostElement = undefined;

    if (this._domMountService) {
      this._domMountService.unmount();
    }
  }
}
