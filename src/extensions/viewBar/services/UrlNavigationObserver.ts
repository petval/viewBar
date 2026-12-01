export interface INavigatedEventSource {
  readonly navigatedEvent: {
    add(observer: object, callback: () => void): void;
    remove(observer: object, callback: () => void): void;
  };
}

type HistoryMethod = History['pushState'];

/**
 * Observes SharePoint SPA transitions, view switches, and folder query updates.
 */
export class UrlNavigationObserver {
  private readonly _application: INavigatedEventSource;
  private readonly _onLocationChanged: () => void;
  private _lastHref: string;
  private _pendingRafId?: number;
  private _disposed: boolean = false;
  private _originalPushState?: HistoryMethod;
  private _originalReplaceState?: HistoryMethod;
  private _wrappedPushState?: HistoryMethod;
  private _wrappedReplaceState?: HistoryMethod;

  public constructor(application: INavigatedEventSource, onLocationChanged: () => void) {
    this._application = application;
    this._onLocationChanged = onLocationChanged;
    this._lastHref = window.location.href;

    this._application.navigatedEvent.add(this, this._handleExternalNavigationEvent);
    window.addEventListener('popstate', this._handleExternalNavigationEvent);
    this._installHistoryInterceptors();
  }

  public dispose(): void {
    if (this._disposed) {
      return;
    }
    this._disposed = true;

    this._application.navigatedEvent.remove(this, this._handleExternalNavigationEvent);
    window.removeEventListener('popstate', this._handleExternalNavigationEvent);

    if (this._pendingRafId !== undefined) {
      window.cancelAnimationFrame(this._pendingRafId);
      this._pendingRafId = undefined;
    }

    if (this._originalPushState && window.history.pushState === this._wrappedPushState) {
      window.history.pushState = this._originalPushState;
    }
    if (this._originalReplaceState && window.history.replaceState === this._wrappedReplaceState) {
      window.history.replaceState = this._originalReplaceState;
    }
  }

  private _installHistoryInterceptors(): void {
    const historyRef: History = window.history;
    this._originalPushState = historyRef.pushState;
    this._originalReplaceState = historyRef.replaceState;

    const wrap = (original: HistoryMethod): HistoryMethod => {
      return (...args: Parameters<HistoryMethod>): ReturnType<HistoryMethod> => {
        const result: ReturnType<HistoryMethod> = original.apply(historyRef, args);
        this._scheduleCheck();
        return result;
      };
    };

    this._wrappedPushState = wrap(this._originalPushState);
    this._wrappedReplaceState = wrap(this._originalReplaceState);

    historyRef.pushState = this._wrappedPushState;
    historyRef.replaceState = this._wrappedReplaceState;
  }

  private readonly _handleExternalNavigationEvent = (): void => {
    this._scheduleCheck();
  };

  private _scheduleCheck(): void {
    if (this._disposed) {
      return;
    }

    if (this._pendingRafId !== undefined) {
      window.cancelAnimationFrame(this._pendingRafId);
    }

    this._pendingRafId = window.requestAnimationFrame((): void => {
      this._pendingRafId = undefined;
      if (this._disposed) {
        return;
      }

      const currentHref: string = window.location.href;
      if (currentHref !== this._lastHref) {
        this._lastHref = currentHref;
        this._onLocationChanged();
      }
    });
  }
}
