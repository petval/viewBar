import {
  PlaceholderContent,
  PlaceholderName,
  PlaceholderProvider
} from '@microsoft/sp-application-base';
import { ISPEventObserver } from '@microsoft/sp-core-library';
import { Constants } from '../constants/Constants';
import { attachHostToDocument, isExcludedDomElement } from './DomAnchorHelper';
import { logDebug } from './Logger';

/**
 * Mounts and manages the ViewBar host element inside SharePoint's list canvas
 * directly below the Command Bar row and above the List Header / View Switcher row.
 */
export class DomMountService {
  private readonly _placeholderProvider: PlaceholderProvider;
  private readonly _eventObserver: ISPEventObserver;
  private _hostElement?: HTMLDivElement;
  private _fallbackPlaceholder?: PlaceholderContent;
  private _observer?: MutationObserver;
  private _timeoutId?: number;
  private _waitingForPlaceholder: boolean = false;
  private _pendingPlaceholderResolve?: (el: HTMLDivElement | undefined) => void;
  private _lastStrategy?: string;

  public constructor(placeholderProvider: PlaceholderProvider, eventObserver: ISPEventObserver) {
    this._placeholderProvider = placeholderProvider;
    this._eventObserver = eventObserver;
    this._placeholderProvider.changedEvent.add(this._eventObserver, this._handlePlaceholderChanged);
  }

  public get isHostConnected(): boolean {
    return Boolean(this._hostElement && this._hostElement.isConnected);
  }

  public get currentHostElement(): HTMLDivElement | undefined {
    return this.isHostConnected ? this._hostElement : undefined;
  }

  public get lastMountStrategy(): string | undefined {
    return this._lastStrategy;
  }

  /**
   * Ensures a host container is attached in the target DOM slot, waiting briefly for
   * Microsoft Lists async rendering before falling back to PlaceholderName.Top.
   */
  public ensureMounted(signal: AbortSignal): Promise<HTMLDivElement | undefined> {
    this._cancelPendingMount();

    if (this._hostElement && this._hostElement.isConnected && !this._fallbackPlaceholder) {
      return Promise.resolve(this._hostElement);
    }

    const immediateHost: HTMLDivElement | undefined = this._tryAttachNearListCanvas();
    if (immediateHost) {
      return Promise.resolve(immediateHost);
    }

    if (signal.aborted) {
      return Promise.resolve(undefined);
    }

    return new Promise<HTMLDivElement | undefined>((resolve: (el: HTMLDivElement | undefined) => void): void => {
      const finish = (el: HTMLDivElement | undefined): void => {
        this._cancelPendingMount();
        resolve(el);
      };

      const onAbort = (): void => {
        signal.removeEventListener('abort', onAbort);
        finish(undefined);
      };
      signal.addEventListener('abort', onAbort);

      if (document.body) {
        this._observer = new MutationObserver((): void => {
          if (signal.aborted) {
            signal.removeEventListener('abort', onAbort);
            finish(undefined);
            return;
          }

          const attached: HTMLDivElement | undefined = this._tryAttachNearListCanvas();
          if (attached) {
            signal.removeEventListener('abort', onAbort);
            finish(attached);
          }
        });

        this._observer.observe(document.body, {
          childList: true,
          subtree: true
        });
      }

      this._timeoutId = window.setTimeout((): void => {
        if (signal.aborted) {
          signal.removeEventListener('abort', onAbort);
          finish(undefined);
          return;
        }

        const lateAttached: HTMLDivElement | undefined = this._tryAttachNearListCanvas();
        if (lateAttached) {
          signal.removeEventListener('abort', onAbort);
          finish(lateAttached);
          return;
        }

        const fallbackHost: HTMLDivElement | undefined = this._tryAttachTopPlaceholderFallback();
        if (fallbackHost) {
          signal.removeEventListener('abort', onAbort);
          finish(fallbackHost);
          return;
        }

        logDebug('List canvas selectors not found after timeout; waiting for PlaceholderProvider.changedEvent');
        this._waitingForPlaceholder = true;
        this._pendingPlaceholderResolve = (el: HTMLDivElement | undefined): void => {
          signal.removeEventListener('abort', onAbort);
          finish(el);
        };
      }, Constants.DOM_MOUNT_TIMEOUT_MS);
    });
  }

  public unmount(): void {
    this._cancelPendingMount();

    if (this._hostElement && this._hostElement.parentElement) {
      this._hostElement.parentElement.removeChild(this._hostElement);
    }
    this._hostElement = undefined;
    this._lastStrategy = undefined;

    if (this._fallbackPlaceholder) {
      this._fallbackPlaceholder.dispose();
      this._fallbackPlaceholder = undefined;
    }
  }

  public dispose(): void {
    this.unmount();
    this._placeholderProvider.changedEvent.remove(this._eventObserver, this._handlePlaceholderChanged);
  }

  private readonly _handlePlaceholderChanged = (): void => {
    if (!this._waitingForPlaceholder || !this._pendingPlaceholderResolve) {
      return;
    }

    const canvasAttached: HTMLDivElement | undefined = this._tryAttachNearListCanvas();
    if (canvasAttached) {
      const resolve: (el: HTMLDivElement | undefined) => void = this._pendingPlaceholderResolve;
      resolve(canvasAttached);
      return;
    }

    const fallbackHost: HTMLDivElement | undefined = this._tryAttachTopPlaceholderFallback();
    if (fallbackHost) {
      const resolve: (el: HTMLDivElement | undefined) => void = this._pendingPlaceholderResolve;
      resolve(fallbackHost);
    }
  };

  private _getOrCreateHostElement(targetDoc: Document): HTMLDivElement {
    const existing: Element | undefined = targetDoc.getElementById(Constants.DOM_HOST_ID) || undefined;
    if (existing && existing.nodeType === 1) {
      this._hostElement = existing as HTMLDivElement;
      return this._hostElement;
    }

    const host: HTMLDivElement = targetDoc.createElement('div');
    host.id = Constants.DOM_HOST_ID;
    host.setAttribute('data-automationid', 'viewbar-container');
    this._hostElement = host;
    return host;
  }

  private _tryAttachNearListCanvas(): HTMLDivElement | undefined {
    const mainHost: HTMLDivElement = this._getOrCreateHostElement(document);
    const mainStrategy: string | undefined = attachHostToDocument(document, mainHost);
    if (mainStrategy) {
      this._lastStrategy = mainStrategy;
      logDebug('Mounted ViewBar in main document', { strategy: mainStrategy });
      return mainHost;
    }

    const iframes: NodeListOf<HTMLIFrameElement> = document.querySelectorAll('iframe');
    for (let i: number = 0; i < iframes.length; i++) {
      const frame: HTMLIFrameElement = iframes[i];
      if (isExcludedDomElement(frame)) {
        continue;
      }

      try {
        const frameDoc: Document | undefined = frame.contentDocument || undefined;
        if (!frameDoc || !frameDoc.body) {
          continue;
        }

        const frameHost: HTMLDivElement = this._getOrCreateHostElement(frameDoc);
        const frameStrategy: string | undefined = attachHostToDocument(frameDoc, frameHost);
        if (frameStrategy) {
          this._lastStrategy = `iframe:${frameStrategy}`;
          logDebug('Mounted ViewBar inside same-origin iframe', { strategy: this._lastStrategy });
          return frameHost;
        }
      } catch {
        // Cross-origin iframe; ignore safely.
      }
    }

    return undefined;
  }

  private _tryAttachTopPlaceholderFallback(): HTMLDivElement | undefined {
    if (!this._fallbackPlaceholder) {
      this._fallbackPlaceholder = this._placeholderProvider.tryCreateContent(
        PlaceholderName.Top,
        {
          onDispose: (): void => {
            this._fallbackPlaceholder = undefined;
            this._hostElement = undefined;
          }
        }
      );
    }

    if (!this._fallbackPlaceholder) {
      return undefined;
    }

    const host: HTMLDivElement = this._getOrCreateHostElement(document);
    if (host.parentElement !== this._fallbackPlaceholder.domElement) {
      this._fallbackPlaceholder.domElement.appendChild(host);
    }
    this._lastStrategy = 'top-placeholder-fallback';
    logDebug('Mounted ViewBar via PlaceholderName.Top fallback');
    return host;
  }

  private _cancelPendingMount(): void {
    if (this._observer) {
      this._observer.disconnect();
      this._observer = undefined;
    }

    if (this._timeoutId !== undefined) {
      window.clearTimeout(this._timeoutId);
      this._timeoutId = undefined;
    }

    this._waitingForPlaceholder = false;
    this._pendingPlaceholderResolve = undefined;
  }
}
