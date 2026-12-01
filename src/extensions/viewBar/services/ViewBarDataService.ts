import { ISPFXContext, spfi, SPFI, SPFx as spSPFx } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/views';
import '@pnp/sp/site-users/web';
import '@pnp/sp/site-groups';

import { Constants } from '../constants/Constants';
import {
  IActiveListLocation,
  IRawSpView,
  IViewCountUpdate,
  IViewItem
} from '../models/IViewBarModels';
import { buildCountViewXml } from './CamlQueryBuilder';
import {
  buildViewNavigationUrl,
  isRecursiveScope,
  normalizeGuid
} from './ListDetectionService';
import { sortViews } from './ViewSortStrategy';
import { filterVisibleViews } from './ViewVisibilityFilter';

interface IGroupIdentity {
  Id: number;
  Title?: string;
  LoginName?: string;
}

export class ViewBarDataService {
  private readonly _sp: SPFI;
  private _userGroupsPromise?: Promise<Set<string>>;

  public constructor(context: ISPFXContext) {
    this._sp = spfi().using(spSPFx(context));
  }

  /**
   * Determines whether the current user can see hidden views (Site Collection Admin or privileged group member).
   */
  public async canUserSeeHiddenViews(
    isSiteAdmin: boolean,
    privilegedGroups: readonly string[]
  ): Promise<boolean> {
    if (isSiteAdmin) {
      return true;
    }

    const targets: string[] = [];
    const addTargets = (items: readonly string[]): void => {
      for (let i: number = 0; i < items.length; i++) {
        const normalized: string = items[i].trim().toLowerCase();
        if (normalized.length > 0 && targets.indexOf(normalized) === -1) {
          targets.push(normalized);
        }
      }
    };

    addTargets(Constants.PRIVILEGED_SP_GROUPS);
    addTargets(privilegedGroups);

    if (targets.length === 0) {
      return false;
    }

    try {
      const userGroups: Set<string> = await this._getCurrentUserGroupIdentifiers();
      for (let i: number = 0; i < targets.length; i++) {
        if (userGroups.has(targets[i])) {
          return true;
        }
      }
    } catch {
      return false;
    }

    return false;
  }

  /**
   * Fetches and filters list views for immediate rendering with loading count placeholders.
   */
  public async getViewsForList(
    location: IActiveListLocation,
    isSiteAdmin: boolean,
    privilegedGroups: readonly string[]
  ): Promise<IViewItem[]> {
    const viewsPromise: Promise<IRawSpView[]> = this._sp.web.lists
      .getById(location.listId)
      .views.select(
        'Id',
        'Title',
        'ServerRelativeUrl',
        'DefaultView',
        'Hidden',
        'PersonalView',
        'ViewQuery',
        'Scope'
      )();

    const [rawViews, canSeeHidden]: [IRawSpView[], boolean] = await Promise.all([
      viewsPromise,
      this.canUserSeeHiddenViews(isSiteAdmin, privilegedGroups)
    ]);

    const visibleRawViews: IRawSpView[] = filterVisibleViews(rawViews, canSeeHidden);
    const viewItems: IViewItem[] = [];

    for (let i: number = 0; i < visibleRawViews.length; i++) {
      const raw: IRawSpView = visibleRawViews[i];
      const id: string = normalizeGuid(raw.Id) || raw.Id.toLowerCase();
      const scope: number = typeof raw.Scope === 'number' ? raw.Scope : 0;

      viewItems.push({
        id,
        title: raw.Title.trim(),
        serverRelativeUrl: raw.ServerRelativeUrl,
        navigationUrl: buildViewNavigationUrl(
          {
            id,
            serverRelativeUrl: raw.ServerRelativeUrl,
            scope
          },
          location
        ),
        defaultView: Boolean(raw.DefaultView),
        hidden: Boolean(raw.Hidden),
        viewQuery: raw.ViewQuery || '',
        scope,
        countStatus: 'loading'
      });
    }

    return sortViews(viewItems, 'default', location.listId);
  }

  /**
   * Lazily fetches item counts (ID field only, capped at COUNT_ROW_LIMIT) using a bounded worker pool.
   */
  public async loadCountsConcurrently(
    location: IActiveListLocation,
    views: readonly IViewItem[],
    activeViewId: string | undefined,
    onCountUpdated: (viewId: string, update: IViewCountUpdate) => void,
    signal: AbortSignal
  ): Promise<void> {
    if (views.length === 0 || signal.aborted) {
      return;
    }

    const queue: IViewItem[] = [];
    if (activeViewId) {
      for (let i: number = 0; i < views.length; i++) {
        if (views[i].id === activeViewId) {
          queue.push(views[i]);
          break;
        }
      }
    }
    for (let i: number = 0; i < views.length; i++) {
      if (views[i].id !== activeViewId) {
        queue.push(views[i]);
      }
    }

    let nextIndex: number = 0;
    const workerCount: number = Math.min(Constants.COUNT_CONCURRENCY, queue.length);

    const runWorker = async (): Promise<void> => {
      while (!signal.aborted) {
        const currentIndex: number = nextIndex;
        nextIndex += 1;
        if (currentIndex >= queue.length) {
          return;
        }

        const view: IViewItem = queue[currentIndex];
        const viewXml: string = buildCountViewXml(
          view.viewQuery,
          view.scope,
          Constants.COUNT_ROW_LIMIT
        );

        try {
          const result = await this._sp.web.lists
            .getById(location.listId)
            .renderListDataAsStream({
              ViewXml: viewXml,
              RenderOptions: 2,
              ...(location.currentFolderUrl && !isRecursiveScope(view.scope)
                ? { FolderServerRelativeUrl: location.currentFolderUrl }
                : {})
            });

          if (signal.aborted) {
            return;
          }

          const rows: unknown[] = Array.isArray(result?.Row) ? result.Row : [];
          const isCapped: boolean = rows.length >= Constants.COUNT_ROW_LIMIT;

          onCountUpdated(view.id, {
            countStatus: 'loaded',
            count: rows.length,
            isCapped
          });
        } catch {
          if (!signal.aborted) {
            onCountUpdated(view.id, {
              countStatus: 'error'
            });
          }
        }
      }
    };

    const workers: Promise<void>[] = [];
    for (let i: number = 0; i < workerCount; i++) {
      workers.push(runWorker());
    }

    await Promise.all(workers);
  }

  private _getCurrentUserGroupIdentifiers(): Promise<Set<string>> {
    if (!this._userGroupsPromise) {
      this._userGroupsPromise = this._sp.web.currentUser.groups
        .select('Id', 'Title', 'LoginName')()
        .then((groups: IGroupIdentity[]): Set<string> => {
          const set: Set<string> = new Set<string>();
          for (let i: number = 0; i < groups.length; i++) {
            const title: string | undefined = groups[i].Title;
            const loginName: string | undefined = groups[i].LoginName;
            if (title) {
              set.add(title.trim().toLowerCase());
            }
            if (loginName) {
              set.add(loginName.trim().toLowerCase());
            }
          }
          return set;
        })
        .catch((err: unknown): Set<string> => {
          this._userGroupsPromise = undefined;
          throw err;
        });
    }

    return this._userGroupsPromise;
  }
}
