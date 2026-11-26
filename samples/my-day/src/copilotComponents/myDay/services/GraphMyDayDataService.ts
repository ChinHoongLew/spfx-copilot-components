import type { MSGraphClientFactory, MSGraphClientV3 } from '@microsoft/sp-http';

import type { IGraphEvent, IGraphMessage, IGraphSitePage } from '../models/graph';
import type { IMailItem, IMeeting, IMyDayData, INewsItem, ITask, IUser } from '../models/myDay';
import { buildUserPhotoUrl } from './CurrentUserService';
import type { IMyDayDataService } from './IMyDayDataService';
import { mapMail, mapMeeting, mapNews } from './mappers';

interface IGraphCollection<T> {
  value?: T[];
}

interface IGraphPlannerTask {
  id: string;
  title?: string;
  percentComplete?: number;
  dueDateTime?: string;
  priority?: number;
  '@odata.etag'?: string;
}

interface ISearchHit {
  hitId?: string;
  resource?: {
    id?: string;
    name?: string;
    webUrl?: string;
    createdDateTime?: string;
    lastModifiedDateTime?: string;
    sharepointIds?: { listId?: string; listItemId?: string };
    parentReference?: { siteId?: string };
    fields?: Record<string, unknown>;
  };
}

interface IThumbnailSet {
  large?: { url?: string };
  medium?: { url?: string };
  small?: { url?: string };
}

/** Where a news page lives, so Graph can return its banner / thumbnail. */
interface INewsPageRef {
  siteId: string;
  listId: string;
  itemId: string;
}

interface ISearchResponse {
  value?: { hitsContainers?: { hits?: ISearchHit[] }[] }[];
}

const UTC_PREFERENCE = 'outlook.timezone="UTC"';
const MAIL_COUNT = 15;
const NEWS_COUNT = 25;

/**
 * Graph returns `dateTime` values without an offset (e.g. `2026-11-25T09:00:00.0000000`)
 * in the zone named by `timeZone`. Calendar and mail calls ask for UTC, so mark
 * those values as UTC before `new Date()` parses them.
 */
const asUtc = (value: string): string => (/[zZ]|[+-]\d\d:\d\d$/.test(value) ? value : `${value}Z`);

const startOfDay = (date: Date): Date => new Date(date.getFullYear(), date.getMonth(), date.getDate());

/**
 * Planner due dates are calendar dates, but Graph serializes them two ways:
 * midnight UTC (`2026-11-25T00:00:00`) or the user's local midnight converted to
 * UTC (`2026-11-24T16:00:00` for a UTC+8 user due on the 25th). Recover the
 * intended calendar date, then treat it as "due by the end of that day" in the
 * viewer's local time so "due today" checks and countdowns work in every zone.
 */
export const toLocalEndOfDay = (dateTime: string, timeZone?: string): string => {
  const isUtc = !timeZone || timeZone.toUpperCase() === 'UTC';
  const isMidnight = /T00:00(:00(\.0+)?)?$/.test(dateTime.replace(/[zZ]$/, ''));
  let date: Date;
  if (isUtc && !isMidnight) {
    // Local midnight shifted to UTC: converting back gives the intended local date.
    const instant = new Date(asUtc(dateTime));
    date = new Date(instant.getFullYear(), instant.getMonth(), instant.getDate());
  } else {
    const [year, month, day] = dateTime.slice(0, 10).split('-').map(Number);
    date = new Date(year, month - 1, day);
  }
  return new Date(date.getFullYear(), date.getMonth(), date.getDate(), 23, 59, 0).toISOString();
};

/** Encodes a URL as a Graph `/shares/{token}` sharing token. */
const toShareToken = (url: string): string =>
  'u!' + btoa(unescape(encodeURIComponent(url))).replace(/=+$/, '').replace(/\//g, '_').replace(/\+/g, '-');

const pickThumbnail = (response: IGraphCollection<IThumbnailSet>): string | undefined => {
  const set = response.value?.[0];
  return set?.large?.url ?? set?.medium?.url ?? set?.small?.url;
};

const readField = (fields: Record<string, unknown> | undefined, name: string): string | undefined => {
  if (!fields) {
    return undefined;
  }
  const key = Object.keys(fields).find((k) => k.toLowerCase() === name.toLowerCase());
  const value = key ? fields[key] : undefined;
  return typeof value === 'string' && value ? value : undefined;
};

/**
 * Turns a section failure into a user-facing warning. Only missing permissions are
 * shown (the user/admin can act on them); other Graph errors go to the console so
 * the section simply renders empty.
 */
const describeError = (section: string, reason: unknown): string | undefined => {
  console.warn(`[My Day] ${section} failed to load from Microsoft Graph`, reason);
  const { statusCode, code } = (reason ?? {}) as { statusCode?: number; code?: string };
  if (statusCode === 401 || statusCode === 403 || /AccessDenied|Authorization_RequestDenied|Forbidden/i.test(code ?? '')) {
    return `${section}: permission not granted. Approve the Microsoft Graph API request in the SharePoint admin center.`;
  }
  return undefined;
};

/**
 * Live implementation of {@link IMyDayDataService} backed by Microsoft Graph.
 *
 * Each section (calendar, Planner tasks, mail, news) loads independently: a section that
 * fails - typically because its permission has not been approved yet - comes back
 * empty and adds a warning, while the others still render.
 *
 * Required delegated permissions (see `config/package-solution.json`):
 * Calendars.Read, Tasks.Read, Mail.Read and Sites.Read.All.
 */
export class GraphMyDayDataService implements IMyDayDataService {
  private _clientPromise: Promise<MSGraphClientV3> | undefined;

  public constructor(
    private readonly _graphClientFactory: MSGraphClientFactory,
    private readonly _user: IUser,
    private readonly _webAbsoluteUrl: string,
    private readonly _tenantId?: string
  ) {}

  public async getMyDay(now: Date = new Date()): Promise<IMyDayData> {
    const warnings: string[] = [];
    // Load sections in parallel; a failed section comes back empty with a warning.
    const settle = <T>(section: string, load: Promise<T[]>): Promise<T[]> =>
      load.catch((reason: unknown) => {
        const warning = describeError(section, reason);
        if (warning) warnings.push(warning);
        return [];
      });

    const [meetings, tasks, mail, news, profileLocation] = await Promise.all([
      settle('Calendar', this._getMeetings(now)),
      settle('Planner tasks', this._getPlannerTasks()),
      settle('Mail', this._getMail()),
      settle('News', this._getNews()),
      // Profile location only seeds the weather card; failures are silent.
      this._getProfileLocation().catch((error: unknown) => {
        console.warn('[My Day] Could not read profile location', error);
        return undefined;
      })
    ]);

    return {
      user: this._user,
      meetings,
      tasks,
      mail,
      news,
      profileLocation,
      warnings
    };
  }

  private _client(): Promise<MSGraphClientV3> {
    if (!this._clientPromise) {
      this._clientPromise = this._graphClientFactory.getClient('3');
    }
    return this._clientPromise;
  }

  private _photoUrl(email: string | undefined): string | undefined {
    return email ? buildUserPhotoUrl(this._webAbsoluteUrl, email, 'S') : undefined;
  }

  /** City / country from the user's Microsoft 365 profile (`/me`, User.Read). */
  private async _getProfileLocation(): Promise<{ city?: string; country?: string } | undefined> {
    const client = await this._client();
    const me: { city?: string | null; country?: string | null } = await client.api('/me').select('city,country').get();
    return me.city || me.country ? { city: me.city ?? undefined, country: me.country ?? undefined } : undefined;
  }

  /** Today's events (local midnight to midnight) from `/me/calendarView`. */
  private async _getMeetings(now: Date): Promise<IMeeting[]> {
    const start = startOfDay(now);
    const end = new Date(start.getTime() + 24 * 60 * 60 * 1000);
    const client = await this._client();
    const response: IGraphCollection<IGraphEvent> = await client
      .api('/me/calendarView')
      .header('Prefer', UTC_PREFERENCE)
      .query({ startDateTime: start.toISOString(), endDateTime: end.toISOString() })
      .select('id,subject,start,end,location,isOnlineMeeting,onlineMeeting,importance,showAs,isAllDay,isCancelled,webLink')
      .orderby('start/dateTime')
      .top(50)
      .get();

    return (response.value ?? [])
      .filter((e) => !(e as { isCancelled?: boolean }).isCancelled)
      .map((e) =>
        mapMeeting({
          ...e,
          subject: e.subject || '(No subject)',
          isOnlineMeeting: Boolean(e.isOnlineMeeting),
          importance: e.importance || 'normal',
          start: { ...e.start, dateTime: asUtc(e.start.dateTime) },
          end: { ...e.end, dateTime: asUtc(e.end.dateTime) }
        })
      )
      .sort((a, b) => a.start.getTime() - b.start.getTime());
  }

  /** GETs a collection and follows `@odata.nextLink` for up to `maxPages` pages. */
  private async _getAllPages<T>(client: MSGraphClientV3, path: string, maxPages: number = 5): Promise<T[]> {
    const items: T[] = [];
    let next: string | undefined = path;
    for (let page = 0; next && page < maxPages; page++) {
      const response: IGraphCollection<T> & { '@odata.nextLink'?: string } = await client.api(next).get();
      items.push(...(response.value ?? []));
      next = response['@odata.nextLink'];
    }
    return items;
  }

  /** Open Planner tasks assigned to the user, across all plans. */
  private async _getPlannerTasks(): Promise<ITask[]> {
    const client = await this._client();
    const tasks = await this._getAllPages<IGraphPlannerTask>(client, '/me/planner/tasks');
    return tasks
      .filter((t) => (t.percentComplete ?? 0) < 100)
      .map((t) => this._mapPlannerTask(t));
  }

  private _mapPlannerTask(t: IGraphPlannerTask): ITask {
    return {
      id: t.id,
      title: t.title || '(Untitled task)',
      due: t.dueDateTime ? new Date(toLocalEndOfDay(t.dueDateTime.replace(/Z$/i, ''), 'UTC')) : undefined,
      // Planner priority: 0-1 urgent, 2-4 important, 5-7 medium, 8-10 low.
      importance: t.priority !== undefined && t.priority <= 4 ? 'high' : t.priority !== undefined && t.priority >= 8 ? 'low' : 'normal',
      completed: (t.percentComplete ?? 0) >= 100,
      webLink: this._tenantId
        ? `https://tasks.office.com/${encodeURIComponent(this._tenantId)}/Home/Task/${encodeURIComponent(t.id)}`
        : `https://tasks.office.com/Home/Task/${encodeURIComponent(t.id)}`,
      source: 'planner',
      etag: t['@odata.etag']
    };
  }

  /** Saves a check-off to Planner (requires Tasks.ReadWrite). */
  public async setTaskCompleted(task: ITask, completed: boolean): Promise<ITask> {
    const client = await this._client();
    if (task.source === 'planner') {
      const path = `/planner/tasks/${encodeURIComponent(task.id)}`;
      // Planner rejects updates without the current etag; fetch it if we do not have one.
      const etag = task.etag ?? ((await client.api(path).get()) as IGraphPlannerTask)['@odata.etag'];
      const updated: IGraphPlannerTask | undefined = await client
        .api(path)
        .header('If-Match', etag ?? '*')
        .header('Prefer', 'return=representation')
        .patch({ percentComplete: completed ? 100 : 0 });
      const nextEtag = updated?.['@odata.etag'] ?? ((await client.api(path).get()) as IGraphPlannerTask)['@odata.etag'];
      return { ...task, completed, etag: nextEtag };
    }

    throw new Error('This task cannot be updated.');
  }

  /** Most recent Inbox messages for the "Latest mail" card. */
  private async _getMail(): Promise<IMailItem[]> {
    const client = await this._client();
    const response: IGraphCollection<IGraphMessage> = await client
      .api('/me/mailFolders/inbox/messages')
      .select('id,subject,bodyPreview,from,receivedDateTime,isRead,importance,hasAttachments,flag,webLink')
      .orderby('receivedDateTime desc')
      .top(MAIL_COUNT)
      .get();

    return (response.value ?? [])
      .map((m) => {
        const from = m.from ?? { emailAddress: { name: 'Unknown sender', address: '' } };
        return mapMail({
          ...m,
          subject: m.subject || '(No subject)',
          bodyPreview: m.bodyPreview || '',
          from,
          receivedDateTime: asUtc(m.receivedDateTime),
          senderPhotoUrl: this._photoUrl(from.emailAddress.address)
        });
      })
      .sort((a, b) => b.receivedAt.getTime() - a.receivedAt.getTime());
  }

  /** SharePoint news posts the user can see, via Microsoft Search. */
  private async _getNews(): Promise<INewsItem[]> {
    const client = await this._client();
    const response: ISearchResponse = await client.api('/search/query').post({
      requests: [
        {
          entityTypes: ['listItem'],
          // PromotedState:2 = published news post. Site pages are .aspx files, so do not filter on IsDocument.
          query: { queryString: 'PromotedState:2' },
          fields: [
            'title', 'description', 'path', 'created', 'lastModifiedTime', 'firstPublishedDate', 'bannerImageUrl',
            'authorOWSUSER', 'createdBy', 'siteTitle', 'siteId', 'webId', 'listId', 'listItemId'
          ],
          from: 0,
          size: NEWS_COUNT
        }
      ]
    });

    const hits = response.value?.[0]?.hitsContainers?.[0]?.hits ?? [];
    const pages = hits
      .map((hit): { page: IGraphSitePage; ref?: INewsPageRef } | undefined => {
        const resource = hit.resource;
        const fields = resource?.fields;
        const title = readField(fields, 'title') ?? resource?.name?.replace(/\.aspx$/i, '');
        const webUrl = readField(fields, 'path') ?? resource?.webUrl;
        const published =
          readField(fields, 'firstPublishedDate') ??
          readField(fields, 'created') ??
          resource?.createdDateTime ??
          readField(fields, 'lastModifiedTime') ??
          resource?.lastModifiedDateTime;
        if (!title || !webUrl) {
          return undefined;
        }
        // authorOWSUSER looks like "jane@contoso.com | Jane Doe | 693A...".
        const [authorEmail, authorName] = (readField(fields, 'authorOWSUSER') ?? '').split('|').map((s) => s.trim());
        const displayName = authorName || readField(fields, 'createdBy');
        return {
          page: {
            id: hit.hitId ?? resource?.id ?? webUrl,
            title,
            name: title,
            webUrl,
            description: readField(fields, 'description'),
            thumbnailWebUrl: readField(fields, 'bannerImageUrl')?.split(',')[0].trim(),
            createdDateTime: published ?? new Date(0).toISOString(),
            promotionKind: 'newsPost',
            category: readField(fields, 'siteTitle') ?? 'News',
            author: displayName
              ? { displayName, email: authorEmail || undefined, photoUrl: this._photoUrl(authorEmail || undefined) }
              : undefined
          },
          ref: this._newsPageRef(hit, webUrl)
        };
      })
      .filter((entry): entry is { page: IGraphSitePage; ref?: INewsPageRef } => entry !== undefined)
      .sort((a, b) => new Date(b.page.createdDateTime).getTime() - new Date(a.page.createdDateTime).getTime())
      .slice(0, 8);

    // SharePoint image URLs need SharePoint cookies, which the Copilot host frame does not
    // send. Swap them for Graph thumbnail URLs, which are pre-authenticated.
    const withThumbnails = await Promise.all(
      pages.map(async ({ page, ref }) => ({
        ...page,
        thumbnailWebUrl: (await this._newsThumbnail(client, page.thumbnailWebUrl, ref)) ?? page.thumbnailWebUrl
      }))
    );
    return withThumbnails.map(mapNews);
  }

  private _newsPageRef(hit: ISearchHit, webUrl: string): INewsPageRef | undefined {
    const fields = hit.resource?.fields;
    const listId = hit.resource?.sharepointIds?.listId ?? readField(fields, 'listId');
    const itemId = hit.resource?.sharepointIds?.listItemId ?? readField(fields, 'listItemId');
    let siteId = hit.resource?.parentReference?.siteId;
    if (!siteId) {
      const site = readField(fields, 'siteId');
      const web = readField(fields, 'webId');
      siteId = site && web ? `${new URL(webUrl).hostname},${site},${web}` : undefined;
    }
    return siteId && listId && itemId ? { siteId, listId, itemId } : undefined;
  }

  /**
   * Best-effort news image: the page's banner image (via its sharing token), then
   * the page's own preview thumbnail. Returns undefined so the UI shows its placeholder.
   */
  private async _newsThumbnail(
    client: MSGraphClientV3,
    searchBanner: string | undefined,
    ref: INewsPageRef | undefined
  ): Promise<string | undefined> {
    const itemPath = ref
      ? `/sites/${encodeURIComponent(ref.siteId)}/lists/${encodeURIComponent(ref.listId)}/items/${encodeURIComponent(ref.itemId)}`
      : undefined;

    let banner = searchBanner;
    if (itemPath) {
      try {
        const item: { fields?: { BannerImageUrl?: { Url?: string } | string } } = await client
          .api(itemPath)
          .expand('fields($select=BannerImageUrl)')
          .get();
        const field = item.fields?.BannerImageUrl;
        banner = (typeof field === 'string' ? field : field?.Url) || banner;
      } catch {
        /* Fall through to the search value. */
      }
    }

    // Skip SharePoint's generic placeholder under /_layouts/; it is not a real file.
    if (banner && /^https:\/\//i.test(banner) && !/\/_layouts\//i.test(banner)) {
      try {
        const fileUrl = banner.split('?')[0];
        const thumbnails: IGraphCollection<IThumbnailSet> = await client
          .api(`/shares/${toShareToken(fileUrl)}/driveItem/thumbnails`)
          .get();
        const url = pickThumbnail(thumbnails);
        if (url) {
          return url;
        }
      } catch {
        /* Fall through to the page thumbnail. */
      }
    }

    if (itemPath) {
      try {
        const thumbnails: IGraphCollection<IThumbnailSet> = await client.api(`${itemPath}/driveItem/thumbnails`).get();
        return pickThumbnail(thumbnails);
      } catch {
        /* No thumbnail available. */
      }
    }
    return undefined;
  }
}
