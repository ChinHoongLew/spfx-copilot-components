import { toLocalEndOfDay } from './GraphMyDayDataService';

const localDate = (iso: string): string => {
  const d = new Date(iso);
  return `${d.getFullYear()}-${d.getMonth() + 1}-${d.getDate()} ${d.getHours()}:${d.getMinutes()}`;
};

describe('toLocalEndOfDay (Planner due dates)', () => {
  test('midnight UTC keeps its calendar date', () => {
    expect(localDate(toLocalEndOfDay('2026-11-25T00:00:00.0000000', 'UTC'))).toBe('2026-11-25 23:59');
  });
  test('local midnight shifted to UTC resolves back to the local calendar date', () => {
    const localMidnight = new Date(2026, 10, 25); // 25 Nov, local midnight
    const shifted = localMidnight.toISOString().replace('Z', '0000');
    expect(localDate(toLocalEndOfDay(shifted, 'UTC'))).toBe('2026-11-25 23:59');
  });
  test('non-UTC zones use the stated calendar date', () => {
    expect(localDate(toLocalEndOfDay('2026-11-25T00:00:00.0000000', 'Singapore Standard Time'))).toBe('2026-11-25 23:59');
  });
});

import type { MSGraphClientFactory } from '@microsoft/sp-http';
import { GraphMyDayDataService } from './GraphMyDayDataService';

type Handler = (method: string, path: string, body?: unknown) => unknown;

/** Minimal chainable stand-in for MSGraphClientV3 driven by a path handler. */
const fakeFactory = (handler: Handler, calls: string[] = []): MSGraphClientFactory => {
  const request = (path: string): Record<string, unknown> => {
    const builder: Record<string, unknown> = {};
    for (const name of ['select', 'filter', 'top', 'header', 'query', 'orderby', 'expand']) {
      builder[name] = () => builder;
    }
    const run = (method: string, body?: unknown): Promise<unknown> => {
      calls.push(`${method} ${path}`);
      try {
        return Promise.resolve(handler(method, path, body));
      } catch (error) {
        return Promise.reject(error);
      }
    };
    builder.get = () => run('GET');
    builder.post = (body: unknown) => run('POST', body);
    builder.patch = (body: unknown) => run('PATCH', body);
    return builder;
  };
  return { getClient: () => Promise.resolve({ api: request }) } as unknown as MSGraphClientFactory;
};

const user = { id: 'me', displayName: 'Megan Bowen', firstName: 'Megan' };
const forbidden = (): never => { throw Object.assign(new Error('Forbidden'), { statusCode: 403 }); };

describe('GraphMyDayDataService Planner tasks', () => {
  test('loads open Planner tasks across pages and skips completed ones', async () => {
    const service = new GraphMyDayDataService(fakeFactory((method, path) => {
      if (path === '/me/planner/tasks') return {
        value: [
          { id: 'p1', title: 'Plan launch', percentComplete: 50, priority: 3, '@odata.etag': 'W/"1"' },
          { id: 'p2', title: 'Done already', percentComplete: 100 }
        ],
        '@odata.nextLink': 'https://graph.microsoft.com/v1.0/me/planner/tasks?$skiptoken=2'
      };
      if (path.endsWith('?$skiptoken=2')) return { value: [{ id: 'p3', title: 'Review budget', percentComplete: 0, priority: 9 }] };
      return { value: [] };
    }), user, 'https://contoso.sharepoint.com', 'tenant-id');

    const day = await service.getMyDay(new Date(2026, 10, 25, 9));
    expect(day.tasks.map(t => [t.title, t.source, t.importance])).toEqual([
      ['Plan launch', 'planner', 'high'],
      ['Review budget', 'planner', 'low']
    ]);
    expect(day.tasks[0].webLink).toBe('https://tasks.office.com/tenant-id/Home/Task/p1');
    expect(day.warnings).toEqual([]);
  });

  test('reports a permission warning when Planner cannot be read', async () => {
    const service = new GraphMyDayDataService(fakeFactory((method, path) => {
      if (path === '/me/planner/tasks') return forbidden();
      return { value: [] };
    }), user, 'https://contoso.sharepoint.com');
    const day = await service.getMyDay();
    expect(day.tasks).toEqual([]);
    expect(day.warnings?.join(' ')).toContain('Planner tasks: permission not granted');
  });

  test('a non-permission Planner error renders an empty section without a visible warning', async () => {
    const service = new GraphMyDayDataService(fakeFactory((method, path) => {
      if (path === '/me/planner/tasks') throw Object.assign(new Error('Invalid request'), { statusCode: 400 });
      return { value: [] };
    }), user, 'https://contoso.sharepoint.com');
    const day = await service.getMyDay();
    expect(day.tasks).toEqual([]);
    expect(day.warnings).toEqual([]);
  });

  test('saves check-offs to Planner with the current etag', async () => {
    const calls: string[] = [];
    const bodies: unknown[] = [];
    const service = new GraphMyDayDataService(fakeFactory((method, path, body) => {
      if (method === 'PATCH') bodies.push(body);
      if (method === 'PATCH' && path.startsWith('/planner/tasks/')) return { id: 'p1', '@odata.etag': 'W/"2"' };
      return {};
    }, calls), user, 'https://contoso.sharepoint.com');

    const saved = await service.setTaskCompleted({ id: 'p1', title: 'Plan launch', importance: 'normal', completed: false, source: 'planner', etag: 'W/"1"' }, true);

    expect(calls).toEqual(['PATCH /planner/tasks/p1']);
    expect(bodies).toEqual([{ percentComplete: 100 }]);
    expect(saved.completed).toBe(true);
    expect(saved.etag).toBe('W/"2"');
  });
});
