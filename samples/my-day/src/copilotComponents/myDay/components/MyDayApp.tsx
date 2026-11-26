import * as React from 'react';

import { Spinner } from '@fluentui/react-components';
import type { SPCopilotDisplayMode, SPCopilotTheme } from '@microsoft/sp-copilot-component';

import type { IMyDayCopilotComponentProperties } from '../MyDayCopilotComponentProperties';
import type { IMyDayData, ITask, IUser, IMyDayModelSnapshot } from '../models/myDay';
import type { IMyDayDataService } from '../services/IMyDayDataService';
import { buildMockMyDay } from '../services/MockMyDayDataService';
import MyDayFullscreen, { type MyDayPanel } from './MyDayFullscreen';
import MyDayInline from './MyDayInline';
import { MyDayLinksContext, type IMyDayLinkHandlers } from './MyDayLinks';
import MyDayThemeProvider from './MyDayThemeProvider';
import type { InlineView } from './inline/views';

/**
 * Props for the {@link MyDayApp} root React component.
 *
 * Tool inputs supplied by Copilot ({@link IMyDayCopilotComponentProperties}) are
 * spread in directly, while host state (theme, display mode) and host-driven
 * actions are passed alongside them. The component derives all of its UI from
 * these props — it never mirrors host state internally.
 */
export interface IMyDayAppProps extends IMyDayCopilotComponentProperties {
  /** Signed-in user resolved from the SPFx page context. */
  currentUser?: IUser;
  /**
   * Live data source (Microsoft Graph). When omitted, the bundled mock data is
   * rendered synchronously - used by tests, the visual harness and offline demos.
   */
  dataService?: IMyDayDataService;
  /** Color theme advertised by the Copilot host. */
  theme?: SPCopilotTheme;
  /** Document that owns the Copilot component's host element. */
  targetDocument?: Document;
  /** Container display mode advertised by the Copilot host. */
  displayMode?: SPCopilotDisplayMode;
  /** Display modes the host supports. */
  availableDisplayModes?: SPCopilotDisplayMode[];
  /** Requests the host to switch the component into fullscreen. */
  onRequestFullscreen?: () => void;
  /** Opens Outlook calendar, Planner, Outlook mail, SharePoint news or a specific item via the host. */
  links?: IMyDayLinkHandlers;
  onUpdateModelContext?: (snapshot: IMyDayModelSnapshot) => Promise<void>;
}

/** Placeholder used while live data loads or after it fails to load. */
const emptyDay = (): IMyDayData => ({ user: { id: 'me', displayName: 'You', firstName: 'You' }, meetings: [], tasks: [], news: [], mail: [] });

/**
 * Baseline root component rendered into the Copilot host DOM element.
 *
 * Selects the display-mode-specific view ({@link MyDayInline} or
 * {@link MyDayFullscreen}) from the host-advertised display mode.
 */
const MyDayApp: React.FunctionComponent<IMyDayAppProps> = (props) => {
  const { focus, currentUser, dataService, theme, targetDocument, displayMode, onRequestFullscreen } = props;
  const [view, setView] = React.useState<InlineView>(focus || 'summary');
  const [openPanel, setOpenPanel] = React.useState<MyDayPanel>(focus === 'plan' ? 'plan' : 'none');
  const [error, setError] = React.useState('');
  const lastSnapshot = React.useRef('');
  const now = React.useMemo(() => new Date(), []);
  const source: IMyDayModelSnapshot['source'] = dataService ? 'graph' : 'mock';
  const [snapshot, setSnapshot] = React.useState<IMyDayData | undefined>(() => dataService ? undefined : buildMockMyDay(now));
  React.useEffect(() => {
    if (!dataService) return;
    let active = true;
    dataService.getMyDay(now).then(
      result => { if (active) setSnapshot(result); },
      reason => {
        if (!active) return;
        setError(`Could not load your day from Microsoft Graph: ${reason instanceof Error ? reason.message : String(reason)}`);
        setSnapshot(emptyDay());
      }
    );
    return () => { active = false; };
  }, [dataService, now]);
  const data = React.useMemo(() => {
    const base = snapshot ?? emptyDay();
    return currentUser ? { ...base, user: currentUser } : base;
  }, [snapshot, currentUser]);
  const replaceTask = (id: string, update: (task: ITask) => ITask): void => {
    setSnapshot(previous => previous && ({ ...previous, tasks: previous.tasks.map(task => task.id === id ? update(task) : task) }));
  };
  const toggleTask = (id: string): void => {
    const task = snapshot?.tasks.find(t => t.id === id);
    if (!task) return;
    const completed = !task.completed;
    // Update the UI immediately, then save to Planner when a live service is present.
    replaceTask(id, t => ({ ...t, completed }));
    if (!dataService?.setTaskCompleted) return;
    dataService.setTaskCompleted(task, completed).then(
      saved => replaceTask(id, t => ({ ...t, ...saved })),
      reason => {
        replaceTask(id, t => ({ ...t, completed: task.completed }));
        const status = (reason as { statusCode?: number })?.statusCode;
        setError(status === 401 || status === 403
          ? `Could not update "${task.title}": the Tasks.ReadWrite permission has not been approved yet.`
          : `Could not update "${task.title}": ${reason instanceof Error ? reason.message : String(reason)}`);
      }
    );
  };
  const remaining = data.tasks.filter(task => !task.completed && task.due?.toDateString() === now.toDateString()).length;
  const completed = data.tasks.filter(task => task.completed).length;
  const summary = !snapshot
    ? 'Loading the daily cockpit from Microsoft Graph.'
    : `${source === 'graph' ? 'Live' : 'Mock'} daily cockpit: ${data.meetings.length} meetings today, ${remaining} uncompleted tasks due today, ${completed} locally checked tasks, ${data.mail.length} ${source === 'graph' ? 'recent Inbox' : 'sample'} messages. ${source === 'graph' ? 'Only tasks the user checks off themselves are saved to Planner; calendar and mail are read-only.' : 'No calendar, task, or mail service was changed.'}`;
  React.useEffect(() => {
    const model: IMyDayModelSnapshot = {
      source, mode: displayMode || 'inline', focus: displayMode === 'fullscreen' ? (openPanel === 'plan' ? 'plan' : 'summary') : view,
      panel: displayMode === 'fullscreen' ? openPanel : 'none', summary
    };
    const signature = JSON.stringify(model);
    if (signature === lastSnapshot.current) return;
    lastSnapshot.current = signature;
    let active = true;
    props.onUpdateModelContext?.(model).catch(reason => {
      if (active) setError(`Copilot context update failed: ${String(reason)}`);
    });
    return () => { active = false; };
  }, [source, displayMode, view, openPanel, summary, props.onUpdateModelContext]);

  const content = !snapshot ? (
    <Spinner label="Loading your day..." style={{ padding: 24 }} />
  ) : displayMode === 'fullscreen' ? (
      <MyDayFullscreen focus={focus} data={data} now={now} onTaskToggle={toggleTask} openPanel={openPanel} onPanelChange={setOpenPanel} theme={theme} liveWeather={source === 'graph'} />
    ) : (
      <MyDayInline
        focus={focus}
        view={view}
        onViewChange={setView}
        data={data}
        now={now}
        onTaskToggle={toggleTask}
        theme={theme}
        onRequestFullscreen={onRequestFullscreen}
      />
    );

  return (
    <MyDayThemeProvider theme={theme} targetDocument={targetDocument}>
      {error && <p role="alert">{error}</p>}
      {snapshot?.warnings?.map(warning => <p key={warning} role="status">{warning}</p>)}
      <MyDayLinksContext.Provider value={props.links}>{content}</MyDayLinksContext.Provider>
    </MyDayThemeProvider>
  );
};

export default MyDayApp;
