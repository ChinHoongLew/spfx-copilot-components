import * as React from 'react';

import { makeStyles, mergeClasses, tokens, Text } from '@fluentui/react-components';
import type { SPCopilotTheme } from '@microsoft/sp-copilot-component';

import type { IMyDayCopilotComponentProperties } from '../MyDayCopilotComponentProperties';
import type { IMyDayData } from '../models/myDay';
import { fadeInUp } from '../utils/motion';
import { useMyDaySettings, type PanelId } from '../utils/settings';
import { useLiveWeather } from '../utils/useLiveWeather';
import AgendaTimeline from './fullscreen/AgendaTimeline';
import FullscreenHero from './fullscreen/FullscreenHero';
import LatestMail from './fullscreen/LatestMail';
import NewsWall from './fullscreen/NewsWall';
import PlanMyDayPanel from './fullscreen/PlanMyDayPanel';
import PlanYourDayBanner from './fullscreen/PlanYourDayBanner';
import SettingsPanel from './fullscreen/SettingsPanel';
import TasksPanel from './fullscreen/TasksPanel';

/**
 * Props for the {@link MyDayFullscreen} view rendered when the host display mode
 * is `'fullscreen'`.
 */
export interface IMyDayFullscreenProps extends IMyDayCopilotComponentProperties {
  data: IMyDayData;
  now: Date;
  onTaskToggle: (id: string) => void;
  openPanel: MyDayPanel;
  onPanelChange: (panel: MyDayPanel) => void;
  /** Color theme advertised by the Copilot host. */
  theme?: SPCopilotTheme;
  /** When `true`, the weather card shows live weather instead of `data.weather`. */
  liveWeather?: boolean;
}

export type MyDayPanel = 'none' | 'plan' | 'settings';

const useStyles = makeStyles({
  root: {
    display: 'flex',
    width: '100%',
    height: '100%',
    minHeight: 0,
    boxSizing: 'border-box',
    fontFamily: tokens.fontFamilyBase,
    backgroundColor: tokens.colorNeutralBackground2
  },
  main: {
    flexGrow: 1,
    minWidth: 0,
    height: '100%',
    overflowY: 'auto',
    boxSizing: 'border-box'
  },
  mainWithPanel: {
    '@media (max-width: 760px)': { display: 'none' }
  },
  content: {
    display: 'flex',
    flexDirection: 'column',
    gap: '20px',
    width: '100%',
    maxWidth: '1280px',
    margin: '0 auto',
    boxSizing: 'border-box',
    padding: '24px',
    // Use more of the canvas on large / projector displays instead of leaving
    // wide empty margins pinned at 1280px.
    '@media (min-width: 1728px)': {
      maxWidth: '1440px'
    },
    '@media (min-width: 2160px)': {
      maxWidth: '1680px'
    }
  },
  // Packed (masonry-style) layout: cards flow top-to-bottom into up to three
  // columns of at least 320px, and the browser balances the column heights, so a
  // short card never leaves a hole beside a tall one.
  board: {
    columnWidth: '320px',
    columnCount: 3,
    columnGap: '20px',
    width: '100%'
  },
  card: {
    breakInside: 'avoid',
    marginBottom: '20px',
    minWidth: 0
  },
  enter: {
    animationName: fadeInUp,
    animationDuration: tokens.durationSlow,
    animationTimingFunction: tokens.curveDecelerateMid,
    animationFillMode: 'both',
    '@media (prefers-reduced-motion: reduce)': {
      animationName: 'none',
      animationDuration: '1ms',
      animationDelay: '0ms'
    }
  },
  delay0: { animationDelay: '0ms' },
  delay1: { animationDelay: '70ms' },
  delay2: { animationDelay: '140ms' },
  delay3: { animationDelay: '210ms' },
  delay4: { animationDelay: '280ms' },
  footer: {
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    gap: '8px',
    flexWrap: 'wrap',
    paddingTop: '4px',
    color: tokens.colorNeutralForeground3,
    textAlign: 'center'
  },
  footerDot: {
    color: tokens.colorNeutralForeground4
  },
  footerLink: {
    border: 'none',
    backgroundColor: 'transparent',
    padding: 0,
    color: tokens.colorBrandForegroundLink,
    cursor: 'pointer',
    fontFamily: tokens.fontFamilyBase,
    fontSize: tokens.fontSizeBase200,
    textDecorationLine: 'none',
    ':hover': {
      textDecorationLine: 'underline'
    }
  }
});

/**
 * Fullscreen display-mode view: a responsive dashboard with the time-aware hero,
 * a "Plan my day" briefing, and the agenda / tasks / mail / news / quick-action
 * panels. Owns the right-drawer state (Plan my day and Settings are mutually
 * exclusive). Theme is inherited from the surrounding provider.
 */
const MyDayFullscreen: React.FunctionComponent<IMyDayFullscreenProps> = (props) => {
  const styles = useStyles();
  const { data, now, onTaskToggle, openPanel, onPanelChange: setOpenPanel } = props;
  const [settings, updateSettings] = useMyDaySettings();
  // Settings override the Microsoft 365 profile location.
  const weatherCity = settings.city.trim() || data.profileLocation?.city || '';
  const weatherCountry = settings.city.trim() ? settings.country : settings.country || data.profileLocation?.country || '';
  const liveWeather = useLiveWeather(Boolean(props.liveWeather), weatherCity, weatherCountry);
  const weather = props.liveWeather ? liveWeather : data.weather;

  const isPanelVisible = (id: PanelId): boolean =>
    settings.visiblePanels.indexOf(id) !== -1;

  // Static per-position delay classes for the staggered entrance (avoids inline
  // styles); indexed by the block's position in the cascade.
  const delayClasses = [styles.delay0, styles.delay1, styles.delay2, styles.delay3, styles.delay4];
  const enterAt = (index: number): string =>
    mergeClasses(styles.enter, delayClasses[Math.min(index, delayClasses.length - 1)]);

  // Visible dashboard cards in reading order; the packed board places them.
  const cards: { key: string; node: React.ReactNode }[] = [];
  if (isPanelVisible('agenda')) {
    cards.push({ key: 'agenda', node: <AgendaTimeline meetings={data.meetings} now={now} /> });
  }
  if (isPanelVisible('tasks')) {
    cards.push({ key: 'tasks', node: <TasksPanel tasks={data.tasks} now={now} onToggleTask={onTaskToggle} /> });
  }
  if (isPanelVisible('mail')) {
    cards.push({ key: 'mail', node: <LatestMail mail={data.mail} now={now} /> });
  }
  if (isPanelVisible('news')) {
    cards.push({ key: 'news', node: <NewsWall news={data.news} now={now} /> });
  }

  return (
    <div className={styles.root} data-display-mode="fullscreen">
      <div className={mergeClasses(styles.main, openPanel !== 'none' ? styles.mainWithPanel : undefined)}>
        <div className={styles.content}>
          <div className={enterAt(0)}>
            <FullscreenHero
              user={data.user}
              weather={weather}
              now={now}
              useFahrenheit={settings.useFahrenheit}
              onOpenSettings={() => setOpenPanel('settings')}
            />
          </div>

          {isPanelVisible('planMyDay') && (
            <div className={enterAt(1)}>
              <PlanYourDayBanner data={data} now={now} onPlan={() => setOpenPanel('plan')} />
            </div>
          )}

          {cards.length > 0 && (
            <div className={styles.board}>
              {cards.map((card, index) => (
                <div key={card.key} className={mergeClasses(styles.card, enterAt(2 + index))}>
                  {card.node}
                </div>
              ))}
            </div>
          )}

          <div className={styles.footer}>
            <Text size={200}>AI-generated data for the scenario demo</Text>
            <span className={styles.footerDot}>·</span>
            <Text size={200}>Data structures aligned with Microsoft Graph</Text>
            <span className={styles.footerDot}>·</span>
            <a
              className={styles.footerLink}
              href="https://aka.ms/spfx/issues"
              target="_blank"
              rel="noopener noreferrer"
            >
              Give feedback
            </a>
          </div>
        </div>
      </div>

      {openPanel === 'plan' && (
        <PlanMyDayPanel data={data} now={now} onDismiss={() => setOpenPanel('none')} />
      )}
      {openPanel === 'settings' && (
        <SettingsPanel
          settings={settings}
          onChange={updateSettings}
          onDismiss={() => setOpenPanel('none')}
          profileLocation={data.profileLocation}
        />
      )}
    </div>
  );
};

export default MyDayFullscreen;
