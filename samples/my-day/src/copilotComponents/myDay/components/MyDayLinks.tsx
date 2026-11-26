import * as React from 'react';
import { Link } from '@fluentui/react-components';

/** Microsoft 365 destinations behind the dashboard cards' header actions. */
export type MyDayAppLink = 'calendar' | 'tasks' | 'mail' | 'news';

/** Link handlers supplied by the Copilot component (opened through the host). */
export interface IMyDayLinkHandlers {
  /** Opens the Microsoft 365 app behind a card's header action. */
  openApp: (link: MyDayAppLink) => void;
  /** Opens a specific item (meeting, task, message or news post). */
  openUrl: (url: string) => void;
}

/**
 * `undefined` (the default, used by the mock and tests) leaves header actions and
 * item titles as plain, non-interactive UI.
 */
export const MyDayLinksContext = React.createContext<IMyDayLinkHandlers | undefined>(undefined);

/** Returns a click handler for a header action, or `undefined` when links are unavailable. */
export const useOpenAppLink = (link: MyDayAppLink): (() => void) | undefined => {
  const handlers = React.useContext(MyDayLinksContext);
  return handlers ? () => handlers.openApp(link) : undefined;
};

/** Returns a click handler that opens `url`, or `undefined` when there is nothing to open. */
export const useOpenUrl = (url: string | undefined): (() => void) | undefined => {
  const handlers = React.useContext(MyDayLinksContext);
  return handlers && url ? () => handlers.openUrl(url) : undefined;
};

export interface IItemLinkProps {
  url?: string;
  /** Accessible label, e.g. "Open Quarterly review in Outlook". */
  title?: string;
  children: React.ReactNode;
}

/** Wraps an item title so it opens the item; renders the title unchanged when no link is available. */
export const ItemLink: React.FunctionComponent<IItemLinkProps> = ({ url, title, children }) => {
  const open = useOpenUrl(url);
  if (!open) {
    return <>{children}</>;
  }
  return (
    <Link
      as="button"
      appearance="subtle"
      title={title}
      onClick={open}
      // A shrinkable flex box: it stays inside its row, and the wrapped title becomes a
      // block-level flex item so its own ellipsis / line-clamp styles keep working.
      style={{ display: 'flex', flex: '0 1 auto', minWidth: 0, maxWidth: '100%', overflow: 'hidden', textAlign: 'start' }}
    >
      {children}
    </Link>
  );
};
