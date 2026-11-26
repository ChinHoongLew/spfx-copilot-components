import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';

import { BaseCopilotComponent, createCopilotTextContent } from '@microsoft/sp-copilot-component';

import MyDayApp from './components/MyDayApp';
import type { IMyDayLinkHandlers, MyDayAppLink } from './components/MyDayLinks';
import type { IMyDayCopilotComponentProperties } from './MyDayCopilotComponentProperties';
import { resolveCurrentUser } from './services/CurrentUserService';
import { GraphMyDayDataService } from './services/GraphMyDayDataService';
import type { IMyDayDataService } from './services/IMyDayDataService';
import type { IMyDayModelSnapshot, IUser } from './models/myDay';

export default class MyDayCopilotComponent extends BaseCopilotComponent<IMyDayCopilotComponentProperties> {
  private _root: Root | undefined;
  private _focus: string | undefined;
  private _invocation = 0;
  private _currentUser: IUser | undefined;
  private _dataService: IMyDayDataService | undefined;

  protected render(): void {
    const focus = this.properties.focus || 'summary';
    if (focus !== this._focus) {
      this._focus = focus;
      this._invocation += 1;
    }
    if (!this._currentUser || !this._dataService) {
      // Created once so host re-renders (theme, display mode) reuse the loaded data.
      this._currentUser = resolveCurrentUser(this.context);
      this._dataService = new GraphMyDayDataService(
        this.context.msGraphClientFactory,
        this._currentUser,
        this.context.pageContext.web.absoluteUrl,
        this.context.pageContext.aadInfo?.tenantId?.toString()
      );
    }
    const element: React.ReactElement = React.createElement(MyDayApp, {
      key: this._invocation,
      focus,
      currentUser: this._currentUser,
      dataService: this._dataService,
      theme: this.hostContext.theme,
      targetDocument: this.context.domElement.ownerDocument,
      displayMode: this.hostContext.displayMode,
      availableDisplayModes: this.hostContext.availableDisplayModes,
      onUpdateModelContext: this._updateModelContext,
      links: this._links,
      onRequestFullscreen: this.hostContext.displayMode !== 'fullscreen' &&
        (this.hostContext.availableDisplayModes || []).indexOf('fullscreen') >= 0
        ? this._handleRequestFullscreen : undefined
    });

    if (!this._root) {
      this._root = createRoot(this.context.domElement);
    }
    this._root.render(element);

  }

  private _updateModelContext = async (snapshot: IMyDayModelSnapshot): Promise<void> => {
    await this.context.copilotBridge.updateModelContextAsync({
      content: [createCopilotTextContent(snapshot.summary)], structuredContent: snapshot
    });
  };

  /** Opens a URL through the Copilot host, falling back to a browser tab when the host declines. */
  private _openUrl = (url: string): void => {
    const fallback = (): void => {
      window.open(url, '_blank', 'noopener,noreferrer');
    };
    this.context.copilotBridge.openLinkAsync(url).then(
      result => {
        // The host reports a denied request via `isError` rather than rejecting.
        if (result?.isError) fallback();
      },
      fallback
    );
  };

  /** Opens the Microsoft 365 app behind a dashboard card. */
  private _openAppLink = (link: MyDayAppLink): void => {
    const sharePointRoot = new URL(this.context.pageContext.web.absoluteUrl).origin;
    const urls: Record<MyDayAppLink, string> = {
      calendar: 'https://outlook.office.com/calendar/view/day',
      tasks: 'https://tasks.office.com/',
      mail: 'https://outlook.office.com/mail/',
      news: `${sharePointRoot}/_layouts/15/sharepoint.aspx`
    };
    this._openUrl(urls[link]);
  };

  private _links: IMyDayLinkHandlers = { openApp: this._openAppLink, openUrl: this._openUrl };

  protected onTeardown(reason: string | undefined): Promise<void> {
    this._root?.unmount();
    this._root = undefined;
    return super.onTeardown(reason);
  }

  private _handleRequestFullscreen = (): void => {
    this.requestDisplayModeAsync('fullscreen').catch(() => {
      /* Host rejected or is unavailable; host context stays unchanged. */
    });
  };
}
