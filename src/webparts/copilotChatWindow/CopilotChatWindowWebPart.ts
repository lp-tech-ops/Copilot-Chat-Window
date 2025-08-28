import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { ThemeProvider, ThemeChangedEventArgs, IReadonlyTheme } from '@microsoft/sp-component-base';

import CopilotChatWindow, { ICopilotChatWindowProps } from './components/CopilotChatWindow';

export interface ICopilotChatWindowWebPartProps {
  botId?: string;
  buttonLabel?: string;
  debugBotUrl?: string;
}

export default class CopilotChatWindowWebPart
  extends BaseClientSideWebPart<ICopilotChatWindowWebPartProps> {

  private _themeProvider: ThemeProvider;
  private _themeVariant?: IReadonlyTheme;

  public async onInit(): Promise<void> {
    this._themeProvider = this.context.serviceScope.consume(ThemeProvider.serviceKey);
    this._themeVariant = this._themeProvider.tryGetTheme();
    this._themeProvider.themeChangedEvent.add(this, this._onThemeChanged);
    return super.onInit();
  }

  public render(): void {
    const element: React.ReactElement<ICopilotChatWindowProps> = React.createElement(CopilotChatWindow, {
      spfxContext: this.context,
      theme: this._themeVariant,
      botId: (this.properties.botId || '').trim(),
      buttonLabel: this.properties.buttonLabel,
      debugBotUrl: (this.properties.debugBotUrl || '').trim() || undefined
    });

    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
    this._themeProvider?.themeChangedEvent.remove(this, this._onThemeChanged);
  }

  private _onThemeChanged = (args: ThemeChangedEventArgs): void => {
    this._themeVariant = args.theme;
    this.render();
  };

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: 'Configure Copilot chat launcher' },
          groups: [
            {
              groupName: 'Target bot config',
              groupFields: [
                PropertyPaneTextField('botId', {
                  label: 'Bot ID (BotID column in CopilotAgentConfig)',
                  placeholder: 'e.g. hr-bot, sales-01…'
                }),
                PropertyPaneTextField('buttonLabel', {
                  label: 'Launcher label (optional)',
                  placeholder: 'Open Copilot'
                })
              ]
            },
            {
              groupName: 'Debug',
              groupFields: [
                PropertyPaneTextField('debugBotUrl', {
                  label: 'Direct bot URL override (optional)',
                  description: 'Skips list lookup and MSAL for quick testing.'
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
