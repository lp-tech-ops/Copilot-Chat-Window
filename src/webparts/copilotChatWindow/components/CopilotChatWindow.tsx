import * as React from 'react';
import { useMemo, useState, useCallback, useRef } from 'react';
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import { WebPartContext } from '@microsoft/sp-webpart-base';

import {
  PrimaryButton,
  DefaultButton,
  IconButton,
  Panel,
  PanelType,
  Spinner,
  MessageBar,
  MessageBarType,
  Stack,
  Text
} from '@fluentui/react';

// NOTE: path matches your tree
import { ConfigurationService, ICoPilotConfiguration } from '../ConfigService/ConfigurationService';
import { MSALWrapper } from '../SSOAuth/MSALWrapper';

export interface ICopilotChatWindowProps {
  spfxContext: WebPartContext;
  theme?: IReadonlyTheme;
  botId?: string;
  buttonLabel?: string;
  /** If provided, use this URL directly (skips list + MSAL) */
  debugBotUrl?: string;
}

const PANEL_WIDTH = 'min(calc(100vw * 0.38), 700px)';

const CopilotChatWindow: React.FC<ICopilotChatWindowProps> = (props) => {
  const { spfxContext, theme, botId, buttonLabel, debugBotUrl } = props;

  const [isOpen, setOpen] = useState(false);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [config, setConfig] = useState<ICoPilotConfiguration | null>(null);
  const [token, setToken] = useState<string | null>(null);
  const [chatKey, setChatKey] = useState(0);

  const iframeRef = useRef<HTMLIFrameElement | null>(null);

  const headerBg = theme?.semanticColors?.bodyBackground || 'white';
  const headerText = theme?.semanticColors?.bodyText || '#323130';
  const borderColor = theme?.semanticColors?.bodyDivider || '#edebe9';

  const configService = useMemo(() => new ConfigurationService(spfxContext), [spfxContext]);
  const msal = useMemo(
    () => new MSALWrapper(spfxContext, configService, botId ? { botId } : undefined),
    [spfxContext, configService, botId]
  );

  const ensureConfigLoaded = useCallback(async () => {
    if (config) return;
    setBusy(true);
    setError(null);
    try {
      let cfg: ICoPilotConfiguration;
      if (debugBotUrl) {
        cfg = {
          botURL: debugBotUrl,
          clientID: 'debug',
          authority: 'debug',
          customScope: 'user.read'
        } as ICoPilotConfiguration;
      } else {
        cfg = await configService.getConfiguration(botId ? { botId } : undefined);
      }
      setConfig(cfg);

      // Acquire token only if not in debug; we'll send via postMessage on load.
      if (cfg.clientID !== 'debug') {
        await msal.init();
        const tk = await msal.getAccessToken();
        setToken(tk);
      }
    } catch (e: any) {
      setError(e?.message || 'Failed to load configuration.');
    } finally {
      setBusy(false);
    }
  }, [config, configService, msal, botId, debugBotUrl]);

  const onOpen = async () => {
    setOpen(true);
    await ensureConfigLoaded();
  };

  const onDismiss = () => setOpen(false);
  const onNewConversation = () => setChatKey(k => k + 1);

  const btnLabel = buttonLabel || 'Open Copilot';

  // IMPORTANT: Do not append token to URL. Use embed URL exactly as provided.
  const iframeSrc = React.useMemo(() => (config ? config.botURL : ''), [config]);

  // Optional: hand off token post-load if your embed supports it
  const onIframeLoad = useCallback(() => {
    if (!token || !config || !iframeRef.current) return;
    try {
      const targetOrigin = new URL(config.botURL, window.location.origin).origin;
      iframeRef.current.contentWindow?.postMessage(
        { type: 'spfx-copilot-auth', accessToken: token },
        targetOrigin
      );
    } catch {
      /* ignore */
    }
  }, [token, config]);

  return (
    <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
      <PrimaryButton text={btnLabel} onClick={onOpen} iconProps={{ iconName: 'ChatBot' }} />
      {isOpen && (
        <DefaultButton text="New conversation" iconProps={{ iconName: 'Add' }} onClick={onNewConversation} />
      )}

      <Panel
        isOpen={isOpen}
        onDismiss={onDismiss}
        type={PanelType.custom}
        customWidth={PANEL_WIDTH}
        isBlocking={false}
        isLightDismiss={true}
        hasCloseButton={true}
        onRenderHeader={() => (
          <div
            style={{
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'space-between',
              background: headerBg,
              borderBottom: `1px solid ${borderColor}`,
              padding: '8px 12px'
            }}
          >
            <Text variant="large" styles={{ root: { color: headerText, fontWeight: 600 } }}>
              {config?.botName || 'Copilot'}
            </Text>
            <div style={{ display: 'flex', gap: 6 }}>
              <IconButton iconProps={{ iconName: 'Refresh' }} title="New conversation" onClick={onNewConversation} />
              <IconButton iconProps={{ iconName: 'Cancel' }} title="Close" onClick={onDismiss} />
            </div>
          </div>
        )}
      >
        <div
          style={{
            height: 'calc(100vh - 120px)',
            display: 'flex',
            flexDirection: 'column',
            background: theme?.semanticColors?.bodyBackground || 'white'
          }}
        >
          {busy && (
            <div style={{ display: 'grid', placeItems: 'center', height: '100%' }}>
              <Stack horizontalAlign="center" tokens={{ childrenGap: 8 }}>
                <Spinner label="Preparing your Copilot…" />
                <Text>Loading configuration{botId ? ` for ${botId}` : ''}…</Text>
              </Stack>
            </div>
          )}

          {!!error && !busy && (
            <MessageBar messageBarType={MessageBarType.error} isMultiline={false}>
              {error}
            </MessageBar>
          )}

          {!busy && !error && config && (
            <iframe
              ref={iframeRef}
              key={chatKey}
              title={config.botName || 'Copilot Chat'}
              src={iframeSrc}
              style={{
                border: 'none',
                width: '100%',
                height: '100%',
                background: theme?.semanticColors?.bodyBackground || 'white'
              }}
              // These allow common chat features (mic/cam, popups for auth, etc.)
              allow="clipboard-read; clipboard-write; camera; microphone; geolocation; autoplay; fullscreen; display-capture"
              sandbox="allow-same-origin allow-scripts allow-forms allow-modals allow-popups allow-popups-to-escape-sandbox"
              onLoad={onIframeLoad}
            />
          )}
        </div>
      </Panel>
    </div>
  );
};

export default CopilotChatWindow;
