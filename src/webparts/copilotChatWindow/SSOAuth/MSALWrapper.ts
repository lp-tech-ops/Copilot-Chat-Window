import {
  PublicClientApplication,
  AccountInfo,
  SsoSilentRequest,
  SilentRequest,
  PopupRequest,
  RedirectRequest,
  LogLevel
} from '@azure/msal-browser';
import { Log } from '@microsoft/sp-core-library';
import { WebPartContext } from '@microsoft/sp-webpart-base';

import {
  ConfigurationService,
  IConfigSelector,
  ICoPilotConfiguration
} from '../ConfigService/ConfigurationService';

const LOG_SOURCE = 'MSALWrapper';

const _msalRegistry: Record<string, PublicClientApplication> = {};

export class MSALWrapper {
  private context: WebPartContext;
  private configService: ConfigurationService;
  private selector?: IConfigSelector;

  private config: ICoPilotConfiguration | null = null;
  private msalApp: PublicClientApplication | null = null;
  private accountCacheKey: string | null = null;

  constructor(context: WebPartContext, configService: ConfigurationService, selector?: IConfigSelector) {
    this.context = context;
    this.configService = configService;
    this.selector = selector;
  }

  public async init(): Promise<void> {
    this.config = await this.configService.getConfiguration(this.selector);
    const { clientID, authority } = this.config;

    const msalKey = this.getMsalKey(clientID, authority);
    this.accountCacheKey = this.getAccountCacheKey(msalKey, this.selector);

    if (_msalRegistry[msalKey]) {
      this.msalApp = _msalRegistry[msalKey];
    } else {
      const msalConfig = {
        auth: {
          clientId: clientID,
          authority,
          navigateToLoginRequestUrl: false
        },
        cache: { cacheLocation: 'localStorage', storeAuthStateInCookie: false },
        system: {
          loggerOptions: {
            loggerCallback: (level: LogLevel, message: string, containsPii: boolean) => {
              if (containsPii) return;
              switch (level) {
                case LogLevel.Error: Log.error(LOG_SOURCE, new Error(message)); break;
                case LogLevel.Warning: Log.warn(LOG_SOURCE, message); break;
                default: Log.info(LOG_SOURCE, message);
              }
            },
            logLevel: LogLevel.Warning
          }
        }
      };

      this.msalApp = new PublicClientApplication(msalConfig);
      await this.msalApp.initialize();
      _msalRegistry[msalKey] = this.msalApp;
    }

    const restored = this.restoreActiveAccount();
    if (restored) {
      this.msalApp.setActiveAccount(restored);
    } else {
      const accounts = this.msalApp.getAllAccounts();
      if (accounts.length === 1) {
        this.msalApp.setActiveAccount(accounts[0]);
        this.persistActiveAccount(accounts[0]);
      }
    }
  }

  public async getAccessToken(): Promise<string> {
    if (!this.msalApp || !this.config) {
      throw new Error('MSALWrapper not initialized. Call init() first.');
    }

    const scopes = splitScopes(this.config.customScope);

    const active = this.msalApp.getActiveAccount();
    if (active) {
      try {
        const result = await this.msalApp.acquireTokenSilent(makeSilentRequest(scopes, active));
        return result.accessToken;
      } catch (err) {
        Log.warn(LOG_SOURCE, `Silent token with active account failed: ${stringifyErr(err)}`);
      }
    }

    const loginHint = this.getLoginHint();
    if (loginHint) {
      try {
        const ssoReq: SsoSilentRequest = { loginHint, scopes };
        const result = await this.msalApp.ssoSilent(ssoReq);
        this.msalApp.setActiveAccount(result.account!);
        this.persistActiveAccount(result.account!);
        return result.accessToken;
      } catch (err) {
        Log.warn(LOG_SOURCE, `ssoSilent failed (loginHint=${loginHint}): ${stringifyErr(err)}`);
      }
    }

    const accounts = this.msalApp.getAllAccounts();
    for (let i = 0; i < accounts.length; i++) {
      const acc = accounts[i];
      try {
        const result = await this.msalApp.acquireTokenSilent(makeSilentRequest(scopes, acc));
        this.msalApp.setActiveAccount(acc);
        this.persistActiveAccount(acc);
        return result.accessToken;
      } catch { /* try next */ }
    }

    try {
      const popupReq: PopupRequest = { scopes, loginHint };
      const result = await this.msalApp.acquireTokenPopup(popupReq);
      this.msalApp.setActiveAccount(result.account!);
      this.persistActiveAccount(result.account!);
      return result.accessToken;
    } catch (popupErr) {
      Log.warn(LOG_SOURCE, `acquireTokenPopup failed: ${stringifyErr(popupErr)}`);
      const redirectReq: RedirectRequest = { scopes, loginHint };
      await this.msalApp.acquireTokenRedirect(redirectReq);
      throw new Error('Interactive redirect initiated. Try again after the page returns.');
    }
  }

  public signOutCurrent(): void {
    if (!this.msalApp) return;
    try {
      const active = this.msalApp.getActiveAccount();
      if (active) {
        this.msalApp.logoutPopup?.({ account: active }).catch(() => { /* ignore */ });
      }
    } finally {
      this.clearPersistedAccount();
      this.msalApp.setActiveAccount(null);
    }
  }

  public getActiveAccount(): AccountInfo | null {
    return this.msalApp?.getActiveAccount() ?? null;
  }

  private getMsalKey(clientId: string, authority: string): string {
    return `msal:${clientId}::${authority}`;
  }

  private getAccountCacheKey(msalKey: string, selector?: IConfigSelector): string {
    const botPart =
      selector?.botId !== undefined && selector?.botId !== null && selector?.botId !== ''
        ? `bot:${String(selector.botId)}`
        : 'bot:latest';
    const siteId = this.context.pageContext.site.id.toString();
    return `MSAL_ACTIVE_ACCOUNT::${siteId}::${msalKey}::${botPart}`;
  }

  private persistActiveAccount(account: AccountInfo): void {
    if (!this.accountCacheKey) return;
    try { localStorage.setItem(this.accountCacheKey, account.homeAccountId); } catch { /* ignore */ }
  }

  private restoreActiveAccount(): AccountInfo | null {
    if (!this.msalApp || !this.accountCacheKey) return null;
    try {
      const id = localStorage.getItem(this.accountCacheKey);
      if (!id) return null;
      const accounts: AccountInfo[] = this.msalApp.getAllAccounts();
      let found: AccountInfo | null = null;
      for (let i = 0; i < accounts.length; i++) {
        const a = accounts[i];
        if (a.homeAccountId === id) { found = a; break; }
      }
      return found;
    } catch {
      return null;
    }
  }

  private clearPersistedAccount(): void {
    if (!this.accountCacheKey) return;
    try { localStorage.removeItem(this.accountCacheKey); } catch { /* ignore */ }
  }

  private getLoginHint(): string | undefined {
    const u = this.context.pageContext.user as any;
    return (u?.email || u?.loginName || '').toString() || undefined;
  }
}

function splitScopes(scopeString: string): string[] {
  return (scopeString || '').split(/[\s,]+/).map(s => s.trim()).filter(Boolean);
}

function makeSilentRequest(scopes: string[], account: AccountInfo): SilentRequest {
  return { account, scopes, forceRefresh: false };
}

function stringifyErr(err: any): string {
  try {
    if (typeof err === 'string') return err;
    if (err?.message) return err.message;
    return JSON.stringify(err);
  } catch {
    return 'Unknown error';
  }
}
