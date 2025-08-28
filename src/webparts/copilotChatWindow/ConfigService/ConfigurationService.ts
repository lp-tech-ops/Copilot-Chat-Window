// ConfigurationService.ts
import { MSGraphClientV3 } from '@microsoft/sp-http';
import { Log } from '@microsoft/sp-core-library';
import { WebPartContext } from '@microsoft/sp-webpart-base';

const LOG_SOURCE: string = 'ConfigurationService';

export interface ICoPilotConfiguration {
  botURL: string;
  botName?: string;
  buttonLabel?: string;
  botAvatarImage?: string;
  botAvatarInitials?: string;
  greet?: boolean;
  customScope: string;
  clientID: string;
  authority: string;
  cacheTimeout?: number;        // minutes
  errorRetryAttempts?: number;  // overrides default retries once config is known
}

export interface IConfigSelector {
  /** Value stored in the list column "BotID" (Single line of text or Number). */
  botId?: string | number;
}

/**
 * Configuration service that can:
 *  - Read a specific row from the CopilotAgentConfig list by BotID (per-instance config)
 *  - Fall back to the "latest" item if no selector is provided
 *  - Fall back to a tenant-wide extension config if the list is unavailable
 *  - Cache configs per site + selector in localStorage with TTL
 */
export class ConfigurationService {
  private context: WebPartContext;
  private graphClient: MSGraphClientV3 | undefined;

  private static CONFIG_LIST_NAME = 'CopilotAgentConfig';
  private static CACHE_PREFIX = 'CHATBOT_CONFIG_CACHE_V2';
  private static DEFAULT_CACHE_TIMEOUT = 30; // minutes
  private static DEFAULT_RETRY_ATTEMPTS = 3;
  private static DEFAULT_RETRY_DELAY = 1000; // ms

  constructor(context: WebPartContext) {
    this.context = context;
  }

  /** Ensure MS Graph client is available */
  private async ensureGraphClient(): Promise<void> {
    if (!this.graphClient) {
      this.graphClient = await this.context.msGraphClientFactory.getClient('3');
    }
  }

  /** Main entry: get configuration, optionally scoped by a selector (botId) */
  public async getConfiguration(selector?: IConfigSelector): Promise<ICoPilotConfiguration> {
    const cacheKey = await this.buildCacheKey(selector);

    try {
      // 1) Try cache first
      const cached = this.getFromCache(cacheKey);
      if (cached) {
        Log.info(LOG_SOURCE, `Returned configuration from cache [${cacheKey}]`);
        return cached;
      }

      // 2) Try list (scoped by selector when provided)
      await this.ensureGraphClient();

      const listConfig = await this.getConfigFromListWithRetry(selector);
      if (listConfig) {
        this.updateCache(cacheKey, listConfig);
        return listConfig;
      }

      // 3) Fallback to tenant-wide extension
      const tenantConfig = await this.getConfigFromTenantExtensionWithRetry();
      if (tenantConfig) {
        this.updateCache(cacheKey, tenantConfig);
        return tenantConfig;
      }

      throw new Error('No valid configuration found from list or tenant extension.');
    } catch (error: any) {
      Log.error(LOG_SOURCE, new Error(`getConfiguration failed: ${error?.message ?? error}`));
      // 4) Last-resort fallback: return cached value even if expired (if any)
      const fallback = this.getFallbackConfiguration(cacheKey);
      if (fallback) {
        return fallback;
      }
      throw error;
    }
  }

  // ---------------------------
  // Graph list retrieval (with retry)
  // ---------------------------

  private async getConfigFromListWithRetry(selector?: IConfigSelector): Promise<ICoPilotConfiguration | null> {
    // Use static default; once we have a config we can honor per-config retries on subsequent calls.
    const retryAttempts = ConfigurationService.DEFAULT_RETRY_ATTEMPTS;

    for (let attempt = 0; attempt < retryAttempts; attempt++) {
      try {
        const config = await this.getConfigFromList(selector);
        if (config) return config;
        break; // nothing found; no point retrying
      } catch (error: any) {
        if (attempt === retryAttempts - 1) {
          Log.error(LOG_SOURCE, new Error(`getConfigFromList exhausted retries: ${error?.message ?? error}`));
          throw error;
        }
        const delayMs = ConfigurationService.DEFAULT_RETRY_DELAY * Math.pow(2, attempt);
        await this.delay(delayMs);
      }
    }
    return null;
  }

  private async getConfigFromList(selector?: IConfigSelector): Promise<ICoPilotConfiguration | null> {
    try {
      const listExists = await this.checkIfListExists();
      if (!listExists) {
        Log.info(LOG_SOURCE, `List "${ConfigurationService.CONFIG_LIST_NAME}" does not exist`);
        return null;
      }

      const siteId = this.context.pageContext.site.id.toString();
      const listId = await this.getListId();
      if (!listId) return null;

      // If botId provided, filter by fields/BotID
      if (selector?.botId !== undefined && selector?.botId !== null && selector?.botId !== '') {
        const raw = String(selector.botId);
        const isNumber = typeof selector.botId === 'number' || /^\d+$/.test(raw);
        const valueForFilter = isNumber ? raw : `'${raw.replace(/'/g, "''")}'`;
        const filter = `fields/BotID eq ${valueForFilter}`;

        const response: any = await this.graphClient!
          .api(`/sites/${siteId}/lists/${listId}/items`)
          .expand('fields')
          .filter(filter)
          .top(1)
          .get();

        if (!response?.value?.length) {
          Log.warn(LOG_SOURCE, `No configuration row matched BotID=${raw}`);
          return null;
        }
        return this.mapListItemToConfig(response.value[0].fields);
      }

      // Fallback behavior: latest item (original behavior)
      const response: any = await this.graphClient!
        .api(`/sites/${siteId}/lists/${listId}/items`)
        .expand('fields')
        .orderby('fields/Modified desc')
        .top(1)
        .get();

      if (!response?.value?.length) return null;
      return this.mapListItemToConfig(response.value[0].fields);
    } catch (error: any) {
      Log.error(LOG_SOURCE, new Error(`Error getting configuration from list: ${error?.message ?? error}`));
      return null;
    }
  }

  private async checkIfListExists(): Promise<boolean> {
    try {
      const siteId = this.context.pageContext.site.id.toString();
      const response: any = await this.graphClient!
        .api(`/sites/${siteId}/lists`)
        .filter(`displayName eq '${ConfigurationService.CONFIG_LIST_NAME}'`)
        .get();

      return !!(response?.value && response.value.length > 0);
    } catch {
      return false;
    }
  }

  private async getListId(): Promise<string | null> {
    try {
      const siteId = this.context.pageContext.site.id.toString();
      const response: any = await this.graphClient!
        .api(`/sites/${siteId}/lists`)
        .filter(`displayName eq '${ConfigurationService.CONFIG_LIST_NAME}'`)
        .select('id')
        .get();

      if (response?.value?.length > 0) {
        return response.value[0].id;
      }
      return null;
    } catch (error: any) {
      Log.error(LOG_SOURCE, new Error(`Error getting list ID: ${error?.message ?? error}`));
      return null;
    }
  }

  // ---------------------------
  // Tenant-wide extension fallback (with retry)
  // ---------------------------

  private async getConfigFromTenantExtensionWithRetry(): Promise<ICoPilotConfiguration | null> {
    const retryAttempts = ConfigurationService.DEFAULT_RETRY_ATTEMPTS;

    for (let attempt = 0; attempt < retryAttempts; attempt++) {
      try {
        const config = await this.getConfigFromTenantExtension();
        if (config) return config;
        break;
      } catch (error: any) {
        if (attempt === retryAttempts - 1) {
          Log.error(LOG_SOURCE, new Error(`Tenant extension retries exhausted: ${error?.message ?? error}`));
          throw error;
        }
        const delayMs = ConfigurationService.DEFAULT_RETRY_DELAY * Math.pow(2, attempt);
        await this.delay(delayMs);
      }
    }
    return null;
  }

  private async getConfigFromTenantExtension(): Promise<ICoPilotConfiguration | null> {
    try {
      // Replace with your real App (Enterprise Application / App Registration) ID if different
      const appId = '7c2dbe76-c0b8-46d2-a4a2-1b20e50b3df7';

      const response: any = await this.graphClient!
        .api(`/applications/${appId}`)
        .select('appDefinition')
        .get();

      if (!response || !response.appDefinition) {
        return null;
      }

      const appDefinition = JSON.parse(response.appDefinition);
      if (!appDefinition?.tenantwideExtension?.properties) {
        return null;
      }

      const config = JSON.parse(appDefinition.tenantwideExtension.properties);
      return this.validateConfig(config);
    } catch (error: any) {
      Log.error(LOG_SOURCE, new Error(`Error getting tenant extension config: ${error?.message ?? error}`));
      return null;
    }
  }

  // ---------------------------
  // Mapping & validation
  // ---------------------------

  private mapListItemToConfig(fields: any): ICoPilotConfiguration {
    return {
      botURL: fields.BotURL,
      botName: fields.Title,
      buttonLabel: fields.ButtonLabel,
      botAvatarImage: fields.BotAvatarImage,
      botAvatarInitials: fields.BotAvatarInitials,
      greet: fields.Greet,
      customScope: fields.CustomScope,
      clientID: fields.ClientID,
      authority: fields.Authority,
      cacheTimeout: fields.CacheTimeout,
      errorRetryAttempts: fields.ErrorRetryAttempts
    };
  }

  private validateConfig(config: any): ICoPilotConfiguration {
    if (!config.botURL || !config.clientID || !config.authority || !config.customScope) {
      throw new Error('Invalid configuration: missing required fields (botURL, clientID, authority, customScope).');
    }
    return config as ICoPilotConfiguration;
  }

  // ---------------------------
  // Caching (localStorage)
  // ---------------------------

  /** Build a cache key that scopes by site + list name + selector (botId) */
  private async buildCacheKey(selector?: IConfigSelector): Promise<string> {
    const siteId = this.context.pageContext.site.id.toString();
    const sel = selector?.botId !== undefined && selector?.botId !== null && selector?.botId !== ''
      ? `bot:${String(selector.botId)}`
      : 'latest';
    return `${ConfigurationService.CACHE_PREFIX}::site:${siteId}::list:${ConfigurationService.CONFIG_LIST_NAME}::${sel}`;
  }

  private getFromCache(cacheKey: string): ICoPilotConfiguration | null {
    try {
      const raw = localStorage.getItem(cacheKey);
      if (!raw) return null;

      const { config, timestamp } = JSON.parse(raw);
      if (!config || !timestamp) return null;

      const now = Date.now();
      const ttlMinutes = (config.cacheTimeout ?? ConfigurationService.DEFAULT_CACHE_TIMEOUT);
      const ttlMs = ttlMinutes * 60 * 1000;

      if (now - timestamp > ttlMs) {
        Log.info(LOG_SOURCE, `Cache expired for [${cacheKey}]`);
        return null;
      }
      return config as ICoPilotConfiguration;
    } catch {
      Log.warn(LOG_SOURCE, `Failed to parse cache for [${cacheKey}]`);
      return null;
    }
  }

  private updateCache(cacheKey: string, config: ICoPilotConfiguration): void {
    try {
      const payload = JSON.stringify({
        config,
        timestamp: Date.now()
      });
      localStorage.setItem(cacheKey, payload);

      // Optional: also maintain a legacy/global key for backward compatibility
      localStorage.setItem(ConfigurationService.CACHE_PREFIX, payload);
    } catch {
      Log.warn(LOG_SOURCE, `Failed to update cache for [${cacheKey}]`);
    }
  }

  /** Return cached config even if expired (last-known-good) */
  private getFallbackConfiguration(cacheKey: string): ICoPilotConfiguration | null {
    try {
      const scoped = localStorage.getItem(cacheKey);
      if (scoped) {
        const { config } = JSON.parse(scoped);
        if (config) {
          Log.info(LOG_SOURCE, `Using fallback (stale) configuration from scoped cache [${cacheKey}]`);
          return config as ICoPilotConfiguration;
        }
      }

      const legacy = localStorage.getItem(ConfigurationService.CACHE_PREFIX);
      if (legacy) {
        const { config } = JSON.parse(legacy);
        if (config) {
          Log.info(LOG_SOURCE, 'Using fallback (stale) configuration from legacy cache');
          return config as ICoPilotConfiguration;
        }
      }
    } catch {
      Log.error(LOG_SOURCE, new Error('Failed to read fallback configuration from cache.'));
    }
    return null;
  }

  // ---------------------------
  // Utils
  // ---------------------------

  private delay(ms: number): Promise<void> {
    return new Promise(resolve => setTimeout(resolve, ms));
  }
}