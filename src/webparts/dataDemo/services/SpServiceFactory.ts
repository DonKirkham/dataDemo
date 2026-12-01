// ABOUTME: Picks the ISpService for a transport/endpoint pair. Every pair has its own class;
// ABOUTME: this file only decides which one to construct and hands it the SPFx pieces it needs.

import { WebPartContext } from '@microsoft/sp-webpart-base';
import { ISpService } from '../models/ISpService';
import { Transport, Endpoint, ISiteInfo } from '../models/IDemoSelection';
import { SpfxSharePointService } from './SpfxSharePointService';
import { PnPjsSharePointService } from './PnPjsSharePointService';
import { SpfxGraphService } from './SpfxGraphService';
import { PnPjsGraphService } from './PnPjsGraphService';
import { SpfxAzureFunctionService } from './SpfxAzureFunctionService';
import { PnPjsAzureFunctionService } from './PnPjsAzureFunctionService';
import { SpfxEntraAppService } from './SpfxEntraAppService';
import { PnPjsEntraAppService } from './PnPjsEntraAppService';

// Configuration for the elevated Azure Functions API (apiDemo). Public and
// mutable so the web part can refresh it from the property pane between renders.
export interface IApiConfig {
  baseUrl: string;
  resourceUri: string;
}

export class SpServiceFactory {
  constructor(
    private context: WebPartContext,
    public api: IApiConfig
  ) {}

  // `useCache` is PnPjs-only: it adds the Caching behavior to the spfi/graphfi instance.
  public async createSpService(
    transport: Transport,
    endpoint: Endpoint,
    site: ISiteInfo,
    useCache: boolean
  ): Promise<ISpService> {
    const ctx = this.context;

    if (transport === 'SPFx') {
      switch (endpoint) {
        case 'SharePoint':
          return new SpfxSharePointService(ctx.spHttpClient, site.url);
        case 'MS Graph (SP)':
          return new SpfxGraphService(await ctx.msGraphClientFactory.getClient('3'), site.id);
        case 'Azure Function':
          return new SpfxAzureFunctionService(ctx.httpClient, this.api.baseUrl, site.url);
        case 'Entra App':
          return new SpfxEntraAppService(
            await ctx.aadHttpClientFactory.getClient(this.api.resourceUri), this.api.baseUrl, site.url);
      }
    }

    if (transport === 'PnPjs') {
      switch (endpoint) {
        case 'SharePoint':
          return new PnPjsSharePointService(ctx, site.url, useCache);
        case 'MS Graph (SP)':
          return new PnPjsGraphService(ctx, site.id, useCache);
        case 'Azure Function':
          return new PnPjsAzureFunctionService(this.api.baseUrl, site.url);
        case 'Entra App': {
          const tokenProvider = await ctx.aadTokenProviderFactory.getTokenProvider();
          const token = await tokenProvider.getToken(this.api.resourceUri);
          return new PnPjsEntraAppService(this.api.baseUrl, site.url, token);
        }
      }
    }

    throw new Error(`Unsupported SharePoint combination: ${transport} + ${endpoint}`);
  }
}
