// ABOUTME: SPFx + MS Graph (Explorer): free-form GET against any Graph v1.0 path via MSGraphClientV3.
// ABOUTME: Returns the raw JSON so the GraphExplorer panel can show exactly what Graph sent back.

import { MSGraphClientV3 } from '@microsoft/sp-http';

export class SpfxGraphExplorerService {
  constructor(private graphClient: MSGraphClientV3) {}

  public async runQuery(path: string): Promise<unknown> {
    return await this.graphClient.api(path).version('v1.0').get();
  }
}
