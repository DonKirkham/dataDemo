// ABOUTME: Anonymous external API calls using @pnp/queryable with BrowserFetch behavior.
// ABOUTME: Demonstrates PnPjs composable pipeline for public endpoints without SharePoint context.

import { Queryable } from '@pnp/queryable';
import { BrowserFetch, JSONParse, ResolveOnData, RejectOnError } from '@pnp/queryable';

export interface IJoke {
  setup: string;
  punchline: string;
}

// JokeAPI v2 two-part joke. `safe-mode` filters out anything unfit for a
// conference screen; CORS is open (Access-Control-Allow-Origin: *).
interface IJokeResponse {
  setup: string;
  delivery: string;
}

const JOKE_URL = 'https://v2.jokeapi.dev/joke/Any?safe-mode&type=twopart';

export class PnPjsAnonymousService {
  public readonly url = JOKE_URL;

  public async getJoke(): Promise<IJoke> {
    const q = new Queryable(this.url);
    q.using(BrowserFetch(), RejectOnError(), ResolveOnData(), JSONParse());
    // Strip PnPjs tracking header to avoid CORS preflight on external APIs
    q.on.pre(async (url, init, result) => {
      const headers = init.headers as Record<string, string> | undefined;
      if (headers) {
        delete headers['X-PnPjs-RequestId'];
      }
      return [url, init, result];
    });

    const joke: IJokeResponse = await q();
    return { setup: joke.setup, punchline: joke.delivery };
  }
}
