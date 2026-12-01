// ABOUTME: Anonymous external API calls using SPFx HttpClient (no auth headers).
// ABOUTME: Fetches jokes from a public API to demonstrate unauthenticated HTTP requests.

import { HttpClient, HttpClientResponse } from '@microsoft/sp-http';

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

export class SpfxAnonymousService {
  public readonly url = JOKE_URL;

  constructor(private httpClient: HttpClient) {}

  public async getJoke(): Promise<IJoke> {
    const response: HttpClientResponse = await this.httpClient.get(
      this.url,
      HttpClient.configurations.v1
    );

    if (!response.ok) {
      throw new Error(`Failed to fetch joke: ${response.statusText}`);
    }

    const joke: IJokeResponse = await response.json();
    return { setup: joke.setup, punchline: joke.delivery };
  }
}
