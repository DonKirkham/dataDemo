// ABOUTME: The "Anonymous" approach: call a public API with no auth, via SPFx HttpClient or PnPjs.
// ABOUTME: Builds the joke service for the chosen transport and shows the joke with a delayed punchline.

import * as React from 'react';
import { HttpClient } from '@microsoft/sp-http';
import styles from './JokePanel.module.scss';
import { SpfxAnonymousService } from '../../services/SpfxAnonymousService';
import { PnPjsAnonymousService } from '../../services/PnPjsAnonymousService';
import { Logger } from '../../utilities/logger';
import {
  DefaultButton,
  MessageBar,
  MessageBarType,
  Spinner,
  SpinnerSize,
  Stack
} from '@fluentui/react';

interface IJokePanelProps {
  transport: 'SPFx' | 'PnPjs';
  httpClient: HttpClient;
}

const JokePanel = (props: IJokePanelProps): React.ReactElement => {
  const service = React.useMemo(
    () => props.transport === 'SPFx'
      ? new SpfxAnonymousService(props.httpClient)
      : new PnPjsAnonymousService(),
    [props.transport, props.httpClient]
  );

  const [joke, setJoke] = React.useState({ setup: '', punchline: '' });
  const [loading, setLoading] = React.useState(true);
  const [error, setError] = React.useState<string | undefined>(undefined);

  const loadJoke = React.useCallback((): void => {
    setLoading(true);
    setError(undefined);

    Logger.info(`loadJoke: GET ${service.url}`);

    service.getJoke().then((j) => {
      Logger.debug('loadJoke: received joke', j);
      setJoke(j);
      setLoading(false);
    }).catch((err: Error) => {
      Logger.error(`loadJoke failed: ${err.message}`, err);
      setLoading(false);
      setError(`Failed to fetch joke: ${err.message}`);
    });
  }, [service]);

  React.useEffect(() => {
    loadJoke();
  }, [loadJoke]);

  return (
    <>
      {error && (
        <MessageBar
          messageBarType={MessageBarType.error}
          onDismiss={() => setError(undefined)}
          data-automation-id="dataDemo-message-error"
        >
          {error}
        </MessageBar>
      )}

      {loading ? (
        <div className={styles.jokePanel} data-automation-id="dataDemo-container-joke">
          <Spinner size={SpinnerSize.large} label="Fetching joke..." data-automation-id="dataDemo-spinner-loading" />
        </div>
      ) : (
        // Next Joke flips `loading`, which unmounts this subtree for the spinner
        // and mounts it fresh when the joke arrives, so the CSS reveal animations
        // (punchline at 2s, button at 3s) restart every time. No JS timers.
        <>
          <div className={styles.jokePanel} data-automation-id="dataDemo-container-joke">
            <div className={styles.setup} data-automation-id="dataDemo-text-setup">{joke.setup}</div>
            <div className={styles.punchline} data-automation-id="dataDemo-text-punchline">{joke.punchline}</div>
          </div>

          <Stack horizontalAlign="center" className={styles.nextButton}>
            <DefaultButton
              text="Next Joke"
              iconProps={{ iconName: 'Refresh' }}
              onClick={loadJoke}
              data-automation-id="dataDemo-button-nextjoke"
            />
          </Stack>
        </>
      )}
    </>
  );
};

export default JokePanel;
