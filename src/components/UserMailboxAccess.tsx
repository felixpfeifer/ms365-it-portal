import { useEffect, useState } from 'react';
import { Badge, Button, Spinner, Text } from '@fluentui/react-components';
import { getUserMailboxAccess } from '../api/exchange';
import { errMsg } from '../utils/format';

export function UserMailboxAccess({ upn }: { upn: string }) {
  const [requested, setRequested] = useState(0);
  const [loading, setLoading] = useState(false);
  const [data, setData] = useState<Awaited<ReturnType<typeof getUserMailboxAccess>>>();
  const [error, setError] = useState('');
  useEffect(() => {
    if (!requested) return;
    let active = true;
    setLoading(true);
    setError('');
    setData(undefined);
    getUserMailboxAccess(upn)
      .then((result) => {
        if (active) setData(result);
      })
      .catch((e) => {
        if (active) setError(errMsg(e));
      })
      .finally(() => {
        if (active) setLoading(false);
      });
    return () => {
      active = false;
    };
  }, [upn, requested]);
  return (
    <section>
      <h4>Mailbox access</h4>
      <Text as="p" size={200} className="muted">
        Direct Full Access and Send As grants, including shared mailboxes. Access through groups, Send on Behalf, and
        individual folders is not included. Groups and Teams are listed below.
      </Text>
      <Button size="small" disabled={loading} onClick={() => setRequested((n) => n + 1)}>
        {requested ? 'Refresh mailbox access' : 'Load mailbox access'}
      </Button>
      {loading && <Spinner size="tiny" label="Checking mailbox permissions…" />}
      {error && (
        <Text as="p" className="error-text">
          {error}
        </Text>
      )}
      {!!data?.errors.length && (
        <details className="error-text">
          <summary>Incomplete overview: {data.errors.length} permission checks failed</summary>
          {data.errors.map((message, i) => (
            <p key={i}>{message}</p>
          ))}
        </details>
      )}
      {data && !data.access.length && (
        <Text as="p" className="muted">
          {data.errors.length ? 'No grants found in the successful checks.' : 'No direct mailbox grants found.'}
        </Text>
      )}
      <dl className="user-panel__fields">
        {data?.access.map(({ mailbox, rights }) => (
          <div key={mailbox.Guid}>
            <dt>
              {mailbox.DisplayName}
              <br />
              <Text size={200}>{mailbox.PrimarySmtpAddress}</Text>
            </dt>
            <dd className="chips">
              <Badge appearance="outline">{mailbox.RecipientTypeDetails}</Badge>
              {rights.map((right) => (
                <Badge key={right} appearance="tint">
                  {right}
                </Badge>
              ))}
            </dd>
          </div>
        ))}
      </dl>
    </section>
  );
}
