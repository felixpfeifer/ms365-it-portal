import type { ReactNode } from 'react';
import { MessageBar, MessageBarBody, MessageBarTitle, Title2, Text } from '@fluentui/react-components';

export function PageHeader({ title, subtitle, actions }: { title: string; subtitle?: string; actions?: ReactNode }) {
  return (
    <div className="page-header">
      <div>
        <Title2>{title}</Title2>
        {subtitle && (
          <div>
            <Text className="muted">{subtitle}</Text>
          </div>
        )}
      </div>
      <div className="page-actions">{actions}</div>
    </div>
  );
}

export function ErrorBar({ error, title = 'Request failed' }: { error?: string; title?: string }) {
  if (!error) return null;
  return (
    <MessageBar intent="error" layout="multiline" style={{ marginBottom: 12 }}>
      <MessageBarBody>
        <MessageBarTitle>{title}</MessageBarTitle>
        {error}
      </MessageBarBody>
    </MessageBar>
  );
}

export function StatTile({
  label,
  value,
  hint,
  icon,
}: {
  label: string;
  value: ReactNode;
  hint?: string;
  icon?: ReactNode;
}) {
  return (
    <div className="tile">
      <div className="tile-icon">{icon}</div>
      <div>
        <div className="tile-value">{value}</div>
        <div className="tile-label">{label}</div>
        {hint && <div className="tile-hint">{hint}</div>}
      </div>
    </div>
  );
}
