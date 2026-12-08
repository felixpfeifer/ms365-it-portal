import { createContext, useCallback, useContext, useState, type ReactNode } from 'react';
import { MessageBar, MessageBarBody, MessageBarTitle, MessageBarActions, Button } from '@fluentui/react-components';
import { Dismiss20Regular } from '@fluentui/react-icons';

type Intent = 'success' | 'error' | 'warning' | 'info';
interface Note {
  id: number;
  intent: Intent;
  title?: string;
  text: string;
}

const Ctx = createContext<(intent: Intent, text: string, title?: string) => void>(() => {});

export const useNotify = () => useContext(Ctx);

export function NotifyProvider({ children }: { children: ReactNode }) {
  const [notes, setNotes] = useState<Note[]>([]);
  const dismiss = (id: number) => setNotes((n) => n.filter((x) => x.id !== id));
  const notify = useCallback((intent: Intent, text: string, title?: string) => {
    const id = Date.now() + Math.random();
    setNotes((n) => [...n, { id, intent, text, title }]);
    if (intent !== 'error') setTimeout(() => dismiss(id), 6000);
  }, []);

  return (
    <Ctx.Provider value={notify}>
      {children}
      <div className="toasts">
        {notes.map((n) => (
          <MessageBar key={n.id} intent={n.intent} layout="multiline">
            <MessageBarBody>
              {n.title && <MessageBarTitle>{n.title}</MessageBarTitle>}
              {n.text}
            </MessageBarBody>
            <MessageBarActions
              containerAction={
                <Button appearance="transparent" icon={<Dismiss20Regular />} onClick={() => dismiss(n.id)} />
              }
            />
          </MessageBar>
        ))}
      </div>
    </Ctx.Provider>
  );
}
