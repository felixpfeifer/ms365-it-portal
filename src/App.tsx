import { useEffect, useState } from 'react';
import { NavLink, Navigate, Route, Routes } from 'react-router-dom';
import {
  Avatar,
  Button,
  FluentProvider,
  Menu,
  MenuItem,
  MenuList,
  MenuPopover,
  MenuTrigger,
  Spinner,
  Text,
  Title1,
  Tooltip,
  webDarkTheme,
  webLightTheme,
} from '@fluentui/react-components';
import {
  Board20Regular,
  People20Regular,
  Building20Regular,
  PeopleTeam20Regular,
  Mail20Regular,
  Certificate20Regular,
  Laptop20Regular,
  DatabaseSearch20Regular,
  DataBarVertical20Regular,
  Organization20Regular,
  Code20Regular,
  WeatherMoon20Regular,
  WeatherSunny20Regular,
  ShieldKeyhole24Regular,
} from '@fluentui/react-icons';
import { authMode, initAuth, signIn, signOut, type Account } from './auth/msal';
import { NotifyProvider } from './components/Notify';
import { errMsg } from './utils/format';
import { chartStorageKey, isChart } from './config/chart';
import { configureOnboarding } from './config/onboarding';
import { portal } from './config/portal';
import { portalRequest } from './config/portalClient';
import { cacheRanking } from './config/ranking';
import { configureTags } from './config/tags';
import Dashboard from './pages/Dashboard';
import Users from './pages/Users';
import Departments from './pages/Departments';
import Groups from './pages/Groups';
import Mailboxes from './pages/Mailboxes';
import Licenses from './pages/Licenses';
import Devices from './pages/Devices';
import Inventory from './pages/Inventory';
import Statistics from './pages/Statistics';
import GraphViewer from './pages/GraphViewer';
import Explorer from './pages/Explorer';

const NAV = [
  { to: '/', label: 'Dashboard', icon: <Board20Regular />, el: <Dashboard /> },
  { to: '/users', label: 'Users', icon: <People20Regular />, el: <Users /> },
  { to: '/departments', label: 'Departments', icon: <Building20Regular />, el: <Departments /> },
  { to: '/groups', label: 'Groups', icon: <PeopleTeam20Regular />, el: <Groups /> },
  { to: '/mailboxes', label: 'Mailboxes', icon: <Mail20Regular />, el: <Mailboxes /> },
  { to: '/licenses', label: 'Licenses', icon: <Certificate20Regular />, el: <Licenses /> },
  { to: '/devices', label: 'Devices', icon: <Laptop20Regular />, el: <Devices /> },
  { to: '/inventory', label: 'Inventory', icon: <DatabaseSearch20Regular />, el: <Inventory /> },
  { to: '/statistics', label: 'Statistics', icon: <DataBarVertical20Regular />, el: <Statistics /> },
  { to: '/graph', label: 'Graph viewer', icon: <Organization20Regular />, el: <GraphViewer /> },
  { to: '/explorer', label: 'Graph explorer', icon: <Code20Regular />, el: <Explorer /> },
];

async function prepareAccount(account: Account | null) {
  if (!account) return null;
  const response = await portalRequest('/api/settings').catch((error) => {
    if (portal.hosted) throw error;
  });
  if (!response?.headers.get('Content-Type')?.includes('application/json')) {
    if (portal.hosted) throw new Error('Unable to load the portal settings');
    return account;
  }
  const settings = await response.json();
  if (!response.ok) throw new Error(settings.error?.message ?? 'Unable to load the portal settings');
  configureTags(settings.tags);
  configureOnboarding(settings.onboarding);
  cacheRanking(settings.ranking);
  if (settings.organisationChart !== undefined && !isChart(settings.organisationChart)) {
    throw new Error('Invalid user_data/organisation-chart.json');
  }
  if (isChart(settings.organisationChart)) {
    localStorage.setItem(chartStorageKey, JSON.stringify(settings.organisationChart));
  }
  return account;
}

function BrandIcon() {
  const [unavailable, setUnavailable] = useState(false);
  return portal.icon && !unavailable ? (
    <img
      className="brand-icon"
      src={portal.icon}
      alt=""
      referrerPolicy="no-referrer"
      onError={() => setUnavailable(true)}
    />
  ) : (
    <ShieldKeyhole24Regular className="brand-icon" />
  );
}

export default function App() {
  const [dark, setDark] = useState(() => localStorage.getItem('theme') === 'dark');
  const [account, setAccount] = useState<Account | null>(null);
  const [ready, setReady] = useState(false);
  const [error, setError] = useState<string>();

  useEffect(() => {
    initAuth()
      .then(prepareAccount)
      .then(setAccount)
      .catch((e) => setError(errMsg(e)))
      .finally(() => setReady(true));
  }, []);

  useEffect(() => {
    localStorage.setItem('theme', dark ? 'dark' : 'light');
    document.body.dataset.theme = dark ? 'dark' : 'light';
  }, [dark]);

  const login = async () => {
    setError(undefined);
    try {
      setAccount(await prepareAccount(await signIn()));
    } catch (e) {
      setError(errMsg(e));
    }
  };

  let body;
  if (!ready) body = <Spinner className="center" label="Loading…" />;
  else if (!account)
    body = (
      <div className="login">
        <div className="login-card">
          <BrandIcon />
          <Title1>{portal.name}</Title1>
          <Text>Central administration for Entra ID, Exchange Online and Microsoft 365.</Text>
          {authMode === 'msal' ? (
            <Button appearance="primary" size="large" onClick={login}>
              Sign in with Microsoft
            </Button>
          ) : (
            <>
              <Text>
                Uses your Azure CLI session. Run <code>az login --allow-no-subscriptions</code> in a terminal, then
                retry.
              </Text>
              <Button appearance="primary" size="large" onClick={login}>
                Retry
              </Button>
            </>
          )}
          {error && <Text className="error-text">{error}</Text>}
        </div>
      </div>
    );
  else
    body = (
      <div className="shell">
        <aside className="nav">
          <div className="brand">
            <BrandIcon />
            <span>{portal.name}</span>
          </div>
          {NAV.map((n) => (
            <NavLink key={n.to} to={n.to} end={n.to === '/'} className="nav-item">
              {n.icon}
              <span>{n.label}</span>
            </NavLink>
          ))}
        </aside>
        <div className="main">
          <header className="topbar">
            <Text className="muted">{account.username.split('@')[1]}</Text>
            <div className="spacer" />
            <Tooltip content="Toggle theme" relationship="label">
              <Button
                appearance="subtle"
                icon={dark ? <WeatherSunny20Regular /> : <WeatherMoon20Regular />}
                onClick={() => setDark(!dark)}
              />
            </Tooltip>
            <Menu>
              <MenuTrigger disableButtonEnhancement>
                <Button appearance="subtle">
                  <Avatar name={account.name ?? account.username} size={24} style={{ marginRight: 8 }} />
                  {account.name ?? account.username}
                </Button>
              </MenuTrigger>
              <MenuPopover>
                <MenuList>
                  <MenuItem disabled>{account.username}</MenuItem>
                  <MenuItem onClick={() => signOut().then(() => setAccount(null))}>Sign out</MenuItem>
                </MenuList>
              </MenuPopover>
            </Menu>
          </header>
          <main className="content">
            <Routes>
              {NAV.map((n) => (
                <Route key={n.to} path={n.to} element={n.el} />
              ))}
              <Route path="*" element={<Navigate to="/" />} />
            </Routes>
          </main>
        </div>
      </div>
    );

  return (
    <FluentProvider theme={dark ? webDarkTheme : webLightTheme} className="root">
      <NotifyProvider>{body}</NotifyProvider>
    </FluentProvider>
  );
}
