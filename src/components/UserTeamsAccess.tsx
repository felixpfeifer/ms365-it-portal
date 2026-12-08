import { useState } from 'react';
import { Badge, Button, Combobox, Field, Option, Select, Spinner, Text } from '@fluentui/react-components';
import { listTeams, type User } from '../api/graph';
import {
  addChannelMember,
  addTeamMember,
  getChannelMembership,
  getTeamMembership,
  isTeamsOwner,
  listTeamChannels,
  removeChannelMember,
  removeTeamMember,
  TEAMS_SCOPES,
  type TeamChannel,
} from '../api/teams';
import { authHeaders } from '../auth/msal';
import { useAsync } from '../hooks';
import { errMsg } from '../utils/format';
import { useNotify } from './Notify';
import { ErrorBar } from './Page';

type Team = Awaited<ReturnType<typeof listTeams>>[number];
type Account = Pick<User, 'id' | 'displayName' | 'userType'>;

interface Props {
  user: Account;
  groupIds: string[];
  onTeamChanged: () => void;
}

export function UserTeamsAccess(props: Props) {
  const [ready, setReady] = useState(false);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string>();

  const open = async () => {
    setLoading(true);
    setError(undefined);
    try {
      // Start any consent interaction from the button before the membership requests run.
      await authHeaders(TEAMS_SCOPES);
      setReady(true);
    } catch (e) {
      setError(errMsg(e));
    } finally {
      setLoading(false);
    }
  };

  return (
    <section>
      <h4>Teams and channels</h4>
      {ready ? (
        <TeamPicker {...props} />
      ) : (
        <>
          <ErrorBar error={error} title="Could not open Teams access" />
          <Button size="small" disabled={loading} onClick={open}>
            {loading ? 'Opening Teams access…' : 'Manage Teams access'}
          </Button>
        </>
      )}
    </section>
  );
}

function useMembershipUpdate() {
  const notify = useNotify();
  const [busy, setBusy] = useState(false);

  const run = async (label: string, change: () => Promise<void>) => {
    if (busy) return;
    setBusy(true);
    try {
      await change();
      notify('success', label);
    } catch (e) {
      notify('error', errMsg(e), 'Could not change membership');
    } finally {
      setBusy(false);
    }
  };
  return { busy, run };
}

type MembershipUpdate = ReturnType<typeof useMembershipUpdate>;

function TeamPicker({ user, groupIds, onTeamChanged }: Props) {
  const { data: teams, loading, error, reload } = useAsync(listTeams);
  const [query, setQuery] = useState('');
  const [teamId, setTeamId] = useState('');
  const [open, setOpen] = useState(false);
  const update = useMembershipUpdate();
  const team = teams?.find(({ id }) => id === teamId);
  const joined = new Set(groupIds);
  const options = teams
    ?.filter(({ displayName }) => teamId || displayName.toLowerCase().includes(query.trim().toLowerCase()))
    .sort((a, b) => Number(joined.has(b.id)) - Number(joined.has(a.id)) || a.displayName.localeCompare(b.displayName));

  return (
    <div className="form">
      {loading && <Spinner size="tiny" label="Loading teams…" />}
      {error && <LoadError error={error} label="teams" retry={reload} />}
      {teams && (
        <Field label="Team">
          <Combobox
            placeholder="Search teams by name"
            value={query}
            selectedOptions={teamId ? [teamId] : []}
            disabled={update.busy}
            open={open}
            onOpenChange={(_, data) => setOpen(data.open)}
            onChange={(e) => {
              setQuery(e.target.value);
              setTeamId('');
              setOpen(true);
            }}
            onOptionSelect={(_, d) => {
              const selected = teams.find(({ id }) => id === d.optionValue);
              setTeamId(selected?.id ?? '');
              if (selected) setQuery(selected.displayName);
            }}
          >
            {options?.map(({ id, displayName }) => (
              <Option key={id} value={id} text={displayName}>
                {displayName}
                {joined.has(id) && ' (member)'}
              </Option>
            ))}
            {!options?.length && <Option disabled>No teams found</Option>}
          </Combobox>
        </Field>
      )}
      {team && <TeamDetails key={team.id} team={team} user={user} update={update} onTeamChanged={onTeamChanged} />}
    </div>
  );
}

function LoadError({ error, label, retry }: { error: string; label: string; retry: () => void }) {
  return (
    <div>
      <ErrorBar error={error} title={`Could not load ${label}`} />
      <Button size="small" onClick={retry}>
        Retry {label}
      </Button>
    </div>
  );
}

function TeamDetails({
  team,
  user,
  update,
  onTeamChanged,
}: {
  team: Team;
  user: Account;
  update: MembershipUpdate;
  onTeamChanged: () => void;
}) {
  const membership = useAsync(() => getTeamMembership(team.id, user.id));
  const channels = useAsync(() => listTeamChannels(team.id));
  const [channelId, setChannelId] = useState('');
  const [teamRevision, setTeamRevision] = useState(0);
  const channel = channels.data?.find(({ id }) => id === channelId);
  const member = membership.data;
  const owner = isTeamsOwner(member);
  const dynamic = !!team.membershipRule || team.groupTypes?.includes('DynamicMembership');

  const changeTeam = () => {
    if (
      member &&
      !confirm(
        `Remove ${user.displayName} from ${team.displayName}? This also removes access granted through the team.`,
      )
    )
      return;
    void update.run(`${member ? 'Removed from' : 'Added to'} ${team.displayName}`, async () => {
      if (member) {
        await removeTeamMember(team.id, member.id);
        membership.setData(null);
      } else {
        membership.setData(await addTeamMember(team.id, user.id));
      }
      setTeamRevision((revision) => revision + 1);
      onTeamChanged();
    });
  };

  return (
    <>
      {membership.loading && <Spinner size="tiny" label="Checking team membership…" />}
      {membership.error && <LoadError error={membership.error} label="team membership" retry={membership.reload} />}
      {member !== undefined && !membership.error && (
        <div className="user-panel__actions">
          <Badge appearance="outline">{owner ? 'Team owner' : member ? 'Team member' : 'Outside the team'}</Badge>
          {dynamic && <Text size={200}>Membership is managed by a dynamic rule.</Text>}
          {!dynamic && !owner && (
            <Button size="small" disabled={update.busy || membership.loading} onClick={changeTeam}>
              {member ? 'Remove from team' : 'Add to team'}
            </Button>
          )}
        </div>
      )}
      {channels.loading && <Spinner size="tiny" label="Loading channels…" />}
      {channels.error && <LoadError error={channels.error} label="channels" retry={channels.reload} />}
      {channels.data?.length === 0 && <Text size={200}>No channels are visible in this team.</Text>}
      {!!channels.data?.length && (
        <Field label="Channel">
          <Select
            value={channelId}
            disabled={update.busy || channels.loading}
            onChange={(_, d) => setChannelId(d.value)}
          >
            <option value="">Select a channel</option>
            {[...channels.data]
              .sort((a, b) => a.displayName.localeCompare(b.displayName))
              .map((item) => (
                <option key={item.id} value={item.id}>
                  {item.displayName} ({item.membershipType === 'unknownFutureValue' ? 'other' : item.membershipType})
                </option>
              ))}
          </Select>
        </Field>
      )}
      {channel && (
        <ChannelAccess
          key={`${channel.id}:${teamRevision}`}
          team={team}
          channel={channel}
          user={user}
          teamMember={membership.error || member === undefined ? undefined : !!member}
          update={update}
        />
      )}
    </>
  );
}

function ChannelAccess({
  team,
  channel,
  user,
  teamMember,
  update,
}: {
  team: Team;
  channel: TeamChannel;
  user: Account;
  teamMember: boolean | undefined;
  update: MembershipUpdate;
}) {
  if (channel.membershipType === 'standard') {
    return (
      <Text size={200}>
        {teamMember === true ? 'Access through team membership.' : 'Standard channel access follows team membership.'}
      </Text>
    );
  }
  if (channel.membershipType !== 'private' && channel.membershipType !== 'shared') {
    return <Text size={200}>Membership controls are unavailable for this channel type.</Text>;
  }
  return <DirectChannelAccess {...{ team, channel, user, teamMember, update }} />;
}

function DirectChannelAccess({
  team,
  channel,
  user,
  teamMember,
  update,
}: {
  team: Team;
  channel: TeamChannel;
  user: Account;
  teamMember: boolean | undefined;
  update: MembershipUpdate;
}) {
  const membership = useAsync(() => getChannelMembership(team.id, channel, user.id));
  if (membership.loading) return <Spinner size="tiny" label="Checking channel membership…" />;
  if (membership.error)
    return <LoadError error={membership.error} label="channel membership" retry={membership.reload} />;
  if (!membership.data) return null;

  const { direct, inherited } = membership.data;
  const owner = isTeamsOwner(direct);
  const needsTeam = channel.membershipType === 'private' && teamMember !== true;
  const guest = channel.membershipType === 'shared' && user.userType?.toLowerCase() === 'guest';

  const changeChannel = () => {
    if (
      direct &&
      !confirm(`Remove ${user.displayName}'s direct access to ${channel.displayName} in ${team.displayName}?`)
    )
      return;
    void update.run(
      direct ? `Removed direct access to ${channel.displayName}` : `Added to ${channel.displayName}`,
      async () => {
        if (direct) {
          await removeChannelMember(team.id, channel.id, direct.id);
          membership.setData({ inherited, direct: undefined });
        } else {
          const added = await addChannelMember(team.id, channel.id, user.id);
          membership.setData({ inherited, direct: added });
        }
      },
    );
  };

  return (
    <div className="user-panel__actions">
      {direct && <Badge appearance="outline">{owner ? 'Channel owner' : 'Direct channel member'}</Badge>}
      {inherited && <Badge appearance="outline">Access through a team</Badge>}
      {!direct && !inherited && <Badge appearance="outline">Outside the channel</Badge>}
      {direct && !owner && (
        <Button size="small" disabled={update.busy} onClick={changeChannel}>
          Remove from channel
        </Button>
      )}
      {!direct &&
        !inherited &&
        (needsTeam ? (
          <Text size={200}>Private channels require membership in the team.</Text>
        ) : guest ? (
          <Text size={200}>Shared channels require an eligible member account.</Text>
        ) : (
          <Button size="small" disabled={update.busy} onClick={changeChannel}>
            Add to channel
          </Button>
        ))}
    </div>
  );
}
