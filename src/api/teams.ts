import { graph, graphAll } from './graph';

export const TEAMS_SCOPES = [
  'TeamMember.Read.All',
  'TeamMember.ReadWriteNonOwnerRole.All',
  'Channel.ReadBasic.All',
  'ChannelMember.ReadWrite.All',
];

export interface TeamChannel {
  id: string;
  displayName: string;
  membershipType: 'standard' | 'private' | 'shared' | 'unknownFutureValue';
}

interface ConversationMember {
  id: string;
  userId?: string;
  roles: string[];
  '@microsoft.graph.originalSourceMembershipUrl'?: string;
}

const teamPath = (teamId: string) => `/teams/${encodeURIComponent(teamId)}`;
const channelPath = (teamId: string, channelId: string) =>
  `${teamPath(teamId)}/channels/${encodeURIComponent(channelId)}`;
const options = { scopes: TEAMS_SCOPES };

export const isTeamsOwner = (member?: ConversationMember | null) =>
  member?.roles?.some((role) => role.toLowerCase() === 'owner') ?? false;

async function listMemberships(path: string, userId: string) {
  const filter = new URLSearchParams({
    $filter: `(microsoft.graph.aadUserConversationMember/userId eq '${userId.replaceAll("'", "''")}')`,
  });
  const members = await graphAll<ConversationMember>(`${path}?${filter}`, options);
  return members.filter((member) => member.userId?.toLowerCase() === userId.toLowerCase());
}

export async function getTeamMembership(teamId: string, userId: string) {
  const members = await listMemberships(`${teamPath(teamId)}/members`, userId);
  return members.find(isTeamsOwner) ?? members.at(0) ?? null;
}

export const listTeamChannels = (teamId: string) =>
  graphAll<TeamChannel>(`${teamPath(teamId)}/channels?$select=id,displayName,membershipType`, options);

export async function getChannelMembership(teamId: string, channel: TeamChannel, userId: string) {
  const collection = channel.membershipType === 'shared' ? 'allMembers' : 'members';
  const matches = await listMemberships(`${channelPath(teamId, channel.id)}/${collection}`, userId);
  return {
    direct: matches.find((member) => !member['@microsoft.graph.originalSourceMembershipUrl']),
    inherited: matches.some((member) => !!member['@microsoft.graph.originalSourceMembershipUrl']),
  };
}

function addMember(path: string, userId: string) {
  return graph<ConversationMember>(`${path}/members`, {
    method: 'POST',
    ...options,
    body: {
      '@odata.type': '#microsoft.graph.aadUserConversationMember',
      roles: [],
      'user@odata.bind': `https://graph.microsoft.com/v1.0/users('${encodeURIComponent(userId.replaceAll("'", "''"))}')`,
    },
  });
}

function removeMember(path: string, membershipId: string) {
  return graph<void>(`${path}/members/${encodeURIComponent(membershipId)}`, { ...options, method: 'DELETE' });
}

export const addTeamMember = (teamId: string, userId: string) => addMember(teamPath(teamId), userId);
export const removeTeamMember = (teamId: string, membershipId: string) => removeMember(teamPath(teamId), membershipId);
export const addChannelMember = (teamId: string, channelId: string, userId: string) =>
  addMember(channelPath(teamId, channelId), userId);
export const removeChannelMember = (teamId: string, channelId: string, membershipId: string) =>
  removeMember(channelPath(teamId, channelId), membershipId);
