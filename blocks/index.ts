// API
export { graphApiRequest } from "./api/graphApiRequest.ts";

// Subscriptions
export { messagesSubscription } from "./subscriptions/messagesSubscription.ts";
export { handleSubscriptionNotifications } from "../utils/handleSubscriptionNotifications.ts";

// Messages
export { getMessage } from "./messages/getMessage.ts";
export { listReplies } from "./messages/listReplies.ts";

// Channels
export { listChannels } from "./channels/listChannels.ts";
export { listChannelMembers } from "./channels/listChannelMembers.ts";
export { getChannelInfo } from "./channels/getChannelInfo.ts";
export { createChannel } from "./channels/createChannel.ts";
export { archiveChannel } from "./channels/archiveChannel.ts";
export { unarchiveChannel } from "./channels/unarchiveChannel.ts";
export { inviteUsersToChannel } from "./channels/inviteUsersToChannel.ts";
export { removeUserFromChannel } from "./channels/removeUserFromChannel.ts";

// Teams
export { listTeams } from "./teams/listTeams.ts";
export { createTeam } from "./teams/createTeam.ts";
export { getTeam } from "./teams/getTeam.ts";
export { archiveTeam } from "./teams/archiveTeam.ts";
export { unarchiveTeam } from "./teams/unarchiveTeam.ts";
export { listTeamMembers } from "./teams/listTeamMembers.ts";
export { addTeamMember } from "./teams/addTeamMember.ts";
export { removeTeamMember } from "./teams/removeTeamMember.ts";
export { updateTeamMemberRole } from "./teams/updateTeamMemberRole.ts";

// Users
export { getUser } from "./users/getUser.ts";
export { listUsers } from "./users/listUsers.ts";

import { graphApiRequest } from "./api/graphApiRequest.ts";
import { messagesSubscription } from "./subscriptions/messagesSubscription.ts";
import { getMessage } from "./messages/getMessage.ts";
import { listReplies } from "./messages/listReplies.ts";
import { listChannels } from "./channels/listChannels.ts";
import { listChannelMembers } from "./channels/listChannelMembers.ts";
import { getChannelInfo } from "./channels/getChannelInfo.ts";
import { createChannel } from "./channels/createChannel.ts";
import { archiveChannel } from "./channels/archiveChannel.ts";
import { unarchiveChannel } from "./channels/unarchiveChannel.ts";
import { inviteUsersToChannel } from "./channels/inviteUsersToChannel.ts";
import { removeUserFromChannel } from "./channels/removeUserFromChannel.ts";
import { listTeams } from "./teams/listTeams.ts";
import { createTeam } from "./teams/createTeam.ts";
import { getTeam } from "./teams/getTeam.ts";
import { archiveTeam } from "./teams/archiveTeam.ts";
import { unarchiveTeam } from "./teams/unarchiveTeam.ts";
import { listTeamMembers } from "./teams/listTeamMembers.ts";
import { addTeamMember } from "./teams/addTeamMember.ts";
import { removeTeamMember } from "./teams/removeTeamMember.ts";
import { updateTeamMemberRole } from "./teams/updateTeamMemberRole.ts";
import { getUser } from "./users/getUser.ts";
import { listUsers } from "./users/listUsers.ts";

export const blocks = {
  graphApiRequest,
  messagesSubscription,
  getMessage,
  listReplies,
  listTeams,
  createTeam,
  getTeam,
  archiveTeam,
  unarchiveTeam,
  listTeamMembers,
  addTeamMember,
  removeTeamMember,
  updateTeamMemberRole,
  listChannels,
  listChannelMembers,
  getChannelInfo,
  createChannel,
  archiveChannel,
  unarchiveChannel,
  inviteUsersToChannel,
  removeUserFromChannel,
  getUser,
  listUsers,
} as const;
