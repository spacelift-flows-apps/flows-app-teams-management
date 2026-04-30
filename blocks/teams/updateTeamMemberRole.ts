import { AppBlock, events } from "@slflows/sdk/v1";
import { callGraphApi, getAccessToken } from "../../utils/teamsClient.ts";

export const updateTeamMemberRole: AppBlock = {
  name: "Update Team Member Role",
  description:
    "Promotes a team member to owner or demotes an owner to a standard member.\n\n**Required Permission:** TeamMember.ReadWrite.All",
  category: "Teams",
  inputs: {
    default: {
      name: "Update",
      description: "Trigger updating a team member's role.",
      config: {
        teamId: {
          name: "Team ID",
          description: "The ID of the team.",
          type: "string",
          required: true,
        },
        userId: {
          name: "User ID",
          description: "The ID of the user whose role to update.",
          type: "string",
          required: true,
        },
        role: {
          name: "Role",
          description: "Role to assign: 'owner' or 'member'.",
          type: "string",
          required: true,
        },
      },
      async onEvent(input) {
        const accessToken = await getAccessToken(input.app.config);
        const { teamId, userId, role } = input.event.inputConfig;

        if (role !== "owner" && role !== "member") {
          throw new Error(
            `Invalid role: '${role}'. Must be 'owner' or 'member'.`,
          );
        }

        const membersResponse = await callGraphApi(
          `/teams/${teamId}/members?$filter=(microsoft.graph.aadUserConversationMember/userId eq '${userId}')`,
          accessToken,
        );

        const members = membersResponse.value || [];
        if (members.length === 0) {
          throw new Error(`User ${userId} is not a member of this team`);
        }

        const membershipId = members[0].id;
        const roles = role === "owner" ? ["owner"] : [];

        const updated = await callGraphApi(
          `/teams/${teamId}/members/${membershipId}`,
          accessToken,
          {
            method: "PATCH",
            body: {
              "@odata.type": "#microsoft.graph.aadUserConversationMember",
              roles,
            },
          },
        );

        await events.emit({
          teamId,
          userId,
          membershipId,
          member: updated,
        });
      },
    },
  },
  outputs: {
    default: {
      name: "Role Updated",
      description: "Emitted when the team member role has been updated.",
      possiblePrimaryParents: ["default"],
      type: {
        type: "object",
        properties: {
          teamId: { type: "string" },
          userId: { type: "string" },
          membershipId: { type: "string" },
          member: {
            type: "object",
            properties: {
              id: { type: "string" },
              displayName: { type: "string" },
              roles: {
                type: "array",
                items: { type: "string" },
              },
            },
          },
        },
        required: ["teamId", "userId", "membershipId", "member"],
      },
    },
  },
};
