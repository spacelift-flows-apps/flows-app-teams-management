import { AppBlock, events } from "@slflows/sdk/v1";
import { callGraphApi, getAccessToken } from "../../utils/teamsClient.ts";

export const removeTeamMember: AppBlock = {
  name: "Remove Team Member",
  description:
    "Removes a member from a team by their user ID.\n\n**Required Permission:** TeamMember.ReadWrite.All",
  category: "Teams",
  inputs: {
    default: {
      name: "Remove",
      description: "Trigger removing a member from the team.",
      config: {
        teamId: {
          name: "Team ID",
          description: "The ID of the team to remove the member from.",
          type: "string",
          required: true,
        },
        userId: {
          name: "User ID",
          description: "The ID of the user to remove from the team.",
          type: "string",
          required: true,
        },
      },
      async onEvent(input) {
        const accessToken = await getAccessToken(input.app.config);
        const { teamId, userId } = input.event.inputConfig;

        // Look up the membership ID for this user in the team.
        const membersResponse = await callGraphApi(
          `/teams/${teamId}/members?$filter=(microsoft.graph.aadUserConversationMember/userId eq '${userId}')`,
          accessToken,
        );

        const members = membersResponse.value || [];
        if (members.length === 0) {
          throw new Error(`User ${userId} is not a member of this team`);
        }

        const membershipId = members[0].id;

        await callGraphApi(
          `/teams/${teamId}/members/${membershipId}`,
          accessToken,
          {
            method: "DELETE",
          },
        );

        await events.emit({
          teamId,
          userId,
          membershipId,
        });
      },
    },
  },
  outputs: {
    default: {
      name: "Member Removed",
      description: "Emitted when the member has been removed from the team.",
      possiblePrimaryParents: ["default"],
      type: {
        type: "object",
        properties: {
          teamId: { type: "string" },
          userId: { type: "string" },
          membershipId: {
            type: "string",
            description: "Membership ID that was deleted.",
          },
        },
        required: ["teamId", "userId", "membershipId"],
      },
    },
  },
};
