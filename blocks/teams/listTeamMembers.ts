import { AppBlock, events } from "@slflows/sdk/v1";
import { callGraphApi, getAccessToken } from "../../utils/teamsClient.ts";

export const listTeamMembers: AppBlock = {
  name: "List Team Members",
  description:
    "Lists all members of a team.\n\n**Required Permission:** TeamMember.Read.All",
  category: "Teams",
  inputs: {
    default: {
      name: "List",
      description: "Trigger listing team members.",
      config: {
        teamId: {
          name: "Team ID",
          description: "The ID of the team whose members to list.",
          type: "string",
          required: true,
        },
      },
      async onEvent(input) {
        const accessToken = await getAccessToken(input.app.config);
        const { teamId } = input.event.inputConfig;

        const response = await callGraphApi(
          `/teams/${teamId}/members`,
          accessToken,
        );

        await events.emit({ teamId, members: response.value || [] });
      },
    },
  },
  outputs: {
    default: {
      name: "Members Listed",
      description: "Emitted when team members have been retrieved.",
      possiblePrimaryParents: ["default"],
      type: {
        type: "object",
        properties: {
          teamId: { type: "string" },
          members: {
            type: "array",
            description: "Array of members in the team.",
            items: {
              type: "object",
              properties: {
                id: {
                  type: "string",
                  description: "Membership ID (use to remove or update role).",
                },
                displayName: { type: "string" },
                email: { type: "string" },
                userId: { type: "string" },
                roles: {
                  type: "array",
                  items: { type: "string" },
                  description:
                    "Member roles. Empty array means standard member; ['owner'] means team owner.",
                },
              },
              required: ["id"],
            },
          },
        },
        required: ["teamId", "members"],
      },
    },
  },
};
