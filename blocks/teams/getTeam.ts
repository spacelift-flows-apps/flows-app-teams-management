import { AppBlock, events } from "@slflows/sdk/v1";
import { callGraphApi, getAccessToken } from "../../utils/teamsClient.ts";

export const getTeam: AppBlock = {
  name: "Get Team",
  description:
    "Retrieves details about a specific team.\n\n**Required Permission:** TeamSettings.Read.All or Group.Read.All",
  category: "Teams",
  inputs: {
    default: {
      name: "Get",
      description: "Trigger fetching team details.",
      config: {
        teamId: {
          name: "Team ID",
          description: "The ID of the team to retrieve.",
          type: "string",
          required: true,
        },
      },
      async onEvent(input) {
        const accessToken = await getAccessToken(input.app.config);
        const { teamId } = input.event.inputConfig;

        const team = await callGraphApi(`/teams/${teamId}`, accessToken);

        await events.emit({ team });
      },
    },
  },
  outputs: {
    default: {
      name: "Team",
      description: "Emitted when team details have been retrieved.",
      possiblePrimaryParents: ["default"],
      type: {
        type: "object",
        properties: {
          team: {
            type: "object",
            description: "The team object.",
            properties: {
              id: { type: "string" },
              displayName: { type: "string" },
              description: { type: "string" },
              visibility: { type: "string" },
              isArchived: { type: "boolean" },
              webUrl: { type: "string" },
              createdDateTime: { type: "string" },
            },
            required: ["id"],
          },
        },
        required: ["team"],
      },
    },
  },
};
