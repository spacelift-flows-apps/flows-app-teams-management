import { AppBlock, events } from "@slflows/sdk/v1";
import { callGraphApi, getAccessToken } from "../../utils/teamsClient.ts";

export const unarchiveTeam: AppBlock = {
  name: "Unarchive Team",
  description:
    "Restores an archived team to active status.\n\n**Required Permission:** TeamSettings.ReadWrite.All",
  category: "Teams",
  inputs: {
    default: {
      name: "Unarchive",
      description: "Trigger unarchiving the team.",
      config: {
        teamId: {
          name: "Team ID",
          description: "The ID of the team to unarchive.",
          type: "string",
          required: true,
        },
      },
      async onEvent(input) {
        const accessToken = await getAccessToken(input.app.config);
        const { teamId } = input.event.inputConfig;

        await callGraphApi(`/teams/${teamId}/unarchive`, accessToken, {
          method: "POST",
        });

        await events.emit({ teamId });
      },
    },
  },
  outputs: {
    default: {
      name: "Team Unarchived",
      description: "Emitted when the team has been unarchived.",
      possiblePrimaryParents: ["default"],
      type: {
        type: "object",
        properties: {
          teamId: { type: "string" },
        },
        required: ["teamId"],
      },
    },
  },
};
