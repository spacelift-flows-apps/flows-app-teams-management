import { AppBlock, events } from "@slflows/sdk/v1";
import { callGraphApi, getAccessToken } from "../../utils/teamsClient.ts";

export const archiveTeam: AppBlock = {
  name: "Archive Team",
  description:
    "Archives a team. Archived teams are read-only but can be unarchived later.\n\n**Required Permission:** TeamSettings.ReadWrite.All",
  category: "Teams",
  inputs: {
    default: {
      name: "Archive",
      description: "Trigger archiving the team.",
      config: {
        teamId: {
          name: "Team ID",
          description: "The ID of the team to archive.",
          type: "string",
          required: true,
        },
        shouldSetSpoSiteReadOnlyForMembers: {
          name: "Set SharePoint Site Read-Only",
          description:
            "Whether to set the team's SharePoint site to read-only for members.",
          type: "boolean",
          required: false,
          default: false,
        },
      },
      async onEvent(input) {
        const accessToken = await getAccessToken(input.app.config);
        const { teamId, shouldSetSpoSiteReadOnlyForMembers } =
          input.event.inputConfig;

        await callGraphApi(`/teams/${teamId}/archive`, accessToken, {
          method: "POST",
          body: {
            shouldSetSpoSiteReadOnlyForMembers:
              shouldSetSpoSiteReadOnlyForMembers || false,
          },
        });

        await events.emit({ teamId });
      },
    },
  },
  outputs: {
    default: {
      name: "Team Archived",
      description: "Emitted when the team has been archived.",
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
