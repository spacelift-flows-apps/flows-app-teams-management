import { AppBlock, events } from "@slflows/sdk/v1";
import { callGraphApiRaw, getAccessToken } from "../../utils/teamsClient.ts";

export const createTeam: AppBlock = {
  name: "Create Team",
  description:
    "Creates a new Microsoft Teams team. Team creation is asynchronous; the team ID is returned immediately, but full provisioning may take a few minutes.\n\n**Required Permission:** Team.Create or Group.ReadWrite.All",
  category: "Teams",
  inputs: {
    default: {
      name: "Create",
      description: "Trigger creating a new team.",
      config: {
        displayName: {
          name: "Team Name",
          description: "Display name of the team to create.",
          type: "string",
          required: true,
        },
        ownerUserIds: {
          name: "Owner User IDs",
          description:
            "User IDs to set as team owners. At least one owner is required when creating a team via application authentication.",
          type: {
            type: "array",
            items: { type: "string" },
          },
          required: true,
        },
        description: {
          name: "Description",
          description: "Description of the team.",
          type: "string",
          required: false,
        },
        visibility: {
          name: "Visibility",
          description:
            "Team visibility: 'public', 'private', or 'hiddenMembership'.",
          type: "string",
          required: false,
          default: "private",
        },
        template: {
          name: "Template",
          description:
            "Teams template to use (e.g. 'standard', 'educationClass').",
          type: "string",
          required: false,
          default: "standard",
        },
      },
      async onEvent(input) {
        const accessToken = await getAccessToken(input.app.config);
        const { displayName, ownerUserIds, description, visibility, template } =
          input.event.inputConfig;

        if (!ownerUserIds || ownerUserIds.length === 0) {
          throw new Error(
            "At least one owner user ID is required when creating a team via application authentication.",
          );
        }

        const teamPayload: Record<string, unknown> = {
          "template@odata.bind": `https://graph.microsoft.com/v1.0/teamsTemplates('${template || "standard"}')`,
          displayName,
          members: ownerUserIds.map((userId: string) => ({
            "@odata.type": "#microsoft.graph.aadUserConversationMember",
            roles: ["owner"],
            "user@odata.bind": `https://graph.microsoft.com/v1.0/users('${userId}')`,
          })),
        };
        if (description) teamPayload.description = description;
        if (visibility) teamPayload.visibility = visibility;

        const { headers } = await callGraphApiRaw("/teams", accessToken, {
          method: "POST",
          body: teamPayload,
        });

        // POST /teams returns 202 Accepted with Content-Location: /teams('<id>')
        // and Location pointing at the async operation to poll.
        const contentLocation = headers.get("content-location") || "";
        const operationLocation = headers.get("location") || "";

        const idMatch =
          contentLocation.match(/teams\(['"]([^'"]+)['"]\)/) ||
          contentLocation.match(/teams\/([^/?]+)/);
        const teamId = idMatch ? idMatch[1] : undefined;

        await events.emit({
          teamId,
          displayName,
          operationLocation,
        });
      },
    },
  },
  outputs: {
    default: {
      name: "Team Created",
      description:
        "Emitted when team creation has been accepted. Provisioning continues asynchronously.",
      possiblePrimaryParents: ["default"],
      type: {
        type: "object",
        properties: {
          teamId: {
            type: "string",
            description: "The ID of the newly created team.",
          },
          displayName: {
            type: "string",
            description: "The team's display name.",
          },
          operationLocation: {
            type: "string",
            description:
              "URL of the teamsAsyncOperation that can be polled to track provisioning status.",
          },
        },
        required: ["displayName"],
      },
    },
  },
};
