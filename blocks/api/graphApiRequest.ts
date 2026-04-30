import { AppBlock, events } from "@slflows/sdk/v1";
import { callGraphApiRaw, getAccessToken } from "../../utils/teamsClient.ts";

export const graphApiRequest: AppBlock = {
  name: "Graph API Request",
  description:
    "Escape hatch for making arbitrary authenticated requests to the Microsoft Graph API. Use this when no dedicated block exists for the operation you need.\n\n**Required Permission:** Depends on the endpoint being called.",
  category: "Advanced",
  inputs: {
    default: {
      name: "Send",
      description: "Trigger sending a request to the Microsoft Graph API.",
      config: {
        endpoint: {
          name: "Endpoint",
          description:
            "Path (e.g. '/me', '/teams/{id}/channels') or full URL (e.g. 'https://graph.microsoft.com/beta/...'). Bare paths are sent against https://graph.microsoft.com/v1.0.",
          type: "string",
          required: true,
        },
        method: {
          name: "HTTP Method",
          description: "HTTP method: GET, POST, PUT, PATCH, or DELETE.",
          type: "string",
          required: false,
          default: "GET",
        },
        body: {
          name: "Body",
          description:
            "Request body (JSON object). Used for POST, PUT, and PATCH.",
          type: {
            type: "object",
            additionalProperties: true,
          },
          required: false,
        },
        queryParams: {
          name: "Query Parameters",
          description:
            'Query parameters as key/value pairs (e.g. {"$select": "id,displayName"}).',
          type: {
            type: "object",
            additionalProperties: { type: "string" },
          },
          required: false,
        },
        additionalHeaders: {
          name: "Additional Headers",
          description:
            'Extra request headers (e.g. {"ConsistencyLevel": "eventual"} for advanced queries). Authorization is set automatically.',
          type: {
            type: "object",
            additionalProperties: { type: "string" },
          },
          required: false,
        },
      },
      async onEvent(input) {
        const accessToken = await getAccessToken(input.app.config);
        const { endpoint, method, body, queryParams, additionalHeaders } =
          input.event.inputConfig;

        let url = endpoint as string;
        if (queryParams && Object.keys(queryParams).length > 0) {
          const params = new URLSearchParams();
          for (const [key, value] of Object.entries(queryParams)) {
            params.append(key, String(value));
          }
          url += (url.includes("?") ? "&" : "?") + params.toString();
        }

        const { data, status, headers } = await callGraphApiRaw(
          url,
          accessToken,
          {
            method: (method as string) || "GET",
            body,
            headers: additionalHeaders as Record<string, string> | undefined,
          },
        );

        const headersObj: Record<string, string> = {};
        headers.forEach((value, key) => {
          headersObj[key] = value;
        });

        await events.emit({
          status,
          data,
          headers: headersObj,
        });
      },
    },
  },
  outputs: {
    default: {
      name: "Response",
      description: "Emitted with the API response.",
      possiblePrimaryParents: ["default"],
      type: {
        type: "object",
        properties: {
          status: {
            type: "number",
            description: "HTTP status code.",
          },
          data: {
            type: "object",
            description: "Parsed response body.",
            additionalProperties: true,
          },
          headers: {
            type: "object",
            description: "Response headers as a key-value map.",
            additionalProperties: { type: "string" },
          },
        },
        required: ["status", "data", "headers"],
      },
    },
  },
};
