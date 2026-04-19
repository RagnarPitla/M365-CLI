import { fetchAll, fetchOne, postGraph } from "./client.js";
import type { GraphTeam, GraphChannel, GraphChatMessage, GraphChat, GraphPresence } from "../types/index.js";

export async function listJoinedTeams(): Promise<GraphTeam[]> {
  return fetchAll<GraphTeam>("/me/joinedTeams", {
    select: "id,displayName,description,isArchived",
  });
}

export async function getTeam(teamId: string): Promise<GraphTeam> {
  return fetchOne<GraphTeam>(`/teams/${teamId}`, "id,displayName,description,isArchived");
}

export async function listChannels(teamId: string): Promise<GraphChannel[]> {
  return fetchAll<GraphChannel>(`/teams/${teamId}/channels`, {
    select: "id,displayName,description,membershipType",
  });
}

export async function listChannelMessages(
  teamId: string,
  channelId: string,
  top: number = 20
): Promise<GraphChatMessage[]> {
  return fetchAll<GraphChatMessage>(
    `/teams/${teamId}/channels/${channelId}/messages`,
    { top }
  );
}

export async function sendChannelMessage(
  teamId: string,
  channelId: string,
  content: string,
  contentType: "text" | "html" = "text"
): Promise<GraphChatMessage> {
  return postGraph<GraphChatMessage>(
    `/teams/${teamId}/channels/${channelId}/messages`,
    {
      body: { contentType, content },
    }
  );
}

export async function listChats(top: number = 20): Promise<GraphChat[]> {
  return fetchAll<GraphChat>("/me/chats", {
    top,
    select: "id,topic,chatType,lastUpdatedDateTime",
  });
}

export async function listChatMessages(
  chatId: string,
  top: number = 20
): Promise<GraphChatMessage[]> {
  return fetchAll<GraphChatMessage>(`/chats/${chatId}/messages`, { top });
}

export async function sendChatMessage(
  chatId: string,
  content: string
): Promise<GraphChatMessage> {
  return postGraph<GraphChatMessage>(`/chats/${chatId}/messages`, {
    body: { contentType: "text", content },
  });
}

export async function getPresence(): Promise<GraphPresence> {
  return fetchOne<GraphPresence>("/me/presence", "availability,activity");
}
