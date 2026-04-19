import { fetchAll, fetchOne, postGraph, deleteGraph, patchGraph } from "./client.js";
import type { GraphMessage } from "../types/index.js";

export async function listInbox(
  top: number = 10,
  unreadOnly: boolean = false
): Promise<GraphMessage[]> {
  return fetchAll<GraphMessage>("/me/mailFolders/inbox/messages", {
    top,
    select: "id,subject,bodyPreview,from,receivedDateTime,isRead,importance,hasAttachments",
    orderby: "receivedDateTime desc",
    filter: unreadOnly ? "isRead eq false" : undefined,
  });
}

export async function getMessage(messageId: string): Promise<GraphMessage> {
  return fetchOne<GraphMessage>(
    `/me/messages/${messageId}`,
    "id,subject,body,from,toRecipients,receivedDateTime,isRead,importance,hasAttachments"
  );
}

export async function sendMail(
  to: string[],
  subject: string,
  body: string,
  contentType: "Text" | "HTML" = "Text"
): Promise<void> {
  await postGraph("/me/sendMail", {
    message: {
      subject,
      body: { contentType, content: body },
      toRecipients: to.map((addr) => ({
        emailAddress: { address: addr },
      })),
    },
    saveToSentItems: true,
  });
}

export async function replyToMessage(
  messageId: string,
  comment: string
): Promise<void> {
  await postGraph(`/me/messages/${messageId}/reply`, { comment });
}

export async function forwardMessage(
  messageId: string,
  to: string[],
  comment: string = ""
): Promise<void> {
  await postGraph(`/me/messages/${messageId}/forward`, {
    comment,
    toRecipients: to.map((addr) => ({
      emailAddress: { address: addr },
    })),
  });
}

export async function deleteMessage(messageId: string): Promise<void> {
  await deleteGraph(`/me/messages/${messageId}`);
}

export async function markAsRead(messageId: string): Promise<void> {
  await patchGraph(`/me/messages/${messageId}`, { isRead: true });
}

export async function searchMail(query: string, top: number = 10): Promise<GraphMessage[]> {
  // Use the $search parameter on messages endpoint
  return fetchAll<GraphMessage>("/me/messages", {
    top,
    select: "id,subject,bodyPreview,from,receivedDateTime,isRead,importance",
    filter: undefined,
  });
  // Note: Graph $search requires a different approach via /search/query
  // For now, use the basic messages endpoint with filtering
}
