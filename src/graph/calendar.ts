import { fetchAll, fetchOne, postGraph, patchGraph, deleteGraph } from "./client.js";
import type { GraphEvent } from "../types/index.js";

export async function listEventsToday(): Promise<GraphEvent[]> {
  const now = new Date();
  const startOfDay = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  const endOfDay = new Date(now.getFullYear(), now.getMonth(), now.getDate() + 1);

  const start = startOfDay.toISOString();
  const end = endOfDay.toISOString();

  return fetchAll<GraphEvent>(
    `/me/calendarView?startDateTime=${start}&endDateTime=${end}`,
    {
      select: "id,subject,start,end,location,organizer,isOnlineMeeting,onlineMeetingUrl,isAllDay,bodyPreview",
      orderby: "start/dateTime",
    }
  );
}

export async function listEventsWeek(): Promise<GraphEvent[]> {
  const now = new Date();
  const startOfDay = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  const endOfWeek = new Date(startOfDay);
  endOfWeek.setDate(endOfWeek.getDate() + 7);

  const start = startOfDay.toISOString();
  const end = endOfWeek.toISOString();

  return fetchAll<GraphEvent>(
    `/me/calendarView?startDateTime=${start}&endDateTime=${end}`,
    {
      select: "id,subject,start,end,location,organizer,isOnlineMeeting,isAllDay",
      orderby: "start/dateTime",
    }
  );
}

export async function getEvent(eventId: string): Promise<GraphEvent> {
  return fetchOne<GraphEvent>(`/me/events/${eventId}`);
}

export async function createEvent(
  subject: string,
  startDateTime: string,
  endDateTime: string,
  timeZone: string = "UTC",
  options?: {
    location?: string;
    attendees?: string[];
    body?: string;
    isOnlineMeeting?: boolean;
  }
): Promise<GraphEvent> {
  const event: Record<string, unknown> = {
    subject,
    start: { dateTime: startDateTime, timeZone },
    end: { dateTime: endDateTime, timeZone },
  };

  if (options?.location) {
    event.location = { displayName: options.location };
  }

  if (options?.attendees) {
    event.attendees = options.attendees.map((addr) => ({
      emailAddress: { address: addr },
      type: "required",
    }));
  }

  if (options?.body) {
    event.body = { contentType: "Text", content: options.body };
  }

  if (options?.isOnlineMeeting) {
    event.isOnlineMeeting = true;
    event.onlineMeetingProvider = "teamsForBusiness";
  }

  return postGraph<GraphEvent>("/me/events", event);
}

export async function updateEvent(
  eventId: string,
  updates: Partial<{
    subject: string;
    start: { dateTime: string; timeZone: string };
    end: { dateTime: string; timeZone: string };
    location: { displayName: string };
  }>
): Promise<GraphEvent> {
  return patchGraph<GraphEvent>(`/me/events/${eventId}`, updates);
}

export async function deleteEvent(eventId: string): Promise<void> {
  await deleteGraph(`/me/events/${eventId}`);
}

export async function acceptEvent(eventId: string, comment?: string): Promise<void> {
  await postGraph(`/me/events/${eventId}/accept`, {
    sendResponse: true,
    comment: comment ?? "",
  });
}

export async function declineEvent(eventId: string, comment?: string): Promise<void> {
  await postGraph(`/me/events/${eventId}/decline`, {
    sendResponse: true,
    comment: comment ?? "",
  });
}
