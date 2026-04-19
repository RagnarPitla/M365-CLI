// Microsoft Graph API response types

export interface GraphPagedResponse<T> {
  "@odata.context"?: string;
  "@odata.nextLink"?: string;
  "@odata.count"?: number;
  value: T[];
}

export interface GraphUser {
  id: string;
  displayName: string;
  mail: string;
  userPrincipalName: string;
  jobTitle?: string;
}

export interface GraphTeam {
  id: string;
  displayName: string;
  description?: string;
  isArchived?: boolean;
}

export interface GraphChannel {
  id: string;
  displayName: string;
  description?: string;
  membershipType?: string;
}

export interface GraphChatMessage {
  id: string;
  createdDateTime: string;
  body: { contentType: string; content: string };
  from?: {
    user?: { displayName: string; id: string };
  };
  importance?: string;
}

export interface GraphMessage {
  id: string;
  subject: string;
  bodyPreview: string;
  body?: { contentType: string; content: string };
  from?: {
    emailAddress: { name: string; address: string };
  };
  toRecipients?: Array<{
    emailAddress: { name: string; address: string };
  }>;
  receivedDateTime: string;
  isRead: boolean;
  importance: string;
  hasAttachments: boolean;
}

export interface GraphEvent {
  id: string;
  subject: string;
  start: { dateTime: string; timeZone: string };
  end: { dateTime: string; timeZone: string };
  location?: { displayName: string };
  organizer?: {
    emailAddress: { name: string; address: string };
  };
  attendees?: Array<{
    emailAddress: { name: string; address: string };
    type: string;
    status?: { response: string };
  }>;
  isOnlineMeeting?: boolean;
  onlineMeetingUrl?: string;
  bodyPreview?: string;
  isAllDay?: boolean;
}

export interface GraphChat {
  id: string;
  topic?: string;
  chatType: string;
  lastUpdatedDateTime: string;
  members?: Array<{
    displayName: string;
    email?: string;
  }>;
}

export interface GraphPresence {
  availability: string;
  activity: string;
}

export interface CLIConfig {
  clientId: string;
  tenantId: string;
  defaultTeam?: string;
  defaultChannel?: string;
  jsonOutput?: boolean;
}
