/* global Office */

import { buildCreateRequest, parseCreateResponse } from "@wireapp/meetings-integration-core";
import type {
  CreateMeetingRequestBody,
  CreateResponseResult,
  OneOffMeetingInput,
  QualifiedId,
} from "@wireapp/meetings-integration-core";
import { config } from "../utils/config";
import { getCustomPropertyAsync, setCustomPropertyAsync } from "../utils/customProperties";
import { getEndTime, getMailboxItemSubject, getStartTime } from "../utils/mailbox";
import { toIana } from "../utils/timeZone";
import { removeTokens } from "../utils/tokenStore";
import {
  AuthorizationFailedError,
  authorizeDialog,
  fetchWithAuthorizeDialog,
} from "../wireAuthorize/wireAuthorize";

export type MeetingResult =
  { ok: true; meetingId: QualifiedId; link: string } | { ok: false; errors: string[] };

export class TimeZoneUnavailableError extends Error {
  constructor(timeZone: string | undefined) {
    super(`Unable to read time zone: ${timeZone}`);
    this.name = "TimeZoneUnavailableError";
  }
}

/**
 * Creates a Wire meeting for the appointment.
 *
 * @return {Promise<MeetingResult>} The meeting, or messages to show the user when it couldn't be created.
 */
export async function createMeeting(item): Promise<MeetingResult> {
  const request = buildCreateRequest(await getMeetingInput(item));
  if (request.ok === false) {
    return request;
  }

  let result = await postMeeting(request.body);

  if (result.ok === false && "action" in result && result.action === "SIGN_IN") {
    // The token lacks the meetings scope and refreshing keeps the scope, so sign in again.
    removeTokens();
    if (await authorizeDialog()) {
      result = await postMeeting(request.body);
    }
  }

  // RENEW_TOKEN is left only when fetchWithAuthorizeDialog's own renewal failed.
  if (result.ok === false && "action" in result) {
    throw new AuthorizationFailedError();
  }

  return result;
}

async function getMeetingInput(item): Promise<OneOffMeetingInput> {
  const title = await getMailboxItemSubject(item);
  const start = await getStartTime(item);
  const end = await getEndTime(item);

  return {
    title,
    start: start.toISOString(),
    end: end.toISOString(),
    tzid: getTimeZone(),
    now: new Date().toISOString(),
    managedBy: "outlook",
    calendarId: Office.context.mailbox.userProfile.emailAddress,
    eventId: await getEventId(item),
  };
}

/**
 * Gets the ID that identifies the appointment to the backend, generating and storing it on first use.
 * Outlook's own item ID exists only once the appointment is saved, so a generated one is used instead.
 *
 * @return {Promise<string>} The event ID.
 */
async function getEventId(item): Promise<string> {
  const storedId = await getCustomPropertyAsync(item, "wireEventId");
  if (typeof storedId === "string" && storedId) {
    return storedId;
  }

  const eventId = window.crypto.randomUUID();
  await setCustomPropertyAsync(item, "wireEventId", eventId);
  return eventId;
}

/**
 * Gets the user's IANA time zone from their Outlook profile.
 *
 * @return {string} The time zone.
 * @throws {TimeZoneUnavailableError} When the profile time zone is missing or unknown.
 */
function getTimeZone(): string {
  const timeZone = Office.context.mailbox.userProfile.timeZone;
  const iana = toIana(timeZone);
  if (!iana) {
    throw new TimeZoneUnavailableError(timeZone);
  }
  return iana;
}

async function postMeeting(body: CreateMeetingRequestBody): Promise<CreateResponseResult> {
  const response = await fetchWithAuthorizeDialog(
    new URL(`${config.apiVersion}/meetings`, config.apiBaseUrl),
    {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
      },
      body: JSON.stringify(body),
    },
    true
  );

  return parseCreateResponse(response.status, await response.text());
}
