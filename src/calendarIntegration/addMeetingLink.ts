import {
  appendToBody,
  getBody,
  getLocation,
  getOrganizer,
  getOrganizerOnMobile,
  isMobileDevice,
  setLocation,
} from "../utils/mailbox";
import { createMeetingSummary } from "./createMeetingSummary";
import { setCustomPropertyAsync, getCustomPropertyAsync } from "../utils/customProperties";
import { showNotification, removeNotification } from "../utils/notifications";
import { isOutlookCalIntegrationEnabled } from "./isOutlookCalIntegrationEnabled";
import { createMeeting, TimeZoneUnavailableError } from "./createMeeting";
import { AuthorizationFailedError } from "../wireAuthorize/wireAuthorize";
import { mailboxItem } from "../commands/commands";
import type { EventResult } from "../types/EventResult";

let createdMeeting: EventResult;

// At most four build errors, leaving room for Outlook's limit of five notifications per item.
const MAX_MEETING_ERRORS = 4;

/**
 * Checks if the feature is enabled by calling isOutlookCalIntegrationEnabled.
 *
 * @return {Promise<boolean>} Whether the feature is enabled or not.
 */
async function isFeatureEnabled(): Promise<boolean> {
  const isEnabled = await isOutlookCalIntegrationEnabled();

  if (!isEnabled) {
    console.log(
      "Outlook calendar integration is disabled for this team. Contact your Wire system administrator."
    );
    removeNotification("wire-for-outlook-disabled");
    showNotification(
      "wire-for-outlook-disabled",
      "Wire for Outlook is disabled for your team. Please contact your Wire system administrator.",
      Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage
    );
    return false;
  }
  return true;
}

/**
 * Fetches custom properties from the mailbox item and sets the createdMeeting object if wireId, wireDomain and wireLink are present.
 *
 * @return {Promise<void>} A promise that resolves when the custom properties are fetched and the createdMeeting object is set.
 */
async function fetchCustomProperties(): Promise<void> {
  const wireId = await getCustomPropertyAsync(mailboxItem, "wireId");
  const wireDomain = await getCustomPropertyAsync(mailboxItem, "wireDomain");
  const wireLink = await getCustomPropertyAsync(mailboxItem, "wireLink");

  if (wireId && wireDomain && wireLink) {
    createdMeeting = { id: wireId, domain: wireDomain, link: wireLink } as EventResult;
  }
}

/**
 * Creates a new Wire meeting from the appointment details.
 * On success, it sets the createdMeeting object, updates the meeting details,
 * and sets the custom properties wireId, wireDomain and wireLink on the mailboxItem.
 * Otherwise, it shows why the meeting couldn't be created.
 *
 * @return {Promise<void>} A promise that resolves when the new meeting is created and the custom properties are set.
 */
async function createNewMeeting(): Promise<void> {
  removeMeetingErrors();
  removeNotification("adding-wire-meeting");
  showNotification(
    "adding-wire-meeting",
    "Adding Wire meeting...",
    Office.MailboxEnums.ItemNotificationMessageType.ProgressIndicator
  );

  const result = await createMeeting(mailboxItem);

  removeNotification("adding-wire-meeting");

  if (result.ok === false) {
    showMeetingErrors(result.errors);
    return;
  }

  createdMeeting = { id: result.meetingId.id, domain: result.meetingId.domain, link: result.link };
  await updateMeetingDetails(createdMeeting);
  await setCustomPropertyAsync(mailboxItem, "wireId", result.meetingId.id);
  await setCustomPropertyAsync(mailboxItem, "wireDomain", result.meetingId.domain);
  await setCustomPropertyAsync(mailboxItem, "wireLink", result.link);
}

/**
 * Shows each message from core as its own notification, since a notification holds at most 150 characters.
 *
 * @param {string[]} errors - The messages to show.
 * @return {void}
 */
function showMeetingErrors(errors: string[]): void {
  errors.slice(0, MAX_MEETING_ERRORS).forEach((message, index) => {
    showNotification(
      `wire-meeting-error-${index}`,
      message,
      Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage
    );
  });
}

function removeMeetingErrors(): void {
  for (let index = 0; index < MAX_MEETING_ERRORS; index++) {
    removeNotification(`wire-meeting-error-${index}`);
  }
}

/**
 * Retrieves the platform-specific organizer for the current mailbox item.
 *
 * @return {Promise<any>} A promise that resolves to the platform-specific organizer.
 */
async function getPlatformSpecificOrganizer(): Promise<any> {
  if (isMobileDevice()) {
    return await getOrganizerOnMobile(mailboxItem);
  } else {
    return await getOrganizer(mailboxItem);
  }
}
/**
 * Updates the meeting details by setting the location and appending the meeting summary to the body of the mailbox item.
 *
 * @param {EventResult} eventResult - The event result containing the link for the meeting.
 * @return {Promise<void>} A promise that resolves when the meeting details are updated.
 */
async function updateMeetingDetails(eventResult: EventResult): Promise<void> {
  await setLocation(mailboxItem, eventResult.link);

  const organizer = await getPlatformSpecificOrganizer();

  const meetingSummary = createMeetingSummary(eventResult.link, organizer);
  await appendToBody(mailboxItem, meetingSummary);
}

/**
 * Handles an existing meeting by updating meeting details and setting custom properties.
 *
 * @return {Promise<void>} A promise that resolves when the existing meeting is handled.
 */
async function handleExistingMeeting(): Promise<void> {
  if (!createdMeeting) {
    throw new Error("createdMeeting is undefined");
  }

  const currentBody = await getBody(mailboxItem);
  const currentLocation = await getLocation(mailboxItem);
  const normalizedCurrentBody = currentBody.replace(/&amp;/g, "&");
  const normalizedMeetingLink = createdMeeting.link?.replace(/&amp;/g, "&");
  const organizer = await getPlatformSpecificOrganizer();
  const meetingSummary = createMeetingSummary(createdMeeting.link, organizer);

  if (!currentLocation) {
    await setLocation(mailboxItem, createdMeeting.link);
  }

  if (!normalizedCurrentBody.includes(normalizedMeetingLink)) {
    await appendToBody(mailboxItem, meetingSummary);
  }

  await setCustomPropertyAsync(mailboxItem, "wireId", createdMeeting.id);
  await setCustomPropertyAsync(mailboxItem, "wireDomain", createdMeeting.domain);
  await setCustomPropertyAsync(mailboxItem, "wireLink", createdMeeting.link);
}

/**
 * Adds a meeting link to the Outlook calendar.
 *
 * @param {Office.AddinCommands.Event} event - The event object.
 * @return {Promise<void>} A promise that resolves when the meeting link is added.
 */
async function addMeetingLink(event: Office.AddinCommands.Event): Promise<void> {
  try {
    const isEnabled = await isFeatureEnabled();
    if (!isEnabled) {
      return;
    }

    await fetchCustomProperties();

    if (!createdMeeting) {
      if (isMobileDevice()) {
        const currentLocation = await getLocation(mailboxItem);
        const currentBody = await getBody(mailboxItem);

        //Needs to be changed if the wire invitation string changes in future
        const wireInvitationString = "/conversation-join/?key=";

        //In some cases the wire invitation link is still present in location after deactiving the addin on mobile, so we can check for it and reuse it.
        if (
          currentLocation.toString().includes(wireInvitationString) &&
          !currentBody.includes(wireInvitationString)
        ) {
          const organizer = await getPlatformSpecificOrganizer();
          const meetingSummary = createMeetingSummary(currentLocation, organizer);
          await appendToBody(mailboxItem, meetingSummary);
        } else if (currentLocation.toString().includes(wireInvitationString)) {
          return;
        } else {
          await createNewMeeting();
        }
      } else {
        await createNewMeeting();
      }
    } else {
      await handleExistingMeeting();
    }
  } catch (error) {
    handleAddMeetingLinkError(error);
  } finally {
    event.completed({ allowEvent: true });
  }
}

/**
 * Handles errors that occur when adding a meeting link.
 *
 * @param {Error} error - The error that occurred.
 * @return {void} This function does not return anything.
 */
function handleAddMeetingLinkError(error: Error): void {
  removeNotification("adding-wire-meeting");
  removeNotification("adding-wire-meeting-error");

  if (error instanceof AuthorizationFailedError) {
    removeNotification("auth-failed");
    showNotification(
      "auth-failed",
      "Authorization failed.",
      Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage
    );
  } else if (error instanceof TimeZoneUnavailableError) {
    showNotification(
      "adding-wire-meeting-error",
      "Unable to read your time zone from Outlook.",
      Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage
    );
  } else {
    showNotification(
      "adding-wire-meeting-error",
      "There was an error while adding the Wire meeting.",
      Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage
    );
  }
}

export { addMeetingLink };
