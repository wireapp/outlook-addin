/* global Intl */

import windowsZones from "cldr-core/supplemental/windowsZones.json";

// CLDR's territory "001" row is the canonical IANA zone for each Windows zone.
const WINDOWS_TO_IANA: Record<string, string> = {};
for (const { mapZone } of windowsZones.supplemental.windowsZones.mapTimezones) {
  if (mapZone._territory === "001") {
    WINDOWS_TO_IANA[mapZone._other] = mapZone._type;
  }
}

/**
 * Converts an Outlook time zone name to an IANA time zone.
 *
 * @param {string} name - A Windows time zone name (e.g. "W. Europe Standard Time") or an IANA one.
 * @return {string | undefined} The IANA time zone, or undefined when the name is unknown.
 */
export function toIana(name: string | undefined): string | undefined {
  if (!name) {
    return undefined;
  }
  if (Object.prototype.hasOwnProperty.call(WINDOWS_TO_IANA, name)) {
    return WINDOWS_TO_IANA[name];
  }
  return isIanaTimeZone(name) ? name : undefined;
}

function isIanaTimeZone(name: string): boolean {
  try {
    new Intl.DateTimeFormat(undefined, { timeZone: name });
    return true;
  } catch {
    return false;
  }
}
