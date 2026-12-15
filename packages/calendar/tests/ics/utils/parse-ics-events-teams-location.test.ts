import { describe, expect, it } from "vitest";
import { parseIcsCalendar } from "../../../src/ics/utils/parse-ics-calendar";
import { parseIcsEvents } from "../../../src/ics/utils/parse-ics-events";

const JOIN_URL = "https://teams.microsoft.com/l/meetup-join/19%3ameeting_abc%40thread.v2/0";

const buildIcs = (location: string | undefined): string =>
  [
    "BEGIN:VCALENDAR",
    "VERSION:2.0",
    "PRODID:-//Microsoft Corporation//Outlook 16.0 MIMEDIR//EN",
    "BEGIN:VEVENT",
    "UID:teams-event-1",
    "DTSTART:20260310T090000Z",
    "DTEND:20260310T093000Z",
    "SUMMARY:Standup",
    `DESCRIPTION:Join the meeting now <${JOIN_URL}>`,
    ...(location === undefined ? [] : [`LOCATION:${location}`]),
    "END:VEVENT",
    "END:VCALENDAR",
  ].join("\r\n");

const parseLocation = (location: string | undefined) => {
  const [event] = parseIcsEvents(parseIcsCalendar({ icsString: buildIcs(location) }));
  return event;
};

describe("Teams placeholder location", () => {
  it("puts the join link in location when it only says Microsoft Teams Meeting", () => {
    const event = parseLocation("Microsoft Teams Meeting");
    expect(event?.meetingLink).toBe(JOIN_URL);
    expect(event?.location).toBe(JOIN_URL);
  });

  it("matches the short Teams Meeting form, any case", () => {
    expect(parseLocation("teams meeting")?.location).toBe(JOIN_URL);
  });

  it("fills an empty location with the join link", () => {
    expect(parseLocation(undefined)?.location).toBe(JOIN_URL);
  });

  it("keeps a real location", () => {
    expect(parseLocation("Room 42; Microsoft Teams Meeting")?.location).toBe("Room 42; Microsoft Teams Meeting");
  });
});
