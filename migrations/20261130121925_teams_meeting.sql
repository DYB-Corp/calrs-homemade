-- teams_meeting: where a booking's Microsoft Teams meeting lives (location
-- type `microsoft_teams`). Exchange created that event with the guests as
-- attendees and sent them its own invitation, so calrs must neither rewrite
-- it (the generic write-back would wipe the Teams join block), nor send the
-- guests a second, competing .ics. Set only once Graph accepted the event,
-- whether or not it returned a join URL (a host without a Teams licence),
-- which is why `bookings.meeting_url` cannot tell it alone. The holder is
-- frozen here: a later roster change must not move the meeting. No foreign
-- keys on purpose: when the holder or their source is deleted, the meeting
-- still sits in their mailbox and the guests still hold Exchange's
-- invitation, so the booking must keep saying so (and never create a
-- second meeting elsewhere).
ALTER TABLE bookings ADD COLUMN teams_meeting_user_id TEXT;
ALTER TABLE bookings ADD COLUMN teams_meeting_source_id TEXT;
ALTER TABLE bookings ADD COLUMN teams_meeting_calendar TEXT;
