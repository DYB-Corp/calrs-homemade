//! Microsoft Teams meetings, the Microsoft counterpart of Google Meet
//! ([`crate::google_meet`]).
//!
//! A confirmed booking whose event type has `location_type =
//! microsoft_teams` is written to the elected host's Outlook calendar
//! through Microsoft Graph as a Teams meeting (`isOnlineMeeting`,
//! `onlineMeetingProvider: teamsForBusiness`) with the guest and the
//! additional attendees as attendees. Exchange creates the Teams link and
//! sends the invitation itself; calrs stores the link in
//! `bookings.meeting_url`, so its confirmation page and emails show the same
//! one. It uses the delegated `Calendars.ReadWrite` token the Microsoft
//! source already holds: no application permission, no `onlineMeetings` API.
//!
//! Where the meeting lives is recorded on the booking
//! (`bookings.teams_meeting_*`) once Graph accepted it, link or not. From
//! then on:
//! - the generic write-back leaves that event alone (a PATCH of its body
//!   would wipe the Teams join block Exchange wrote) and only moves its
//!   times, which Exchange forwards to the attendees as an update;
//! - deleting it (cancellation, decline) goes through the generic delete,
//!   and Exchange sends the attendees the cancellation;
//! - guest emails carry no `.ics`: the attendees already hold Exchange's
//!   invitation, whose UID calrs does not know, so a second one would put
//!   the meeting twice in their calendar.
//!
//! Only native Microsoft Graph sources of work or school accounts qualify:
//! personal Microsoft accounts have no Teams for business, and EWS or
//! CalDAV sources have no way to ask for a Teams meeting.

use std::time::Duration;

use anyhow::Result;
use async_trait::async_trait;
use fluent_bundle::{FluentArgs, FluentValue};
use sqlx::SqlitePool;

pub use crate::providers::graph::{MeetingAttendee, TeamsEvent};

/// `event_types.location_type` value for Microsoft Teams meetings.
pub const LOCATION_TYPE: &str = "microsoft_teams";

/// Longest waits for Graph while confirming a booking: before creating the
/// meeting (nothing written yet), for the create itself, and for each read
/// that follows it.
const PREFLIGHT_DEADLINE: Duration = Duration::from_secs(15);
const CREATE_DEADLINE: Duration = Duration::from_secs(30);
const READ_DEADLINE: Duration = Duration::from_secs(10);

/// Reads of a join URL Exchange had not filled in yet when it answered the
/// create, and the pause before each.
const JOIN_URL_READS: u32 = 3;
#[cfg(not(test))]
const RETRY_DELAY: Duration = Duration::from_secs(1);
#[cfg(test)]
const RETRY_DELAY: Duration = Duration::ZERO;

/// Attempts to move the meeting's times before the write-back failure path
/// (retries, then the host alert) takes over.
const PATCH_ATTEMPTS: u32 = 3;

/// A Graph source that can hold a Teams meeting: enabled, native Microsoft
/// Graph, and not a personal account (a 16 hex digit Graph user id, see
/// `microsoft_oauth::is_personal_account`).
const TEAMS_SOURCE: &str = "cs.enabled = 1
           AND cs.provider_type = 'microsoft'
           AND cs.auth_type = 'oauth2'
           AND cs.oauth2_provider = 'microsoft'
           AND NOT (length(COALESCE(cs.microsoft_user_id, '')) = 16
                    AND cs.microsoft_user_id NOT GLOB '*[^0-9A-Fa-f]*')";

/// The Graph calls a Teams meeting needs, on one source's calendars.
#[async_trait]
pub trait TeamsCalendar: Send + Sync {
    async fn allows_teams(&self, calendar_id: &str) -> Result<bool>;
    async fn create_meeting(
        &self,
        calendar_id: &str,
        uid: &str,
        ics: &str,
        attendees: &[MeetingAttendee],
    ) -> Result<TeamsEvent>;
    /// The booking's event on the calendar, read as a Teams meeting.
    async fn meeting(&self, calendar_id: &str, uid: &str) -> Result<Option<TeamsEvent>>;
    /// `Ok(false)` when the event was already at those times.
    async fn patch_times(&self, calendar_id: &str, uid: &str, ics: &str) -> Result<bool>;
}

/// Opens a source's [`TeamsCalendar`]; tests substitute a fake.
#[async_trait]
pub trait TeamsApi: Send + Sync {
    async fn calendar(
        &self,
        pool: &SqlitePool,
        key: &[u8; 32],
        source_id: &str,
    ) -> Result<Box<dyn TeamsCalendar>>;
}

/// Microsoft Graph, with the source's tokens.
pub struct LiveTeamsApi;

#[async_trait]
impl TeamsApi for LiveTeamsApi {
    async fn calendar(
        &self,
        pool: &SqlitePool,
        key: &[u8; 32],
        source_id: &str,
    ) -> Result<Box<dyn TeamsCalendar>> {
        crate::microsoft_oauth::teams_calendar_for_source(pool, key, source_id).await
    }
}

#[async_trait]
impl TeamsCalendar for crate::providers::graph::GraphProvider {
    async fn allows_teams(&self, calendar_id: &str) -> Result<bool> {
        self.calendar_allows_teams(calendar_id).await
    }
    async fn create_meeting(
        &self,
        calendar_id: &str,
        uid: &str,
        ics: &str,
        attendees: &[MeetingAttendee],
    ) -> Result<TeamsEvent> {
        self.create_teams_event(calendar_id, uid, ics, attendees)
            .await
    }
    async fn meeting(&self, calendar_id: &str, uid: &str) -> Result<Option<TeamsEvent>> {
        self.teams_meeting(calendar_id, uid).await
    }
    async fn patch_times(&self, calendar_id: &str, uid: &str, ics: &str) -> Result<bool> {
        self.patch_event_times(calendar_id, uid, ics).await
    }
}

/// True for an https Teams meeting link (`teams.microsoft.com`, including
/// its subdomains, or `teams.live.com`).
pub fn is_teams_join_url(url: &str) -> bool {
    let Ok(parsed) = reqwest::Url::parse(url.trim()) else {
        return false;
    };
    if parsed.scheme() != "https" || !parsed.username().is_empty() || parsed.password().is_some() {
        return false;
    }
    let Some(host) = parsed.host_str().map(str::to_ascii_lowercase) else {
        return false;
    };
    host == "teams.microsoft.com"
        || host.ends_with(".teams.microsoft.com")
        || host == "teams.live.com"
}

/// Where a booking's Teams meeting lives.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct TeamsMeeting {
    pub user_id: String,
    pub source_id: String,
    pub calendar_id: String,
}

/// The booking's Teams meeting, once Graph accepted it.
pub async fn recorded_meeting(pool: &SqlitePool, booking_uid: &str) -> Option<TeamsMeeting> {
    let row: Option<(Option<String>, Option<String>, Option<String>)> = sqlx::query_as(
        "SELECT teams_meeting_user_id, teams_meeting_source_id, teams_meeting_calendar
         FROM bookings WHERE uid = ?",
    )
    .bind(booking_uid)
    .fetch_optional(pool)
    .await
    .ok()
    .flatten();
    match row? {
        (Some(user_id), Some(source_id), Some(calendar_id)) => Some(TeamsMeeting {
            user_id,
            source_id,
            calendar_id,
        }),
        _ => None,
    }
}

/// Whether Exchange invited the booking's guests to a Teams meeting, so
/// calrs sends them no competing `.ics` and no "Add to calendar" link.
pub async fn exchange_invites_guests(pool: &SqlitePool, booking_uid: &str) -> bool {
    recorded_meeting(pool, booking_uid).await.is_some()
}

/// Whether `user_id` holds the booking's Teams meeting: that event is their
/// copy of the booking, and only its times may be written.
pub async fn holds_the_meeting(pool: &SqlitePool, booking_uid: &str, user_id: &str) -> bool {
    recorded_meeting(pool, booking_uid)
        .await
        .is_some_and(|m| m.user_id == user_id)
}

/// Whether this write of `user_id`'s copy is the Teams meeting itself, which
/// the generic write-back must not rewrite.
pub async fn should_skip_graph_put(
    pool: &SqlitePool,
    booking_uid: &str,
    user_id: &str,
    source_id: &str,
    calendar_id: &str,
) -> bool {
    recorded_meeting(pool, booking_uid).await.is_some_and(|m| {
        m.user_id == user_id && m.source_id == source_id && m.calendar_id == calendar_id
    })
}

/// Forget the booking's Teams meeting, once it was deleted (the booking is
/// moved to another host, whose new meeting replaces it).
pub async fn forget_meeting(pool: &SqlitePool, booking_uid: &str) {
    let _ = sqlx::query(
        "UPDATE bookings SET teams_meeting_user_id = NULL, teams_meeting_source_id = NULL,
                teams_meeting_calendar = NULL
         WHERE uid = ?",
    )
    .bind(booking_uid)
    .execute(pool)
    .await;
}

/// Whether `user_id` has a Microsoft source able to hold a Teams meeting,
/// with a write calendar.
pub async fn user_has_teams_writeback(pool: &SqlitePool, user_id: &str) -> bool {
    sqlx::query_scalar::<_, i64>(&format!(
        "SELECT COUNT(*) FROM caldav_sources cs
         JOIN accounts a ON a.id = cs.account_id
         WHERE a.user_id = ? AND {TEAMS_SOURCE}
           AND cs.write_calendar_href IS NOT NULL
           AND TRIM(cs.write_calendar_href) != ''"
    ))
    .bind(user_id)
    .fetch_one(pool)
    .await
    .unwrap_or(0)
        > 0
}

/// Whether `user_id` can hold the Teams meeting of a booking of event type
/// `et_id`: a write calendar on a qualifying source, or a calendar of one
/// they chose for this event type (#47).
async fn user_has_teams_target(pool: &SqlitePool, user_id: &str, et_id: &str) -> bool {
    user_has_teams_writeback(pool, user_id).await
        || teams_destination(pool, user_id, et_id).await.is_some()
}

/// The calendar `user_id` chose for event type `et_id`, when it is on a
/// source able to hold a Teams meeting: (source id, calendar id).
async fn teams_destination(
    pool: &SqlitePool,
    user_id: &str,
    et_id: &str,
) -> Option<(String, String)> {
    sqlx::query_as(&format!(
        "SELECT cs.id, c.href FROM event_type_write_targets t
         JOIN calendars c ON c.id = t.calendar_id
         JOIN caldav_sources cs ON cs.id = c.source_id
         JOIN accounts a ON a.id = cs.account_id AND a.user_id = t.user_id
         WHERE t.event_type_id = ? AND t.user_id = ? AND {TEAMS_SOURCE}"
    ))
    .bind(et_id)
    .bind(user_id)
    .fetch_optional(pool)
    .await
    .ok()
    .flatten()
}

/// The write calendar of `user_id`'s first source able to hold a Teams
/// meeting: (source id, calendar id).
async fn teams_write_calendar(pool: &SqlitePool, user_id: &str) -> Option<(String, String)> {
    sqlx::query_as(&format!(
        "SELECT cs.id, cs.write_calendar_href FROM caldav_sources cs
         JOIN accounts a ON a.id = cs.account_id
         WHERE a.user_id = ? AND {TEAMS_SOURCE}
           AND cs.write_calendar_href IS NOT NULL
           AND TRIM(cs.write_calendar_href) != ''
         ORDER BY cs.id
         LIMIT 1"
    ))
    .bind(user_id)
    .fetch_optional(pool)
    .await
    .ok()
    .flatten()
}

/// The user whose Outlook calendar holds a booking's Teams meeting: the one
/// it was created on, else the host elected as for Google Meet
/// ([`crate::google_meet::meeting_owner_candidate`]) when they can hold it.
pub async fn elect_teams_owner(pool: &SqlitePool, booking_id: &str) -> Option<String> {
    let frozen: Option<Option<String>> =
        sqlx::query_scalar("SELECT teams_meeting_user_id FROM bookings WHERE id = ?")
            .bind(booking_id)
            .fetch_optional(pool)
            .await
            .ok()
            .flatten();
    if let Some(Some(user_id)) = frozen {
        return Some(user_id);
    }
    let (candidate, et_id) = crate::google_meet::meeting_owner_candidate(pool, booking_id).await?;
    user_has_teams_target(pool, &candidate, &et_id)
        .await
        .then_some(candidate)
}

/// Names of users who have no source able to hold a Teams meeting (or, for
/// event type `event_type_id`, no such calendar chosen for it), in
/// `user_ids` order.
pub async fn users_missing_teams_writeback(
    pool: &SqlitePool,
    user_ids: &[String],
    event_type_id: Option<&str>,
) -> Vec<String> {
    let mut missing = Vec::new();
    for id in user_ids {
        let ready = user_has_teams_writeback(pool, id).await
            || match event_type_id {
                Some(et_id) => teams_destination(pool, id, et_id).await.is_some(),
                None => false,
            };
        if ready {
            continue;
        }
        let name: Option<String> = sqlx::query_scalar("SELECT name FROM users WHERE id = ?")
            .bind(id)
            .fetch_optional(pool)
            .await
            .ok()
            .flatten();
        missing.push(
            name.filter(|n| !n.trim().is_empty())
                .unwrap_or_else(|| id.clone()),
        );
    }
    missing
}

/// Error message if Microsoft Teams cannot be selected for this event type,
/// with the same rules as Google Meet: the user for a personal event type,
/// every eligible member for a team one.
pub async fn teams_prereq_error(
    pool: &SqlitePool,
    personal_user_id: Option<&str>,
    team_id: Option<&str>,
    event_type_id: Option<&str>,
) -> Option<String> {
    let ids = if let Some(tid) = team_id {
        crate::google_meet::eligible_team_member_ids(pool, tid, event_type_id).await
    } else if let Some(uid) = personal_user_id {
        vec![uid.to_string()]
    } else {
        return Some(crate::i18n::translate(
            "en",
            "microsoft-teams-prereq-no-host",
            None,
        ));
    };
    if ids.is_empty() {
        return Some(crate::i18n::translate(
            "en",
            "microsoft-teams-prereq-no-eligible",
            None,
        ));
    }
    let missing = users_missing_teams_writeback(pool, &ids, event_type_id).await;
    if missing.is_empty() {
        return None;
    }
    let names = missing.join(", ");
    let mut args = FluentArgs::new();
    args.set("names", FluentValue::from(names.as_str()));
    Some(crate::i18n::translate(
        "en",
        "microsoft-teams-prereq-missing",
        Some(&args),
    ))
}

/// Guest-facing location when no Teams link could be obtained: the label,
/// so the confirmation and the emails still say where the meeting is.
pub fn failed_mint_location_label(lang: &str) -> String {
    crate::i18n::translate(lang, "slots-location-microsoft-teams", None)
}

/// The ICS of the Teams event, which Exchange sends to the attendees:
/// only what they may all read. No phone (#261), no answers to the booking
/// questions (#210), no notes (the additional attendees did not write
/// them). Host notes are never in `BookingDetails`.
pub fn shared_ics(details: &crate::email::BookingDetails) -> String {
    crate::email::generate_ics_caldav(&crate::email::BookingDetails {
        guest_phone: None,
        answers: Vec::new(),
        notes: None,
        ..details.clone()
    })
}

/// The guest and the additional attendees the guest named. A watcher who
/// claimed the booking is staff, with a copy of their own: not invited.
async fn meeting_attendees(
    pool: &SqlitePool,
    booking_uid: &str,
    guest_name: &str,
    guest_email: &str,
) -> Vec<MeetingAttendee> {
    let mut attendees = vec![MeetingAttendee {
        name: guest_name.to_string(),
        email: guest_email.to_string(),
    }];
    let rows: Vec<(String,)> = sqlx::query_as(
        "SELECT ba.email FROM booking_attendees ba
         JOIN bookings b ON b.id = ba.booking_id
         WHERE b.uid = ? AND COALESCE(ba.added_by_claim, 0) = 0
         ORDER BY ba.created_at, ba.email",
    )
    .bind(booking_uid)
    .fetch_all(pool)
    .await
    .unwrap_or_default();
    attendees.extend(rows.into_iter().map(|(email,)| MeetingAttendee {
        name: String::new(),
        email,
    }));
    attendees
}

/// Create the booking's Teams meeting on the elected host's Outlook calendar
/// and return its join URL. `None` (logged) when it cannot be created, or
/// when Exchange gave no link: the booking stands either way, and the
/// write-back writes a plain copy when no meeting was created.
pub async fn create_teams_for_booking(
    pool: &SqlitePool,
    key: &[u8; 32],
    booking_id: &str,
    api: &dyn TeamsApi,
) -> Option<String> {
    let owner_id = match elect_teams_owner(pool, booking_id).await {
        Some(owner_id) => owner_id,
        None => {
            tracing::warn!(%booking_id, "microsoft teams: no host can hold the meeting");
            return None;
        }
    };
    let details = crate::google_meet::booking_details_for_meet(pool, booking_id, &owner_id).await?;
    let booking_uid = details.uid.clone();
    let (source_id, calendar_id) = match recorded_meeting(pool, &booking_uid).await {
        Some(m) => (m.source_id, m.calendar_id),
        None => {
            let et_id: String =
                sqlx::query_scalar("SELECT event_type_id FROM bookings WHERE id = ?")
                    .bind(booking_id)
                    .fetch_optional(pool)
                    .await
                    .ok()
                    .flatten()?;
            match teams_destination(pool, &owner_id, &et_id).await {
                Some(target) => target,
                None => teams_write_calendar(pool, &owner_id).await?,
            }
        }
    };

    // Nothing is written before this point, so a slow Graph only costs the
    // link: the write-back then writes the usual copy and calrs invites.
    let preflight = async {
        let calendar = api.calendar(pool, key, &source_id).await?;
        let allows = calendar.allows_teams(&calendar_id).await?;
        anyhow::Ok((calendar, allows))
    };
    let calendar = match tokio::time::timeout(PREFLIGHT_DEADLINE, preflight).await {
        Ok(Ok((calendar, true))) => calendar,
        Ok(Ok((_, false))) => {
            // Inviting the guests without a Teams meeting would send them
            // an Outlook invitation beside calrs's own: write nothing here.
            tracing::warn!(%booking_id, "microsoft teams: the host's calendar does not offer Teams meetings");
            return None;
        }
        Ok(Err(error)) => {
            tracing::warn!(%booking_id, error = format!("{error:#}"), "microsoft teams: cannot read the host's calendar");
            return None;
        }
        Err(_) => {
            tracing::warn!(%booking_id, "microsoft teams: reading the host's calendar timed out");
            return None;
        }
    };

    let attendees = meeting_attendees(
        pool,
        &booking_uid,
        &details.guest_name,
        &details.guest_email,
    )
    .await;
    let created = tokio::time::timeout(
        CREATE_DEADLINE,
        calendar.create_meeting(
            &calendar_id,
            &booking_uid,
            &shared_ics(&details),
            &attendees,
        ),
    )
    .await;
    let event = match created {
        Ok(Ok(event)) => Some(event),
        failed => {
            match failed {
                Ok(Err(error)) => {
                    tracing::warn!(%booking_id, error = format!("{error:#}"), "microsoft teams: creating the meeting failed")
                }
                _ => tracing::warn!(%booking_id, "microsoft teams: creating the meeting timed out"),
            }
            // The POST may have landed before the answer was lost, and then
            // Exchange already invited the guests: look before giving up.
            read_meeting(calendar.as_ref(), &calendar_id, &booking_uid).await
        }
    };
    let event = event?;
    if !event.is_meeting {
        // A plain copy of the booking is already there (an earlier write
        // when Teams could not be set up): nobody was invited to it.
        tracing::warn!(%booking_id, "microsoft teams: the booking's event already exists and is not a Teams meeting");
        return None;
    }

    // Exchange has the meeting and invited the attendees: from now on this
    // event is the host's copy, link or not.
    let recorded = sqlx::query(
        "UPDATE bookings SET teams_meeting_user_id = ?, teams_meeting_source_id = ?,
                teams_meeting_calendar = ?
         WHERE id = ?",
    )
    .bind(&owner_id)
    .bind(&source_id)
    .bind(&calendar_id)
    .bind(booking_id)
    .execute(pool)
    .await;
    if let Err(error) = recorded {
        tracing::error!(%booking_id, %error, "microsoft teams: meeting created but not recorded");
    }

    let mut join_url = event.join_url;
    for _ in 0..JOIN_URL_READS {
        if join_url.is_some() {
            break;
        }
        tokio::time::sleep(RETRY_DELAY).await;
        join_url = read_meeting(calendar.as_ref(), &calendar_id, &booking_uid)
            .await
            .and_then(|event| event.join_url);
    }
    match join_url.filter(|url| is_teams_join_url(url)) {
        Some(url) => Some(url),
        None => {
            tracing::warn!(%booking_id, "microsoft teams: meeting created without a join URL (no Teams licence or tenant policy?)");
            None
        }
    }
}

/// One bounded read of the booking's event; `None` on any failure.
async fn read_meeting(
    calendar: &dyn TeamsCalendar,
    calendar_id: &str,
    booking_uid: &str,
) -> Option<TeamsEvent> {
    match tokio::time::timeout(READ_DEADLINE, calendar.meeting(calendar_id, booking_uid)).await {
        Ok(Ok(event)) => event,
        Ok(Err(error)) => {
            tracing::debug!(uid = %booking_uid, error = format!("{error:#}"), "microsoft teams: reading the meeting failed");
            None
        }
        Err(_) => None,
    }
}

/// Move the booking's Teams meeting to the times in `details`, retrying a
/// few times. `Ok(false)` when it was already there.
pub async fn patch_meeting_times(
    pool: &SqlitePool,
    key: &[u8; 32],
    booking_uid: &str,
    details: &crate::email::BookingDetails,
    api: &dyn TeamsApi,
) -> Result<bool> {
    let meeting = recorded_meeting(pool, booking_uid)
        .await
        .ok_or_else(|| anyhow::anyhow!("no Teams meeting recorded for this booking"))?;
    let ics = shared_ics(details);
    let mut last = None;
    for attempt in 0..PATCH_ATTEMPTS {
        let result = match api.calendar(pool, key, &meeting.source_id).await {
            Ok(calendar) => {
                calendar
                    .patch_times(&meeting.calendar_id, booking_uid, &ics)
                    .await
            }
            Err(error) => Err(error),
        };
        match result {
            Ok(moved) => return Ok(moved),
            Err(error) => {
                tracing::debug!(attempt, uid = %booking_uid, error = format!("{error:#}"), "microsoft teams: time patch failed");
                // Gone or refused for good: retrying now changes nothing.
                let permanent = matches!(
                    error.downcast_ref::<crate::providers::graph::GraphError>(),
                    Some(crate::providers::graph::GraphError::Http(403 | 404))
                );
                last = Some(error);
                if permanent {
                    break;
                }
                tokio::time::sleep(RETRY_DELAY).await;
            }
        }
    }
    Err(last.unwrap_or_else(|| anyhow::anyhow!("Teams time patch failed")))
}

#[cfg(test)]
#[path = "microsoft_teams_tests.rs"]
mod tests;
