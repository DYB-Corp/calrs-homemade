//! Microsoft Teams location (`microsoft_teams`), end to end through the web
//! handlers, with Microsoft Graph replaced by a fake
//! (`meeting::set_teams_api_for_tests`).

use super::*;
use crate::microsoft_teams::{MeetingAttendee, TeamsApi, TeamsCalendar, TeamsEvent};
use std::sync::Mutex;

const JOIN: &str = "https://teams.microsoft.com/l/meetup-join/19%3ameeting_web%40thread.v2/0";
const WORK_ID: &str = "8c2f6a4e-1b2d-4c3e-9f80-123456789abc";
const CALENDAR: &str = "AAMkTeamsCalendar";

#[derive(Default)]
struct Calls {
    created: Vec<(String, Vec<MeetingAttendee>)>,
    patched: Vec<String>,
}

/// Graph as the Teams module sees it. `allows = false` stands for a
/// calendar that offers no Teams meetings (the meeting is never created).
#[derive(Clone)]
struct FakeGraph {
    calls: Arc<Mutex<Calls>>,
    allows: bool,
}

impl FakeGraph {
    /// Installed for this test's thread; returns the call log.
    fn install(allows: bool) -> Arc<Mutex<Calls>> {
        let calls = Arc::new(Mutex::new(Calls::default()));
        crate::web::meeting::set_teams_api_for_tests(Box::new(FakeGraph {
            calls: calls.clone(),
            allows,
        }));
        calls
    }
}

#[async_trait::async_trait]
impl TeamsApi for FakeGraph {
    async fn calendar(
        &self,
        _pool: &SqlitePool,
        _key: &[u8; 32],
        _source_id: &str,
    ) -> anyhow::Result<Box<dyn TeamsCalendar>> {
        Ok(Box::new(self.clone()))
    }
}

#[async_trait::async_trait]
impl TeamsCalendar for FakeGraph {
    async fn allows_teams(&self, _calendar_id: &str) -> anyhow::Result<bool> {
        Ok(self.allows)
    }
    async fn create_meeting(
        &self,
        _calendar_id: &str,
        uid: &str,
        _ics: &str,
        attendees: &[MeetingAttendee],
    ) -> anyhow::Result<TeamsEvent> {
        self.calls
            .lock()
            .unwrap()
            .created
            .push((uid.to_string(), attendees.to_vec()));
        Ok(TeamsEvent {
            join_url: Some(JOIN.into()),
            created: true,
            is_meeting: true,
        })
    }
    async fn meeting(&self, _calendar_id: &str, _uid: &str) -> anyhow::Result<Option<TeamsEvent>> {
        Ok(None)
    }
    async fn patch_times(&self, _calendar_id: &str, uid: &str, _ics: &str) -> anyhow::Result<bool> {
        self.calls.lock().unwrap().patched.push(uid.to_string());
        Ok(true)
    }
}

/// The test user's Microsoft 365 work calendar, synced just now. Its token
/// cannot be decrypted: any generic Graph write or delete fails at once,
/// without a request, so only the Teams module (faked) reaches "Graph".
async fn connect_microsoft(pool: &SqlitePool, user_id: &str) -> String {
    sqlx::query(
        "INSERT INTO accounts (id, name, email, timezone, user_id)
         SELECT ?, u.name, u.email, 'UTC', u.id FROM users u
         WHERE u.id = ? AND NOT EXISTS (SELECT 1 FROM accounts a WHERE a.user_id = u.id)",
    )
    .bind(uuid::Uuid::new_v4().to_string())
    .bind(user_id)
    .execute(pool)
    .await
    .unwrap();
    let source_id = uuid::Uuid::new_v4().to_string();
    sqlx::query(
        "INSERT INTO caldav_sources (id, account_id, name, url, username, auth_type, oauth2_provider, provider_type, microsoft_user_id, access_token_enc, token_expires_at, write_calendar_href, enabled, last_synced, last_full_sync)
         SELECT ?, a.id, 'Microsoft Calendar', 'https://graph.microsoft.com/v1.0', 'host@example.com', 'oauth2', 'microsoft', 'microsoft', ?, 'unopenable', '2099-01-01T00:00:00', ?, 1, datetime('now'), datetime('now')
         FROM accounts a WHERE a.user_id = ?",
    )
    .bind(&source_id)
    .bind(WORK_ID)
    .bind(CALENDAR)
    .bind(user_id)
    .execute(pool)
    .await
    .unwrap();
    sqlx::query(
        "INSERT INTO calendars (id, source_id, href, display_name, is_busy) VALUES (?, ?, ?, 'Calendar', 1)",
    )
    .bind(uuid::Uuid::new_v4().to_string())
    .bind(&source_id)
    .bind(CALENDAR)
    .execute(pool)
    .await
    .unwrap();
    source_id
}

async fn use_teams(pool: &SqlitePool, et_id: &str) {
    sqlx::query("UPDATE event_types SET location_type = 'microsoft_teams', max_additional_guests = 2 WHERE id = ?")
        .bind(et_id)
        .execute(pool)
        .await
        .unwrap();
}

async fn test_user(pool: &SqlitePool) -> String {
    sqlx::query_scalar("SELECT id FROM users WHERE username = 'testuser'")
        .fetch_one(pool)
        .await
        .unwrap()
}

/// Book the test event type as a guest bringing a colleague; the booking.
async fn book(app: &Router, pool: &SqlitePool, et_id: &str) -> (String, String) {
    let csrf = "csrf-teams-book";
    let body = format!("{}&additional_guests=colleague%40test.com", book_body(csrf));
    let response = app
        .clone()
        .oneshot(post_form_unauthed(
            "/u/testuser/test-meeting/book",
            csrf,
            &body,
        ))
        .await
        .unwrap();
    let status = response.status();
    let page = body_string(response).await;
    assert!(status.is_success(), "{status}: {page}");
    let (id, uid): (String, String) =
        sqlx::query_as("SELECT id, uid FROM bookings WHERE event_type_id = ?")
            .bind(et_id)
            .fetch_one(pool)
            .await
            .unwrap_or_else(|_| panic!("no booking made: {page}"));
    (id, uid)
}

#[derive(Debug, sqlx::FromRow)]
struct Row {
    status: String,
    meeting_url: Option<String>,
    teams_meeting_user_id: Option<String>,
    teams_meeting_calendar: Option<String>,
    caldav_calendar_href: Option<String>,
    reschedule_token: Option<String>,
    confirm_token: Option<String>,
    start_at: String,
}

async fn row(pool: &SqlitePool, id: &str) -> Row {
    sqlx::query_as(
        "SELECT status, meeting_url, teams_meeting_user_id, teams_meeting_calendar, caldav_calendar_href, reschedule_token, confirm_token, start_at FROM bookings WHERE id = ?",
    )
    .bind(id)
    .fetch_one(pool)
    .await
    .unwrap()
}

/// A guest reschedule to the next day, same time.
async fn reschedule(app: &Router, token: &str) {
    let next =
        NaiveDate::parse_from_str(&far_future_monday(), "%Y-%m-%d").unwrap() + Duration::days(1);
    let csrf = "csrf-teams-resched";
    let response = app
        .clone()
        .oneshot(post_form_unauthed(
            &format!("/booking/reschedule/{token}"),
            csrf,
            &format!("_csrf={csrf}&date={next}&time=10%3A00&tz=UTC"),
        ))
        .await
        .unwrap();
    assert!(response.status().is_success(), "{}", response.status());
}

/// The booking's event in the host's synced calendar: the generic delete
/// clears it, which is how a test sees that the delete ran.
async fn cache_the_event(pool: &SqlitePool, source_id: &str, uid: &str) {
    sqlx::query(
        "INSERT INTO events (id, calendar_id, uid, summary, start_at, end_at, all_day, timezone, status, transp)
         SELECT ?, c.id, ?, 'Teams', '20300101T100000Z', '20300101T103000Z', 0, 'UTC', 'CONFIRMED', 'OPAQUE'
         FROM calendars c WHERE c.source_id = ?",
    )
    .bind(uuid::Uuid::new_v4().to_string())
    .bind(uid)
    .bind(source_id)
    .execute(pool)
    .await
    .unwrap();
}

async fn cached(pool: &SqlitePool, uid: &str) -> bool {
    sqlx::query_scalar::<_, i64>("SELECT COUNT(*) FROM events WHERE uid = ?")
        .bind(uid)
        .fetch_one(pool)
        .await
        .unwrap()
        > 0
}

#[tokio::test]
async fn a_booking_becomes_a_teams_meeting_with_its_guests() {
    let (app, pool, _, et_id) = setup_test_app().await;
    let host = test_user(&pool).await;
    connect_microsoft(&pool, &host).await;
    use_teams(&pool, &et_id).await;
    let calls = FakeGraph::install(true);

    let (id, uid) = book(&app, &pool, &et_id).await;
    let row = row(&pool, &id).await;
    assert_eq!(row.status, "confirmed");
    assert_eq!(row.meeting_url.as_deref(), Some(JOIN));
    assert_eq!(row.teams_meeting_user_id.as_deref(), Some(host.as_str()));
    assert_eq!(row.teams_meeting_calendar.as_deref(), Some(CALENDAR));
    // Recorded as the host's copy, which the write-back did not rewrite.
    assert_eq!(row.caldav_calendar_href.as_deref(), Some(CALENDAR));
    let writeback_error: Option<String> =
        sqlx::query_scalar("SELECT writeback_error FROM bookings WHERE id = ?")
            .bind(&id)
            .fetch_one(&pool)
            .await
            .unwrap();
    assert_eq!(writeback_error, None);

    let calls = calls.lock().unwrap();
    assert_eq!(calls.created.len(), 1);
    assert_eq!(calls.created[0].0, uid);
    let invited: Vec<&str> = calls.created[0]
        .1
        .iter()
        .map(|a| a.email.as_str())
        .collect();
    assert_eq!(invited, vec!["guest@test.com", "colleague@test.com"]);
    assert!(calls.patched.is_empty(), "a new meeting is not moved");
}

#[tokio::test]
async fn without_teams_the_booking_stands_with_the_label() {
    let (app, pool, _, et_id) = setup_test_app().await;
    let host = test_user(&pool).await;
    connect_microsoft(&pool, &host).await;
    use_teams(&pool, &et_id).await;
    let calls = FakeGraph::install(false);

    let csrf = "csrf-teams-nolink";
    let response = app
        .clone()
        .oneshot(post_form_unauthed(
            "/u/testuser/test-meeting/book",
            csrf,
            &book_body(csrf),
        ))
        .await
        .unwrap();
    let page = body_string(response).await;
    assert!(page.contains("Microsoft Teams"), "{page}");
    let (id,): (String,) = sqlx::query_as("SELECT id FROM bookings WHERE event_type_id = ?")
        .bind(&et_id)
        .fetch_one(&pool)
        .await
        .unwrap();
    let row = row(&pool, &id).await;
    assert_eq!(row.status, "confirmed");
    assert_eq!(row.meeting_url, None);
    assert_eq!(row.teams_meeting_user_id, None);
    assert!(calls.lock().unwrap().created.is_empty());
}

#[tokio::test]
async fn a_reschedule_moves_the_same_meeting() {
    let (app, pool, _, et_id) = setup_test_app().await;
    let host = test_user(&pool).await;
    connect_microsoft(&pool, &host).await;
    use_teams(&pool, &et_id).await;
    let calls = FakeGraph::install(true);
    let (id, uid) = book(&app, &pool, &et_id).await;
    let before = row(&pool, &id).await;

    reschedule(&app, before.reschedule_token.as_deref().unwrap()).await;
    let after = row(&pool, &id).await;
    assert_ne!(after.start_at, before.start_at, "moved");
    assert_eq!(after.status, "confirmed");
    assert_eq!(after.meeting_url.as_deref(), Some(JOIN), "same link");
    let calls = calls.lock().unwrap();
    assert_eq!(calls.created.len(), 1, "no second meeting");
    assert_eq!(calls.patched, vec![uid]);
}

#[tokio::test]
async fn a_reschedule_awaiting_approval_keeps_the_meeting_until_approved() {
    let (app, pool, _, et_id) = setup_test_app().await;
    let host = test_user(&pool).await;
    let source = connect_microsoft(&pool, &host).await;
    use_teams(&pool, &et_id).await;
    let calls = FakeGraph::install(true);
    let (id, uid) = book(&app, &pool, &et_id).await;
    cache_the_event(&pool, &source, &uid).await;
    sqlx::query("UPDATE event_types SET requires_confirmation = 1 WHERE id = ?")
        .bind(&et_id)
        .execute(&pool)
        .await
        .unwrap();

    reschedule(
        &app,
        row(&pool, &id).await.reschedule_token.as_deref().unwrap(),
    )
    .await;
    let pending = row(&pool, &id).await;
    assert_eq!(pending.status, "pending");
    // Deleting it would have Exchange cancel the meeting for the guests.
    assert!(cached(&pool, &uid).await, "the meeting was deleted");
    assert_eq!(pending.caldav_calendar_href.as_deref(), Some(CALENDAR));
    assert_eq!(
        pending.teams_meeting_user_id.as_deref(),
        Some(host.as_str())
    );
    assert!(calls.lock().unwrap().patched.is_empty());

    let csrf = "csrf-teams-approve";
    let response = app
        .clone()
        .oneshot(post_form_unauthed(
            &format!("/booking/approve/{}", pending.confirm_token.unwrap()),
            csrf,
            &format!("_csrf={csrf}"),
        ))
        .await
        .unwrap();
    assert!(response.status().is_success());
    let approved = row(&pool, &id).await;
    assert_eq!(approved.status, "confirmed");
    assert_eq!(approved.meeting_url.as_deref(), Some(JOIN));
    let calls = calls.lock().unwrap();
    assert_eq!(calls.created.len(), 1, "the same meeting, moved");
    assert_eq!(calls.patched, vec![uid]);
}

#[tokio::test]
async fn a_declined_reschedule_deletes_the_meeting() {
    let (app, pool, _, et_id) = setup_test_app().await;
    let host = test_user(&pool).await;
    let source = connect_microsoft(&pool, &host).await;
    use_teams(&pool, &et_id).await;
    FakeGraph::install(true);
    let (id, uid) = book(&app, &pool, &et_id).await;
    cache_the_event(&pool, &source, &uid).await;
    sqlx::query("UPDATE event_types SET requires_confirmation = 1 WHERE id = ?")
        .bind(&et_id)
        .execute(&pool)
        .await
        .unwrap();
    reschedule(
        &app,
        row(&pool, &id).await.reschedule_token.as_deref().unwrap(),
    )
    .await;
    let pending = row(&pool, &id).await;

    let csrf = "csrf-teams-decline";
    let response = app
        .clone()
        .oneshot(post_form_unauthed(
            &format!("/booking/decline/{}", pending.confirm_token.unwrap()),
            csrf,
            &format!("_csrf={csrf}"),
        ))
        .await
        .unwrap();
    assert!(response.status().is_success());
    assert_eq!(row(&pool, &id).await.status, "declined");
    assert!(!cached(&pool, &uid).await, "the meeting was left in place");
}

#[tokio::test]
async fn an_expired_reschedule_deletes_the_meeting() {
    let (app, pool, _, et_id) = setup_test_app().await;
    let host = test_user(&pool).await;
    let source = connect_microsoft(&pool, &host).await;
    use_teams(&pool, &et_id).await;
    FakeGraph::install(true);
    let (id, uid) = book(&app, &pool, &et_id).await;
    cache_the_event(&pool, &source, &uid).await;
    sqlx::query("UPDATE event_types SET requires_confirmation = 1 WHERE id = ?")
        .bind(&et_id)
        .execute(&pool)
        .await
        .unwrap();
    reschedule(
        &app,
        row(&pool, &id).await.reschedule_token.as_deref().unwrap(),
    )
    .await;
    sqlx::query("UPDATE bookings SET pending_expires_at = '2000-01-01T00:00:00Z' WHERE id = ?")
        .bind(&id)
        .execute(&pool)
        .await
        .unwrap();
    crate::web::pending::sweep_pending_requests(&pool, &[0u8; 32], Utc::now()).await;
    // The meeting is deleted in the background, beside the notifications.
    drain_emails(std::time::Duration::from_secs(10)).await;
    assert_eq!(row(&pool, &id).await.status, "declined");
    assert!(!cached(&pool, &uid).await, "the meeting was left in place");
}

#[tokio::test]
async fn a_guest_cancellation_deletes_the_meeting() {
    let (app, pool, _, et_id) = setup_test_app().await;
    let host = test_user(&pool).await;
    let source = connect_microsoft(&pool, &host).await;
    use_teams(&pool, &et_id).await;
    FakeGraph::install(true);
    let (id, uid) = book(&app, &pool, &et_id).await;
    cache_the_event(&pool, &source, &uid).await;
    let cancel_token: String = sqlx::query_scalar("SELECT cancel_token FROM bookings WHERE id = ?")
        .bind(&id)
        .fetch_one(&pool)
        .await
        .unwrap();
    let csrf = "csrf-teams-cancel";
    let response = app
        .clone()
        .oneshot(post_form_unauthed(
            &format!("/booking/cancel/{cancel_token}"),
            csrf,
            &format!("_csrf={csrf}"),
        ))
        .await
        .unwrap();
    assert!(response.status().is_success());
    assert_eq!(row(&pool, &id).await.status, "cancelled");
    assert!(!cached(&pool, &uid).await);
}

// --- Save guard ---

fn teams_form(csrf: &str, slug: &str, extra: &str) -> String {
    format!(
        "_csrf={csrf}&title=Teams+Call&slug={slug}&duration_min=30&location_type=microsoft_teams&avail_days=1,2,3,4,5&avail_start=09:00&avail_end=17:00{extra}"
    )
}

async fn location_of(pool: &SqlitePool, slug: &str) -> Option<String> {
    sqlx::query_scalar("SELECT location_type FROM event_types WHERE slug = ?")
        .bind(slug)
        .fetch_optional(pool)
        .await
        .unwrap()
}

#[tokio::test]
async fn a_personal_event_type_needs_a_microsoft_calendar() {
    let (app, pool, session, _) = setup_test_app().await;
    let host = test_user(&pool).await;
    let csrf = "csrf-teams-guard";
    let refused = app
        .clone()
        .oneshot(post_form(
            "/dashboard/event-types/test-meeting/edit",
            &session,
            csrf,
            &teams_form(csrf, "test-meeting", ""),
        ))
        .await
        .unwrap();
    let page = body_string(refused).await;
    assert!(
        page.contains("Microsoft Teams requires every host"),
        "{page}"
    );
    assert_ne!(
        location_of(&pool, "test-meeting").await.as_deref(),
        Some("microsoft_teams")
    );

    connect_microsoft(&pool, &host).await;
    let saved = app
        .oneshot(post_form(
            "/dashboard/event-types/test-meeting/edit",
            &session,
            csrf,
            &teams_form(csrf, "test-meeting", ""),
        ))
        .await
        .unwrap();
    assert!(saved.status().is_redirection(), "{}", saved.status());
    assert_eq!(
        location_of(&pool, "test-meeting").await.as_deref(),
        Some("microsoft_teams")
    );
}

#[tokio::test]
async fn a_team_event_type_needs_every_eligible_member_connected() {
    for mode in ["round_robin", "collective"] {
        let (app, pool, session, _) = setup_test_app().await;
        let admin = test_user(&pool).await;
        let (team_id, _) = seed_team_event_type(&pool).await;
        let member = insert_role_user(&pool, &format!("member-{mode}@test.com"), "user").await;
        sqlx::query(
            "INSERT OR IGNORE INTO team_members (team_id, user_id, role, source) VALUES (?, ?, 'member', 'direct')",
        )
        .bind(&team_id)
        .bind(&member)
        .execute(&pool)
        .await
        .unwrap();
        let members: Vec<String> =
            sqlx::query_scalar("SELECT user_id FROM team_members WHERE team_id = ?")
                .bind(&team_id)
                .fetch_all(&pool)
                .await
                .unwrap();
        connect_microsoft(&pool, &admin).await;
        let csrf = "csrf-teams-team";
        let uri = format!("/dashboard/group-event-types/{team_id}/team-sync/edit");
        let body = teams_form(csrf, "team-sync", &format!("&scheduling_mode={mode}"));
        let refused = app
            .clone()
            .oneshot(post_form(&uri, &session, csrf, &body))
            .await
            .unwrap();
        let page = body_string(refused).await;
        assert!(
            page.contains("Microsoft Teams requires every host"),
            "{mode}: {page}"
        );
        assert_ne!(
            location_of(&pool, "team-sync").await.as_deref(),
            Some("microsoft_teams"),
            "{mode}"
        );

        for user in members.iter().filter(|u| **u != admin) {
            connect_microsoft(&pool, user).await;
        }
        let saved = app
            .oneshot(post_form(&uri, &session, csrf, &body))
            .await
            .unwrap();
        assert!(
            saved.status().is_redirection(),
            "{mode}: {}",
            saved.status()
        );
        assert_eq!(
            location_of(&pool, "team-sync").await.as_deref(),
            Some("microsoft_teams"),
            "{mode}"
        );
    }
}

// --- Other locations are untouched ---

#[tokio::test]
async fn other_locations_never_reach_the_teams_module() {
    let (app, pool, _, et_id) = setup_test_app().await;
    let host = test_user(&pool).await;
    connect_microsoft(&pool, &host).await;
    sqlx::query("UPDATE event_types SET max_additional_guests = 2 WHERE id = ?")
        .bind(&et_id)
        .execute(&pool)
        .await
        .unwrap();
    let calls = FakeGraph::install(true);
    let (id, uid) = book(&app, &pool, &et_id).await;
    assert!(calls.lock().unwrap().created.is_empty());
    assert_eq!(row(&pool, &id).await.teams_meeting_user_id, None);
    assert!(!crate::microsoft_teams::exchange_invites_guests(&pool, &uid).await);
}

// --- Pages ---

#[tokio::test]
async fn the_confirmation_page_points_to_the_outlook_invitation() {
    let (app, pool, _, et_id) = setup_test_app().await;
    let host = test_user(&pool).await;
    connect_microsoft(&pool, &host).await;
    use_teams(&pool, &et_id).await;
    FakeGraph::install(true);
    let csrf = "csrf-teams-page";
    let response = app
        .oneshot(post_form_unauthed(
            "/u/testuser/test-meeting/book",
            csrf,
            &book_body(csrf),
        ))
        .await
        .unwrap();
    let page = body_string(response).await;
    assert!(
        page.contains("teams.microsoft.com"),
        "the link is shown: {page}"
    );
    assert!(page.contains(&crate::i18n::translate(
        "en",
        "email-teams-invite-separate",
        None
    )));
    assert!(
        !page.contains(&crate::i18n::translate(
            "en",
            "confirmed-add-to-calendar",
            None
        )),
        "no second calendar entry offered"
    );
}

#[tokio::test]
async fn the_confirmation_page_keeps_add_to_calendar_without_a_meeting() {
    let (app, pool, _, et_id) = setup_test_app().await;
    let host = test_user(&pool).await;
    connect_microsoft(&pool, &host).await;
    use_teams(&pool, &et_id).await;
    FakeGraph::install(false);
    let csrf = "csrf-teams-page-off";
    let response = app
        .oneshot(post_form_unauthed(
            "/u/testuser/test-meeting/book",
            csrf,
            &book_body(csrf),
        ))
        .await
        .unwrap();
    let page = body_string(response).await;
    assert!(page.contains(&crate::i18n::translate(
        "en",
        "confirmed-add-to-calendar",
        None
    )));
    assert!(!page.contains(&crate::i18n::translate(
        "en",
        "email-teams-invite-separate",
        None
    )));
}

#[tokio::test]
async fn public_pages_and_the_form_name_microsoft_teams() {
    let (app, pool, session, et_id) = setup_test_app().await;
    use_teams(&pool, &et_id).await;
    let profile = body_string(app.clone().oneshot(get("/u/testuser")).await.unwrap()).await;
    assert!(profile.contains("Microsoft Teams"), "landing row");
    let slots = body_string(
        app.clone()
            .oneshot(get("/u/testuser/test-meeting"))
            .await
            .unwrap(),
    )
    .await;
    assert!(slots.contains("Microsoft Teams"), "slot page");
    let form = body_string(
        app.oneshot(get_authed(
            "/dashboard/event-types/test-meeting/edit",
            &session,
        ))
        .await
        .unwrap(),
    )
    .await;
    assert!(
        form.contains("<option value=\"microsoft_teams\" selected"),
        "form"
    );
    assert!(form.contains("meeting-teams-hint"));
}

// --- Emails: no competing invitation ---

fn has_calendar_file(mail: &str) -> bool {
    mail.contains("text/calendar")
}

fn says(mail: &str, key: &str) -> bool {
    mail.contains(&crate::i18n::translate("en", key, None))
}

#[tokio::test]
async fn guests_get_no_calendar_file_beside_the_outlook_invitation() {
    let (app, pool, _, et_id) = setup_test_app().await;
    let (port, mails) = spawn_capturing_mta().await;
    use_capturing_mta(&pool, port).await;
    let host = test_user(&pool).await;
    connect_microsoft(&pool, &host).await;
    use_teams(&pool, &et_id).await;
    FakeGraph::install(true);
    let (id, _) = book(&app, &pool, &et_id).await;

    for guest in ["guest@test.com", "colleague@test.com"] {
        let sent = settled_mails_to(&mails, guest).await;
        assert_eq!(sent.len(), 1, "{guest}");
        assert!(!has_calendar_file(&sent[0]), "{guest}: {}", sent[0]);
        assert!(says(&sent[0], "email-teams-invite-separate"), "{guest}");
    }
    // The guest's confirmation shows the link (the attendees' copy shows no
    // location, as for every location type; Outlook's invitation has it).
    assert!(settled_mails_to(&mails, "guest@test.com").await[0].contains("teams.microsoft.com"));
    // The host organizes the meeting: their email keeps its file.
    let host_mail = settled_mails_to(&mails, "test@example.com").await;
    assert!(host_mail.iter().any(|m| has_calendar_file(m)));

    // A reschedule: the update comes from Outlook.
    let token = row(&pool, &id).await.reschedule_token.unwrap();
    mails.lock().unwrap().clear();
    reschedule(&app, &token).await;
    for guest in ["guest@test.com", "colleague@test.com"] {
        let sent = settled_mails_to(&mails, guest).await;
        assert!(!sent.is_empty(), "{guest}");
        for mail in &sent {
            assert!(!has_calendar_file(mail), "{guest}: {mail}");
        }
        assert!(
            sent.iter().any(|m| says(m, "email-teams-update-separate")),
            "{guest}"
        );
    }

    // A cancellation: so does the cancellation.
    let cancel_token: String = sqlx::query_scalar("SELECT cancel_token FROM bookings WHERE id = ?")
        .bind(&id)
        .fetch_one(&pool)
        .await
        .unwrap();
    mails.lock().unwrap().clear();
    let csrf = "csrf-teams-cancel-mail";
    app.clone()
        .oneshot(post_form_unauthed(
            &format!("/booking/cancel/{cancel_token}"),
            csrf,
            &format!("_csrf={csrf}"),
        ))
        .await
        .unwrap();
    for guest in ["guest@test.com", "colleague@test.com"] {
        let sent = settled_mails_to(&mails, guest).await;
        assert_eq!(sent.len(), 1, "{guest}");
        assert!(!has_calendar_file(&sent[0]), "{guest}: {}", sent[0]);
        assert!(says(&sent[0], "email-teams-cancel-separate"), "{guest}");
    }
}

#[tokio::test]
async fn without_a_meeting_the_guests_keep_the_calendar_file() {
    let (app, pool, _, et_id) = setup_test_app().await;
    let (port, mails) = spawn_capturing_mta().await;
    use_capturing_mta(&pool, port).await;
    let host = test_user(&pool).await;
    connect_microsoft(&pool, &host).await;
    use_teams(&pool, &et_id).await;
    FakeGraph::install(false);
    book(&app, &pool, &et_id).await;
    for guest in ["guest@test.com", "colleague@test.com"] {
        let sent = settled_mails_to(&mails, guest).await;
        assert_eq!(sent.len(), 1, "{guest}");
        assert!(has_calendar_file(&sent[0]), "{guest}");
        assert!(!says(&sent[0], "email-teams-invite-separate"), "{guest}");
    }
}
