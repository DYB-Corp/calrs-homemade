use super::*;
use sqlx::sqlite::{SqliteConnectOptions, SqlitePoolOptions};
use std::str::FromStr;
use std::sync::{Arc, Mutex};

const KEY: [u8; 32] = [7; 32];
const JOIN: &str = "https://teams.microsoft.com/l/meetup-join/19%3ameeting_x%40thread.v2/0";
/// A work or school account's Graph user id (a GUID).
const WORK_ID: &str = "8c2f6a4e-1b2d-4c3e-9f80-123456789abc";
/// A personal Microsoft account's Graph user id (16 hex digits).
const PERSONAL_ID: &str = "00a1b2c3d4e5f678";

#[derive(Default)]
struct Calls {
    opened: Vec<String>,
    created: Vec<(String, String, String, Vec<MeetingAttendee>)>,
    patched: Vec<(String, String, String)>,
}

#[derive(Clone)]
struct Fake {
    calls: Arc<Mutex<Calls>>,
    allows: bool,
    create: Result<TeamsEvent, String>,
    /// What reading the event back gives, in turn (then the last one).
    reads: Arc<Mutex<Vec<Option<TeamsEvent>>>>,
    patch_failures: Arc<Mutex<u32>>,
}

impl Fake {
    fn new() -> Self {
        Self {
            calls: Arc::default(),
            allows: true,
            create: Ok(TeamsEvent {
                join_url: Some(JOIN.into()),
                created: true,
                is_meeting: true,
            }),
            reads: Arc::default(),
            patch_failures: Arc::default(),
        }
    }
}

#[async_trait]
impl TeamsApi for Fake {
    async fn calendar(
        &self,
        _pool: &SqlitePool,
        _key: &[u8; 32],
        source_id: &str,
    ) -> Result<Box<dyn TeamsCalendar>> {
        self.calls.lock().unwrap().opened.push(source_id.into());
        Ok(Box::new(self.clone()))
    }
}

#[async_trait]
impl TeamsCalendar for Fake {
    async fn allows_teams(&self, _calendar_id: &str) -> Result<bool> {
        Ok(self.allows)
    }
    async fn create_meeting(
        &self,
        calendar_id: &str,
        uid: &str,
        ics: &str,
        attendees: &[MeetingAttendee],
    ) -> Result<TeamsEvent> {
        self.calls.lock().unwrap().created.push((
            calendar_id.into(),
            uid.into(),
            ics.into(),
            attendees.to_vec(),
        ));
        self.create.clone().map_err(|e| anyhow::anyhow!(e))
    }
    async fn meeting(&self, _calendar_id: &str, _uid: &str) -> Result<Option<TeamsEvent>> {
        let mut reads = self.reads.lock().unwrap();
        Ok(if reads.len() > 1 {
            reads.remove(0)
        } else {
            reads.first().cloned().flatten()
        })
    }
    async fn patch_times(&self, calendar_id: &str, uid: &str, ics: &str) -> Result<bool> {
        let mut failures = self.patch_failures.lock().unwrap();
        if *failures > 0 {
            *failures -= 1;
            anyhow::bail!("throttled");
        }
        self.calls
            .lock()
            .unwrap()
            .patched
            .push((calendar_id.into(), uid.into(), ics.into()));
        Ok(true)
    }
}

async fn memory_pool() -> SqlitePool {
    let pool = SqlitePoolOptions::new()
        .max_connections(1)
        .connect_with(
            SqliteConnectOptions::from_str("sqlite::memory:")
                .unwrap()
                .foreign_keys(true),
        )
        .await
        .unwrap();
    crate::db::migrate(&pool).await.unwrap();
    pool
}

async fn insert_user(pool: &SqlitePool, email: &str, name: &str) -> String {
    let id = uuid::Uuid::new_v4().to_string();
    sqlx::query(
        "INSERT INTO users (id, email, name, role, auth_provider, username, enabled)
         VALUES (?, ?, ?, 'user', 'local', ?, 1)",
    )
    .bind(&id)
    .bind(email)
    .bind(name)
    .bind(email.split('@').next().unwrap())
    .execute(pool)
    .await
    .unwrap();
    sqlx::query(
        "INSERT INTO accounts (id, user_id, name, email, timezone) VALUES (?, ?, ?, ?, 'UTC')",
    )
    .bind(uuid::Uuid::new_v4().to_string())
    .bind(&id)
    .bind(name)
    .bind(email)
    .execute(pool)
    .await
    .unwrap();
    id
}

async fn account_of(pool: &SqlitePool, user_id: &str) -> String {
    sqlx::query_scalar("SELECT id FROM accounts WHERE user_id = ?")
        .bind(user_id)
        .fetch_one(pool)
        .await
        .unwrap()
}

/// A native Microsoft Graph source; `graph_user` picks work or personal.
async fn insert_graph_source(
    pool: &SqlitePool,
    user_id: &str,
    write_calendar: Option<&str>,
    graph_user: &str,
) -> String {
    let id = uuid::Uuid::new_v4().to_string();
    sqlx::query(
        "INSERT INTO caldav_sources (id, account_id, name, url, username, auth_type, oauth2_provider, provider_type, microsoft_user_id, write_calendar_href, enabled)
         VALUES (?, ?, 'Microsoft Calendar', 'https://graph.microsoft.com/v1.0', 'host@example.com', 'oauth2', 'microsoft', 'microsoft', ?, ?, 1)",
    )
    .bind(&id)
    .bind(account_of(pool, user_id).await)
    .bind(graph_user)
    .bind(write_calendar)
    .execute(pool)
    .await
    .unwrap();
    id
}

async fn insert_caldav_source(pool: &SqlitePool, user_id: &str) -> String {
    let id = uuid::Uuid::new_v4().to_string();
    sqlx::query(
        "INSERT INTO caldav_sources (id, account_id, name, url, username, write_calendar_href, enabled)
         VALUES (?, ?, 'Nextcloud', 'https://cloud.example.com/dav', 'u', '/dav/cal/', 1)",
    )
    .bind(&id)
    .bind(account_of(pool, user_id).await)
    .execute(pool)
    .await
    .unwrap();
    id
}

async fn insert_event_type(
    pool: &SqlitePool,
    owner_id: &str,
    team_id: Option<&str>,
    mode: &str,
) -> String {
    let id = uuid::Uuid::new_v4().to_string();
    sqlx::query(
        "INSERT INTO event_types (id, account_id, slug, title, duration_min, location_type, team_id, created_by_user_id, scheduling_mode, timezone)
         VALUES (?, ?, ?, 'Intro', 30, 'microsoft_teams', ?, ?, ?, 'UTC')",
    )
    .bind(&id)
    .bind(account_of(pool, owner_id).await)
    .bind(format!("et-{}", &id[..8]))
    .bind(team_id)
    .bind(owner_id)
    .bind(mode)
    .execute(pool)
    .await
    .unwrap();
    id
}

async fn insert_booking(
    pool: &SqlitePool,
    et_id: &str,
    assigned: Option<&str>,
) -> (String, String) {
    let id = uuid::Uuid::new_v4().to_string();
    let uid = format!("{id}@calrs");
    // One day each: the overlap index refuses two bookings at one time.
    let n: i64 = sqlx::query_scalar("SELECT COUNT(*) FROM bookings")
        .fetch_one(pool)
        .await
        .unwrap();
    let day = format!("2026-06-{:02}", 5 + n);
    sqlx::query(
        "INSERT INTO bookings (id, event_type_id, uid, guest_name, guest_email, guest_timezone, start_at, end_at, status, cancel_token, reschedule_token, assigned_user_id, notes, guest_phone)
         VALUES (?, ?, ?, 'Bob Guest', 'bob@example.com', 'UTC', ?, ?, 'confirmed', ?, ?, ?, 'secret note', '+33612345678')",
    )
    .bind(&id)
    .bind(et_id)
    .bind(&uid)
    .bind(format!("{day}T10:00:00"))
    .bind(format!("{day}T10:30:00"))
    .bind(uuid::Uuid::new_v4().to_string())
    .bind(uuid::Uuid::new_v4().to_string())
    .bind(assigned)
    .execute(pool)
    .await
    .unwrap();
    (id, uid)
}

async fn insert_team(pool: &SqlitePool, members: &[&str]) -> String {
    let id = uuid::Uuid::new_v4().to_string();
    sqlx::query(
        "INSERT INTO teams (id, name, slug, visibility, created_by) VALUES (?, 'Sales', ?, 'public', ?)",
    )
    .bind(&id)
    .bind(format!("t-{}", &id[..8]))
    .bind(members[0])
    .execute(pool)
    .await
    .unwrap();
    for member in members {
        sqlx::query(
            "INSERT INTO team_members (team_id, user_id, role, source) VALUES (?, ?, 'member', 'direct')",
        )
        .bind(&id)
        .bind(member)
        .execute(pool)
        .await
        .unwrap();
    }
    id
}

async fn add_attendee(pool: &SqlitePool, booking_id: &str, email: &str, by_claim: bool) {
    sqlx::query(
        "INSERT INTO booking_attendees (id, booking_id, email, added_by_claim) VALUES (?, ?, ?, ?)",
    )
    .bind(uuid::Uuid::new_v4().to_string())
    .bind(booking_id)
    .bind(email)
    .bind(by_claim)
    .execute(pool)
    .await
    .unwrap();
}

#[test]
fn join_urls_are_https_teams_links_only() {
    assert!(is_teams_join_url(JOIN));
    assert!(is_teams_join_url(
        "https://gov.teams.microsoft.com/l/meetup-join/x"
    ));
    assert!(is_teams_join_url("https://teams.live.com/meet/123"));
    assert!(!is_teams_join_url(
        "http://teams.microsoft.com/l/meetup-join/x"
    ));
    assert!(!is_teams_join_url(
        "https://teams.microsoft.com.evil.example/x"
    ));
    assert!(!is_teams_join_url("https://user@teams.microsoft.com/x"));
    assert!(!is_teams_join_url("javascript:alert(1)"));
    assert!(!is_teams_join_url(""));
}

#[tokio::test]
async fn only_work_or_school_graph_sources_with_a_write_calendar_qualify() {
    let pool = memory_pool().await;
    let work = insert_user(&pool, "work@example.com", "Work").await;
    let personal = insert_user(&pool, "personal@example.com", "Personal").await;
    let no_write = insert_user(&pool, "nowrite@example.com", "No Write").await;
    let caldav = insert_user(&pool, "caldav@example.com", "Caldav").await;
    insert_graph_source(&pool, &work, Some("cal-work"), WORK_ID).await;
    insert_graph_source(&pool, &personal, Some("cal-p"), PERSONAL_ID).await;
    insert_graph_source(&pool, &no_write, None, WORK_ID).await;
    insert_caldav_source(&pool, &caldav).await;
    assert!(crate::microsoft_oauth::is_personal_account(PERSONAL_ID));
    assert!(!crate::microsoft_oauth::is_personal_account(WORK_ID));
    assert!(user_has_teams_writeback(&pool, &work).await);
    assert!(!user_has_teams_writeback(&pool, &personal).await);
    assert!(!user_has_teams_writeback(&pool, &no_write).await);
    assert!(!user_has_teams_writeback(&pool, &caldav).await);
}

#[tokio::test]
async fn prereq_personal_event_type() {
    let pool = memory_pool().await;
    let alice = insert_user(&pool, "alice@example.com", "Alice").await;
    let error = teams_prereq_error(&pool, Some(&alice), None, None)
        .await
        .unwrap();
    assert!(error.contains("Alice"), "{error}");
    insert_graph_source(&pool, &alice, Some("cal"), WORK_ID).await;
    assert_eq!(
        teams_prereq_error(&pool, Some(&alice), None, None).await,
        None
    );
    assert!(teams_prereq_error(&pool, None, None, None).await.is_some());
}

#[tokio::test]
async fn prereq_team_event_types_need_every_eligible_member() {
    for mode in ["round_robin", "collective"] {
        let pool = memory_pool().await;
        let alice = insert_user(&pool, "alice@example.com", "Alice").await;
        let bob = insert_user(&pool, "bob@example.com", "Bob").await;
        let carol = insert_user(&pool, "carol@example.com", "Carol").await;
        let team = insert_team(&pool, &[&alice, &bob, &carol]).await;
        let et = insert_event_type(&pool, &alice, Some(&team), mode).await;
        insert_graph_source(&pool, &alice, Some("cal"), WORK_ID).await;
        insert_caldav_source(&pool, &bob).await;
        let error = teams_prereq_error(&pool, None, Some(&team), Some(&et))
            .await
            .unwrap();
        assert!(error.contains("Bob, Carol"), "{mode}: {error}");
        // Carol is off the roster (weight 0); Bob connects Microsoft 365.
        sqlx::query(
            "INSERT INTO event_type_member_weights (event_type_id, user_id, weight) VALUES (?, ?, 0)",
        )
        .bind(&et)
        .bind(&carol)
        .execute(&pool)
        .await
        .unwrap();
        insert_graph_source(&pool, &bob, Some("cal-b"), WORK_ID).await;
        assert_eq!(
            teams_prereq_error(&pool, None, Some(&team), Some(&et)).await,
            None,
            "{mode}"
        );
    }
}

#[tokio::test]
async fn prereq_team_without_eligible_member() {
    let pool = memory_pool().await;
    let alice = insert_user(&pool, "alice@example.com", "Alice").await;
    let team = insert_team(&pool, &[&alice]).await;
    sqlx::query("UPDATE users SET enabled = 0 WHERE id = ?")
        .bind(&alice)
        .execute(&pool)
        .await
        .unwrap();
    let error = teams_prereq_error(&pool, None, Some(&team), None)
        .await
        .unwrap();
    assert_eq!(
        error,
        crate::i18n::translate("en", "microsoft-teams-prereq-no-eligible", None)
    );
}

#[tokio::test]
async fn owner_is_elected_like_google_meet_then_frozen() {
    let pool = memory_pool().await;
    let alice = insert_user(&pool, "alice@example.com", "Alice").await;
    let bob = insert_user(&pool, "bob@example.com", "Bob").await;
    insert_graph_source(&pool, &alice, Some("cal-a"), WORK_ID).await;
    insert_graph_source(&pool, &bob, Some("cal-b"), WORK_ID).await;
    let team = insert_team(&pool, &[&alice, &bob]).await;

    let personal = insert_event_type(&pool, &bob, None, "round_robin").await;
    let (id, _) = insert_booking(&pool, &personal, None).await;
    assert_eq!(elect_teams_owner(&pool, &id).await, Some(bob.clone()));

    let rr = insert_event_type(&pool, &alice, Some(&team), "round_robin").await;
    let (id, _) = insert_booking(&pool, &rr, Some(&bob)).await;
    assert_eq!(elect_teams_owner(&pool, &id).await, Some(bob.clone()));

    // Collective: the first eligible member by name.
    let collective = insert_event_type(&pool, &bob, Some(&team), "collective").await;
    let (id, _) = insert_booking(&pool, &collective, None).await;
    assert_eq!(elect_teams_owner(&pool, &id).await, Some(alice.clone()));

    // Once created, the meeting stays with its holder.
    sqlx::query("UPDATE bookings SET teams_meeting_user_id = ?, teams_meeting_source_id = 's', teams_meeting_calendar = 'c' WHERE id = ?")
        .bind(&bob)
        .bind(&id)
        .execute(&pool)
        .await
        .unwrap();
    assert_eq!(elect_teams_owner(&pool, &id).await, Some(bob.clone()));
}

#[tokio::test]
async fn owner_without_a_teams_source_is_not_replaced() {
    let pool = memory_pool().await;
    let alice = insert_user(&pool, "alice@example.com", "Alice").await;
    let bob = insert_user(&pool, "bob@example.com", "Bob").await;
    insert_graph_source(&pool, &bob, Some("cal-b"), WORK_ID).await;
    let team = insert_team(&pool, &[&alice, &bob]).await;
    let rr = insert_event_type(&pool, &bob, Some(&team), "round_robin").await;
    let (id, _) = insert_booking(&pool, &rr, Some(&alice)).await;
    assert_eq!(elect_teams_owner(&pool, &id).await, None);
}

#[tokio::test]
async fn creates_the_meeting_with_the_guests_and_records_it() {
    let pool = memory_pool().await;
    let host = insert_user(&pool, "host@example.com", "Host").await;
    let source = insert_graph_source(&pool, &host, Some("cal-host"), WORK_ID).await;
    let et = insert_event_type(&pool, &host, None, "round_robin").await;
    let (id, uid) = insert_booking(&pool, &et, None).await;
    add_attendee(&pool, &id, "colleague@example.com", false).await;
    add_attendee(&pool, &id, "watcher@example.com", true).await;

    let fake = Fake::new();
    assert!(!exchange_invites_guests(&pool, &uid).await);
    let url = create_teams_for_booking(&pool, &KEY, &id, &fake).await;
    assert_eq!(url.as_deref(), Some(JOIN));

    {
        let calls = fake.calls.lock().unwrap();
        assert_eq!(calls.opened, vec![source.clone()]);
        let (calendar, created_uid, ics, attendees) = &calls.created[0];
        assert_eq!(calendar, "cal-host");
        assert_eq!(created_uid, &uid);
        assert_eq!(
            attendees
                .iter()
                .map(|a| a.email.as_str())
                .collect::<Vec<_>>(),
            vec!["bob@example.com", "colleague@example.com"]
        );
        assert_eq!(attendees[0].name, "Bob Guest");
        // Exchange forwards the description to every attendee.
        assert!(!ics.contains("secret note"), "{ics}");
        assert!(!ics.contains("+33612345678"), "{ics}");
    }

    assert_eq!(
        recorded_meeting(&pool, &uid).await,
        Some(TeamsMeeting {
            user_id: host.clone(),
            source_id: source.clone(),
            calendar_id: "cal-host".into()
        })
    );
    assert!(exchange_invites_guests(&pool, &uid).await);
    assert!(holds_the_meeting(&pool, &uid, &host).await);
    assert!(should_skip_graph_put(&pool, &uid, &host, &source, "cal-host").await);
    assert!(!should_skip_graph_put(&pool, &uid, &host, &source, "other-cal").await);
}

#[tokio::test]
async fn a_chosen_destination_holds_the_meeting() {
    let pool = memory_pool().await;
    let host = insert_user(&pool, "host@example.com", "Host").await;
    let source = insert_graph_source(&pool, &host, Some("cal-default"), WORK_ID).await;
    let et = insert_event_type(&pool, &host, None, "round_robin").await;
    let calendar_row = uuid::Uuid::new_v4().to_string();
    sqlx::query("INSERT INTO calendars (id, source_id, href, display_name) VALUES (?, ?, 'cal-sales', 'Sales')")
        .bind(&calendar_row)
        .bind(&source)
        .execute(&pool)
        .await
        .unwrap();
    sqlx::query("INSERT INTO event_type_write_targets (event_type_id, user_id, calendar_id) VALUES (?, ?, ?)")
        .bind(&et)
        .bind(&host)
        .bind(&calendar_row)
        .execute(&pool)
        .await
        .unwrap();
    let (id, uid) = insert_booking(&pool, &et, None).await;
    let fake = Fake::new();
    create_teams_for_booking(&pool, &KEY, &id, &fake).await;
    assert_eq!(fake.calls.lock().unwrap().created[0].0, "cal-sales");
    assert_eq!(
        recorded_meeting(&pool, &uid).await.unwrap().calendar_id,
        "cal-sales"
    );
}

#[tokio::test]
async fn no_join_url_keeps_the_meeting_recorded_without_a_link() {
    let pool = memory_pool().await;
    let host = insert_user(&pool, "host@example.com", "Host").await;
    insert_graph_source(&pool, &host, Some("cal"), WORK_ID).await;
    let et = insert_event_type(&pool, &host, None, "round_robin").await;
    for join_url in [None, Some("https://evil.example/join".to_string())] {
        let (id, uid) = insert_booking(&pool, &et, None).await;
        let mut fake = Fake::new();
        fake.create = Ok(TeamsEvent {
            join_url,
            created: true,
            is_meeting: true,
        });
        assert_eq!(
            create_teams_for_booking(&pool, &KEY, &id, &fake).await,
            None
        );
        // Exchange invited the guests anyway: no competing .ics from calrs.
        assert!(exchange_invites_guests(&pool, &uid).await);
    }
}

#[tokio::test]
async fn nothing_is_recorded_when_graph_refuses_or_teams_is_off() {
    let pool = memory_pool().await;
    let host = insert_user(&pool, "host@example.com", "Host").await;
    insert_graph_source(&pool, &host, Some("cal"), WORK_ID).await;
    let et = insert_event_type(&pool, &host, None, "round_robin").await;

    let (id, uid) = insert_booking(&pool, &et, None).await;
    let mut refused = Fake::new();
    refused.create = Err("HTTP 403".into());
    assert_eq!(
        create_teams_for_booking(&pool, &KEY, &id, &refused).await,
        None
    );
    assert!(!exchange_invites_guests(&pool, &uid).await);

    let (id, uid) = insert_booking(&pool, &et, None).await;
    let mut off = Fake::new();
    off.allows = false;
    assert_eq!(create_teams_for_booking(&pool, &KEY, &id, &off).await, None);
    assert!(off.calls.lock().unwrap().created.is_empty());
    assert!(!exchange_invites_guests(&pool, &uid).await);
}

#[tokio::test]
async fn no_host_able_to_hold_it_creates_nothing() {
    let pool = memory_pool().await;
    let host = insert_user(&pool, "host@example.com", "Host").await;
    insert_graph_source(&pool, &host, Some("cal"), PERSONAL_ID).await;
    let et = insert_event_type(&pool, &host, None, "round_robin").await;
    let (id, _) = insert_booking(&pool, &et, None).await;
    let fake = Fake::new();
    assert_eq!(
        create_teams_for_booking(&pool, &KEY, &id, &fake).await,
        None
    );
    assert!(fake.calls.lock().unwrap().opened.is_empty());
}

#[tokio::test]
async fn a_second_create_goes_to_the_recorded_calendar() {
    let pool = memory_pool().await;
    let host = insert_user(&pool, "host@example.com", "Host").await;
    let source = insert_graph_source(&pool, &host, Some("cal"), WORK_ID).await;
    let et = insert_event_type(&pool, &host, None, "round_robin").await;
    let (id, _) = insert_booking(&pool, &et, None).await;
    let fake = Fake::new();
    create_teams_for_booking(&pool, &KEY, &id, &fake).await;
    sqlx::query("UPDATE caldav_sources SET write_calendar_href = 'moved' WHERE id = ?")
        .bind(&source)
        .execute(&pool)
        .await
        .unwrap();
    create_teams_for_booking(&pool, &KEY, &id, &fake).await;
    let calls = fake.calls.lock().unwrap();
    assert_eq!(calls.created[1].0, "cal");
}

#[tokio::test]
async fn patch_moves_the_recorded_meeting_and_retries() {
    let pool = memory_pool().await;
    let host = insert_user(&pool, "host@example.com", "Host").await;
    insert_graph_source(&pool, &host, Some("cal"), WORK_ID).await;
    let et = insert_event_type(&pool, &host, None, "round_robin").await;
    let (id, uid) = insert_booking(&pool, &et, None).await;
    let details = crate::email::BookingDetails {
        uid: uid.clone(),
        notes: Some("secret note".into()),
        ..Default::default()
    };

    let fake = Fake::new();
    assert!(patch_meeting_times(&pool, &KEY, &uid, &details, &fake)
        .await
        .is_err());

    create_teams_for_booking(&pool, &KEY, &id, &fake).await;
    *fake.patch_failures.lock().unwrap() = 2;
    assert!(patch_meeting_times(&pool, &KEY, &uid, &details, &fake)
        .await
        .unwrap());
    {
        let calls = fake.calls.lock().unwrap();
        assert_eq!(calls.patched.len(), 1);
        assert_eq!(calls.patched[0].0, "cal");
        assert!(!calls.patched[0].2.contains("secret note"));
    }

    *fake.patch_failures.lock().unwrap() = 3;
    assert!(patch_meeting_times(&pool, &KEY, &uid, &details, &fake)
        .await
        .is_err());
}

#[tokio::test]
async fn forgetting_the_meeting_releases_the_booking() {
    let pool = memory_pool().await;
    let host = insert_user(&pool, "host@example.com", "Host").await;
    insert_graph_source(&pool, &host, Some("cal"), WORK_ID).await;
    let et = insert_event_type(&pool, &host, None, "round_robin").await;
    let (id, uid) = insert_booking(&pool, &et, None).await;
    create_teams_for_booking(&pool, &KEY, &id, &Fake::new()).await;
    forget_meeting(&pool, &uid).await;
    assert_eq!(recorded_meeting(&pool, &uid).await, None);
    assert!(!holds_the_meeting(&pool, &uid, &host).await);
}

fn meeting(join_url: Option<&str>, is_meeting: bool) -> Option<TeamsEvent> {
    Some(TeamsEvent {
        join_url: join_url.map(str::to_string),
        created: false,
        is_meeting,
    })
}

#[tokio::test]
async fn a_create_whose_answer_was_lost_is_found_and_recorded() {
    let pool = memory_pool().await;
    let host = insert_user(&pool, "host@example.com", "Host").await;
    insert_graph_source(&pool, &host, Some("cal"), WORK_ID).await;
    let et = insert_event_type(&pool, &host, None, "round_robin").await;

    // The POST landed, its answer did not: Exchange invited the guests.
    let (id, uid) = insert_booking(&pool, &et, None).await;
    let mut fake = Fake::new();
    fake.create = Err("transport".into());
    *fake.reads.lock().unwrap() = vec![meeting(Some(JOIN), true)];
    assert_eq!(
        create_teams_for_booking(&pool, &KEY, &id, &fake)
            .await
            .as_deref(),
        Some(JOIN)
    );
    assert!(exchange_invites_guests(&pool, &uid).await);

    // Nothing landed.
    let (id, uid) = insert_booking(&pool, &et, None).await;
    let mut fake = Fake::new();
    fake.create = Err("transport".into());
    assert_eq!(
        create_teams_for_booking(&pool, &KEY, &id, &fake).await,
        None
    );
    assert!(!exchange_invites_guests(&pool, &uid).await);
}

#[tokio::test]
async fn a_plain_copy_already_there_is_not_taken_for_a_meeting() {
    let pool = memory_pool().await;
    let host = insert_user(&pool, "host@example.com", "Host").await;
    insert_graph_source(&pool, &host, Some("cal"), WORK_ID).await;
    let et = insert_event_type(&pool, &host, None, "round_robin").await;
    let (id, uid) = insert_booking(&pool, &et, None).await;
    let mut fake = Fake::new();
    fake.create = Ok(meeting(None, false).unwrap());
    assert_eq!(
        create_teams_for_booking(&pool, &KEY, &id, &fake).await,
        None
    );
    assert!(!exchange_invites_guests(&pool, &uid).await);
}

#[tokio::test]
async fn a_join_url_filled_in_later_is_read_back() {
    let pool = memory_pool().await;
    let host = insert_user(&pool, "host@example.com", "Host").await;
    insert_graph_source(&pool, &host, Some("cal"), WORK_ID).await;
    let et = insert_event_type(&pool, &host, None, "round_robin").await;
    let (id, _) = insert_booking(&pool, &et, None).await;
    let mut fake = Fake::new();
    fake.create = Ok(TeamsEvent {
        join_url: None,
        created: true,
        is_meeting: true,
    });
    *fake.reads.lock().unwrap() = vec![meeting(None, true), meeting(Some(JOIN), true)];
    assert_eq!(
        create_teams_for_booking(&pool, &KEY, &id, &fake)
            .await
            .as_deref(),
        Some(JOIN)
    );
}

#[test]
fn the_shared_ics_leaves_out_what_only_the_host_reads() {
    let details = crate::email::BookingDetails {
        event_title: "Intro".into(),
        date: "2026-06-05".into(),
        start_time: "10:00".into(),
        end_time: "10:30".into(),
        guest_name: "Bob".into(),
        guest_email: "bob@example.com".into(),
        guest_timezone: "UTC".into(),
        host_name: "Host".into(),
        host_email: "host@example.com".into(),
        uid: "u@calrs".into(),
        notes: Some("secret note".into()),
        guest_phone: Some("+33612345678".into()),
        answers: vec![crate::email::BookingAnswer {
            key: "budget".into(),
            kind: "short_text".into(),
            label: "Budget".into(),
            value: "confidential answer".into(),
            in_calendar: true,
            ..Default::default()
        }],
        ..Default::default()
    };
    // The host's own copy carries them...
    let host_copy = crate::email::generate_ics_caldav(&details);
    assert!(host_copy.contains("confidential answer"));
    assert!(host_copy.contains("+33612345678"));
    // ...the one Exchange sends to the attendees does not.
    let shared = shared_ics(&details);
    for secret in ["confidential answer", "+33612345678", "secret note"] {
        assert!(!shared.contains(secret), "{secret} in {shared}");
    }
}

#[test]
fn a_claimant_keeps_the_calendar_file_exchange_never_sends_them() {
    let details = crate::email::BookingDetails {
        outlook_invites: true,
        additional_attendees: vec!["colleague@example.com".into(), "watcher@example.com".into()],
        // Listed with a language: the watcher who claimed the booking.
        attendee_languages: vec![("watcher@example.com".into(), Some("fr".into()))],
        ..Default::default()
    };
    assert!(
        crate::email::attendee_booking_details(&details, "colleague@example.com").outlook_invites
    );
    assert!(
        !crate::email::attendee_booking_details(&details, "watcher@example.com").outlook_invites
    );
    let cancelled = crate::email::CancellationDetails {
        outlook_invites: true,
        attendee_languages: details.attendee_languages.clone(),
        ..Default::default()
    };
    assert!(
        crate::email::attendee_cancellation_details(&cancelled, "colleague@example.com")
            .outlook_invites
    );
    assert!(
        !crate::email::attendee_cancellation_details(&cancelled, "watcher@example.com")
            .outlook_invites
    );
}
