import { useEffect, useRef, useState } from "react";
import "./staff-events.css";

const emptyEvent = () => ({ title: "", date: "", time: "", location: "", description: "" });
const answerLabel = { coming: "Coming", "not-coming": "Not coming", pending: "Not replied" };
const today = () => new Intl.DateTimeFormat("en-CA", { timeZone: "Europe/London", year: "numeric", month: "2-digit", day: "2-digit" }).format(new Date());
const eventDate = date => new Intl.DateTimeFormat("en-GB", { weekday: "long", day: "numeric", month: "long", year: "numeric", timeZone: "Europe/London" }).format(new Date(`${date}T12:00:00Z`));

async function api(path = "", options = {}) {
  const response = await fetch(`/api/staff-events${path}`, { ...options, headers: { "Content-Type": "application/json", "X-Staff-Events": "1" }, cache: "no-store" });
  const payload = await response.json();
  if (!response.ok) throw new Error(payload.error || "Could not save Staff Events.");
  return payload;
}

export default function StaffEvents({ navigation }) {
  const [data, setData] = useState({ events: [], canManage: false });
  const [loading, setLoading] = useState(true);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");
  const [notice, setNotice] = useState("");
  const [filter, setFilter] = useState("upcoming");
  const [editor, setEditor] = useState(null);
  const [cancelling, setCancelling] = useState(null);
  const cancelDialog = useRef(null);
  useEffect(() => { if (cancelling) cancelDialog.current?.showModal(); }, [cancelling]);
  async function load() { setData(await api()); }
  useEffect(() => {
    let active = true;
    api().then(result => { if (active) setData(result); }).catch(err => { if (active) setError(err.message); }).finally(() => { if (active) setLoading(false); });
    return () => { active = false; };
  }, []);
  async function action(work, message) {
    setBusy(true); setError(""); setNotice("");
    try { await work(); await load(); setNotice(message); }
    catch (err) { setError(err.message); }
    finally { setBusy(false); }
  }
  function save(event) {
    event.preventDefault();
    action(async () => {
      await api(editor.id ? `/${editor.id}` : "", { method: editor.id ? "PUT" : "POST", body: JSON.stringify(editor) });
      setEditor(null);
    }, editor.id ? "Event updated. Existing replies have been kept." : "Event posted. Staff can now reply.");
  }
  const upcoming = data.events.filter(event => event.status === "active" && event.date >= today());
  const visible = data.events.filter(event => filter === "all" || (event.status === "active" && event.date >= today()));
  const unanswered = upcoming.filter(event => event.myResponse === "pending").length;
  return <div className="app-shell"><div className="page staff-events-page">{navigation}
    <section className="panel staff-events-panel">
      <header className="staff-events-heading"><div><span className="staff-events-eyebrow">Together outside the everyday</span><h1>Staff Events</h1><p>See what’s planned and let us know if you’re coming.</p></div><div className="staff-events-actions"><button type="button" className="secondary-button" disabled={busy || loading} onClick={() => action(async () => {}, "Events refreshed.")}>Refresh</button>{data.canManage && <button type="button" disabled={busy || !!editor} onClick={() => { setEditor(emptyEvent()); setError(""); }}>Post an event</button>}</div></header>
      {error && <p className="flash error" role="alert">{error}{loading ? "" : " Use Refresh to load the latest events before trying again."}</p>}
      {notice && <p className="flash success" role="status">{notice}</p>}
      {editor && <form className="staff-events-editor" onSubmit={save}><h2>{editor.id ? "Edit event" : "New event"}</h2><div className="staff-events-fields">
        <label>Event title<input required maxLength={160} value={editor.title} onChange={e => setEditor({ ...editor, title: e.target.value })} disabled={busy} autoFocus /></label>
        <label>Date<input type="date" required min="2000-01-01" max="2100-12-31" value={editor.date} onChange={e => setEditor({ ...editor, date: e.target.value })} disabled={busy} /></label>
        <label>Time <small>(optional, UK time)</small><input type="time" value={editor.time} onChange={e => setEditor({ ...editor, time: e.target.value })} disabled={busy} /></label>
        <label>Location <small>(optional)</small><input maxLength={300} value={editor.location} onChange={e => setEditor({ ...editor, location: e.target.value })} disabled={busy} /></label>
        <label className="staff-events-description-field">Details <small>(optional)</small><textarea rows={3} maxLength={4000} value={editor.description} onChange={e => setEditor({ ...editor, description: e.target.value })} disabled={busy} /></label>
      </div><div className="staff-events-actions"><button type="submit" disabled={busy}>{busy ? "Saving…" : editor.id ? "Save changes" : "Post event"}</button><button type="button" className="secondary-button" disabled={busy} onClick={() => setEditor(null)}>Cancel</button></div></form>}
      <div className="staff-events-toolbar"><div className="staff-events-filters" aria-label="Event filters">{[["upcoming", "Upcoming"], ["all", "All events"]].map(([value, label]) => <button key={value} type="button" className="secondary-button" aria-pressed={filter === value} onClick={() => setFilter(value)}>{label}</button>)}</div><span>{upcoming.length} upcoming · {unanswered} awaiting your reply</span></div>
      {loading ? <p role="status">Loading staff events…</p> : visible.length === 0 ? <div className="staff-events-empty"><h2>{filter === "upcoming" ? "No upcoming events yet" : "No events posted yet"}</h2><p>{data.canManage ? "Post an event to get everyone together." : "New staff events will appear here. You’ll be able to choose Coming or Not coming."}</p></div> : <div className="staff-events-grid">{visible.map(event => <article key={event.id} className={`staff-event-card ${event.status === "cancelled" ? "is-cancelled" : ""}`}>
        <div className="staff-event-top"><span className={`staff-event-status ${event.status === "cancelled" ? "cancelled" : event.myResponse}`}>{event.status === "cancelled" ? "Cancelled" : answerLabel[event.myResponse]}</span>{event.date < today() && <span className="staff-event-past">Past event</span>}</div>
        <h2>{event.title}</h2><p className="staff-event-date">{eventDate(event.date)}{event.time && ` · ${event.time}`}</p>{event.location && <p className="staff-event-location">{event.location}</p>}{event.description && <p className="staff-event-description">{event.description}</p>}
        <div className="staff-event-counts"><span><strong>{event.counts.coming}</strong> coming</span><span><strong>{event.counts["not-coming"]}</strong> not coming</span>{data.canManage && <span><strong>{event.counts.pending}</strong> not replied</span>}</div>
        {event.status === "active" && <div className="staff-event-rsvp" role="group" aria-label={`Your response to ${event.title}`}>{["coming", "not-coming"].map(answer => <button key={answer} type="button" className={`secondary-button ${answer}`} aria-pressed={event.myResponse === answer} disabled={busy} onClick={() => action(() => api(`/${event.id}/response`, { method: "PUT", body: JSON.stringify({ answer, revision: event.revision }) }), `Your reply to ${event.title}: ${answerLabel[answer]}.`)}>{answerLabel[answer]}</button>)}</div>}
        {data.canManage && <><details className="staff-event-responses"><summary>View staff replies</summary>{["coming", "not-coming", "pending"].map(answer => <div key={answer}><h3>{answerLabel[answer]} ({event.counts[answer]})</h3><p>{event.people.filter(person => person.response === answer).map(person => person.name).join(", ") || "No one yet"}</p></div>)}</details>{event.status === "active" && <div className="staff-event-manage"><button type="button" className="secondary-button" disabled={busy || !!editor} onClick={() => { setEditor({ id: event.id, revision: event.revision, title: event.title, date: event.date, time: event.time, location: event.location, description: event.description }); window.scrollTo({ top: 0, behavior: "smooth" }); }}>Edit event</button><button type="button" className="secondary-button" disabled={busy} onClick={() => setCancelling(event)}>Cancel event</button></div>}</>}
      </article>)}</div>}
      {cancelling && <dialog ref={cancelDialog} className="staff-events-confirm" aria-labelledby="staff-events-cancel-title" onCancel={event => { event.preventDefault(); if (!busy) setCancelling(null); }}><div>{error && <p role="alert" className="flash error">{error}</p>}<h2 id="staff-events-cancel-title">Cancel {cancelling.title}?</h2><p>Staff will see that this event is cancelled. Existing replies will be kept.</p><div className="staff-events-actions"><button type="button" disabled={busy} onClick={() => action(async () => { await api(`/${cancelling.id}/cancel`, { method: "POST", body: JSON.stringify({ revision: cancelling.revision }) }); setCancelling(null); }, "Event cancelled.")}>Yes, cancel event</button><button type="button" className="secondary-button" disabled={busy} onClick={() => setCancelling(null)} autoFocus>Keep event</button></div></div></dialog>}
    </section>
  </div></div>;
}
