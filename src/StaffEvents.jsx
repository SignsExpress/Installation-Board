import { useEffect, useRef, useState } from "react";
import "./staff-events.css";

const emptyEvent = () => ({ title: "", date: "", time: "", location: "", description: "", audience: "all", invitedUserIds: [], guests: [], internalNotes: "", capacity: null });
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
  const unanswered = upcoming.filter(event => event.isInvited && event.myResponse === "pending").length;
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
      </div>
      <fieldset className="staff-events-invites" disabled={busy}><legend>Who is this event available to?</legend><label className="staff-events-choice"><input type="radio" name="event-audience" checked={editor.audience === "all"} onChange={() => setEditor({ ...editor, audience: "all" })} />All staff</label><label className="staff-events-choice"><input type="radio" name="event-audience" checked={editor.audience === "selected"} onChange={() => setEditor({ ...editor, audience: "selected" })} />Selected staff only</label>
        {editor.audience === "selected" && <><p>Only selected staff will see this event. Custom guests are managed by you.</p><div className="staff-events-staff-options">{(data.staff || []).map(person => <label key={person.id} className="staff-events-choice"><input type="checkbox" checked={editor.invitedUserIds.includes(person.id)} onChange={e => setEditor({ ...editor, invitedUserIds: e.target.checked ? [...editor.invitedUserIds, person.id] : editor.invitedUserIds.filter(id => id !== person.id) })} />{person.name}</label>)}</div></>}
      </fieldset>
      <section className="staff-events-private-editor"><h3>Custom guests</h3><p>Add subcontractors or other people without a portal account. You can mark their attendance after saving.</p>{editor.guests.map((guest, index) => <div className="staff-events-guest-input" key={guest.id || `new-${index}`}><label>Guest {index + 1}<input value={guest.name} required maxLength={160} disabled={busy} onChange={e => setEditor({ ...editor, guests: editor.guests.map((item, at) => at === index ? { ...item, name: e.target.value } : item) })} /></label><button type="button" disabled={busy} onClick={() => setEditor({ ...editor, guests: editor.guests.filter((_item, at) => at !== index) })}>Remove guest</button></div>)}<button type="button" disabled={busy || editor.guests.length >= 100} onClick={() => setEditor({ ...editor, guests: [...editor.guests, { name: "" }] })}>Add custom person</button></section>
      <section className="staff-events-private-editor"><h3>Available spaces</h3><label className="staff-events-choice"><input type="checkbox" checked={editor.capacity !== null} disabled={busy} onChange={e => setEditor({ ...editor, capacity: e.target.checked ? 1 : null })} />Limit spaces — first come, first served</label>{editor.capacity !== null && <label className="staff-events-capacity">Total available spaces<input type="number" required min="1" max="10000" step="1" value={editor.capacity} disabled={busy} onChange={e => setEditor({ ...editor, capacity: e.target.value })} /></label>}<p>Everyone marked Coming uses one space, including custom guests. Choosing Not coming releases their space.</p></section>
      <label className="staff-events-notes-editor">Internal notes — only you can see these<textarea rows={3} maxLength={6000} value={editor.internalNotes} disabled={busy} onChange={e => setEditor({ ...editor, internalNotes: e.target.value })} /></label>
      <div className="staff-events-actions"><button type="submit" disabled={busy}>{busy ? "Saving…" : editor.id ? "Save changes" : "Post event"}</button><button type="button" className="secondary-button" disabled={busy} onClick={() => setEditor(null)}>Cancel</button></div></form>}
      <div className="staff-events-toolbar"><div className="staff-events-filters" aria-label="Event filters">{[["upcoming", "Upcoming"], ["all", "All events"]].map(([value, label]) => <button key={value} type="button" className="secondary-button" aria-pressed={filter === value} onClick={() => setFilter(value)}>{label}</button>)}</div><span>{upcoming.length} upcoming · {unanswered} awaiting your reply</span></div>
      {loading ? <p role="status">Loading staff events…</p> : visible.length === 0 ? <div className="staff-events-empty"><h2>{filter === "upcoming" ? "No upcoming events yet" : "No events posted yet"}</h2><p>{data.canManage ? "Post an event to get everyone together." : "New staff events will appear here. You’ll be able to choose Coming or Not coming."}</p></div> : <div className="staff-events-grid">{visible.map(event => <article key={event.id} className={`staff-event-card ${event.status === "cancelled" ? "is-cancelled" : ""}`}>
        <div className="staff-event-top"><span className={`staff-event-status ${event.status === "cancelled" ? "cancelled" : event.myResponse}`}>{event.status === "cancelled" ? "Cancelled" : event.isInvited ? answerLabel[event.myResponse] : "Organiser"}</span>{event.date < today() && <span className="staff-event-past">Past event</span>}{data.canManage && <span className="staff-event-past">{event.audience === "selected" ? "Selected staff" : "All staff"}</span>}</div>
        <h2>{event.title}</h2><p className="staff-event-date">{eventDate(event.date)}{event.time && ` · ${event.time}`}</p>{event.location && <p className="staff-event-location">{event.location}</p>}{event.description && <p className="staff-event-description">{event.description}</p>}
        <div className="staff-event-counts"><span><strong>{event.counts.coming}</strong> coming</span>{data.canManage && <><span><strong>{event.counts["not-coming"]}</strong> not coming</span><span><strong>{event.counts.pending}</strong> not replied</span></>}</div>
        <section className="staff-event-coming"><h3>Who’s coming</h3>{event.comingNames?.length ? <ul>{event.comingNames.map((name, index) => <li key={index}>{name}</li>)}</ul> : <p>No one confirmed yet.</p>}</section>
        {event.capacity && <p className={`staff-event-spaces ${event.spacesRemaining === 0 ? "is-full" : ""}`}>{event.spacesRemaining === 0 ? "Fully booked" : `${event.spacesRemaining} of ${event.capacity} spaces available`}<small>First come, first served</small></p>}
        {event.status === "active" && event.isInvited && <div className="staff-event-rsvp" role="group" aria-label={`Your response to ${event.title}`}>{["coming", "not-coming"].map(answer => <button key={answer} type="button" className={`secondary-button ${answer}`} aria-pressed={event.myResponse === answer} disabled={busy || (answer === "coming" && event.spacesRemaining === 0 && event.myResponse !== "coming")} onClick={() => action(() => api(`/${event.id}/response`, { method: "PUT", body: JSON.stringify({ answer, revision: event.revision }) }), `Your reply to ${event.title}: ${answerLabel[answer]}.`)}>{answerLabel[answer]}</button>)}</div>}
        {data.canManage && <>
          {event.internalNotes && <section className="staff-event-internal"><h3>Internal notes · only you</h3><p>{event.internalNotes}</p></section>}
          <details className="staff-event-responses"><summary>People and attendance ({event.people.length})</summary><p>Click a response to update someone’s attendance.</p><ul className="staff-event-people">{event.people.map(person => <li key={person.id}><div><strong>{person.name}</strong>{person.kind === "guest" && <small>Custom guest</small>}<span>{answerLabel[person.response]}</span></div><div className="staff-event-person-buttons" role="group" aria-label={`Attendance for ${person.name}`}>{["coming", "not-coming", "pending"].map(answer => <button key={answer} type="button" className={answer} aria-pressed={person.response === answer} disabled={busy || event.status !== "active" || (answer === "coming" && event.spacesRemaining === 0 && person.response !== "coming")} onClick={() => action(() => api(`/${event.id}/people/${encodeURIComponent(person.id)}/response`, { method: "PUT", body: JSON.stringify({ answer, revision: event.revision }) }), `${person.name}: ${answerLabel[answer]}.`)}>{answer === "pending" ? "Clear" : answerLabel[answer]}</button>)}</div></li>)}</ul>{!event.people.length && <p>No people selected. Edit the event to add staff or custom guests.</p>}</details>
          {event.status === "active" && <div className="staff-event-manage"><button type="button" className="secondary-button" disabled={busy || !!editor} onClick={() => { setEditor({ ...emptyEvent(), id: event.id, revision: event.revision, title: event.title, date: event.date, time: event.time, location: event.location, description: event.description, audience: event.audience, invitedUserIds: event.invitedUserIds, guests: event.guests, internalNotes: event.internalNotes, capacity: event.capacity }); window.scrollTo({ top: 0, behavior: "smooth" }); }}>Edit event</button><button type="button" className="secondary-button" disabled={busy} onClick={() => setCancelling(event)}>Cancel event</button></div>}</>}
      </article>)}</div>}
      {cancelling && <dialog ref={cancelDialog} className="staff-events-confirm" aria-labelledby="staff-events-cancel-title" onCancel={event => { event.preventDefault(); if (!busy) setCancelling(null); }}><div>{error && <p role="alert" className="flash error">{error}</p>}<h2 id="staff-events-cancel-title">Cancel {cancelling.title}?</h2><p>Staff will see that this event is cancelled. Existing replies will be kept.</p><div className="staff-events-actions"><button type="button" disabled={busy} onClick={() => action(async () => { await api(`/${cancelling.id}/cancel`, { method: "POST", body: JSON.stringify({ revision: cancelling.revision }) }); setCancelling(null); }, "Event cancelled.")}>Yes, cancel event</button><button type="button" className="secondary-button" disabled={busy} onClick={() => setCancelling(null)} autoFocus>Keep event</button></div></div></dialog>}
    </section>
  </div></div>;
}
