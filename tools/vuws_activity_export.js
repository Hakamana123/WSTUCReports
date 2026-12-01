/*
  vUWS activity export - bookmarklet source.

  Readable source for the "Export student activity logs" bookmark. Don't
  paste this file into a bookmark: run `py tools/build_bookmarklet.py` and
  paste the contents of tools/vuws_activity_export.bookmarklet.txt instead.

  Output: vUWS_activity_<COURSE>_<from>_to_<to>.csv, one row per student
  click, read by student_tracker/parsers/activity_log.py. Columns:
    Course ID, Course Name, Student Name, Student ID, Username,
    Event Date (Sydney), Event, Item Title, Content Type,
    Gradebook Category, IP Address

  ENROLLED rows: every enrolled student also gets one row with Event =
  ENROLLED and no date, whether or not they clicked. That gives the CSV the
  full class, so students who never visited can be counted without a class
  list. Students whose course membership is unavailable (usually
  withdrawn) get no ENROLLED row; any clicks they made are still exported.

  Style rules (the build step relies on them):
    - block comments only, never line comments
    - every statement ends with a semicolon
    - no slash-star sequence inside strings or regexes
*/
(async () => {
  const ORIGIN = "https://vuws.westernsydney.edu.au";
  const API = ORIGIN + "/learn/api";
  const LOG_PAGE = 500;      /* events asked for per activity-log request */
  const LOG_MAX_PAGES = 200; /* safety stop: 100,000 events per student */

  if (location.origin !== ORIGIN) {
    alert("Open vUWS (vuws.westernsydney.edu.au) and log in first, then click this bookmark again.");
    return;
  }
  if (document.getElementById("vx-modal")) return;

  const getJson = async (path) => {
    const url = path.startsWith("http") ? path
      : path.startsWith("/learn/") ? ORIGIN + path
      : API + path;
    const res = await fetch(url, { credentials: "include" });
    if (!res.ok) throw new Error(res.status + " " + url.split("?")[0]);
    return res.json();
  };

  /* Public API list endpoints: follow paging.nextPage until it runs out. */
  const getAll = async (path) => {
    let out = [];
    let next = path;
    while (next) {
      const page = await getJson(next);
      out = out.concat(page.results || []);
      next = page.paging && page.paging.nextPage;
    }
    return out;
  };

  /* Activity log: follow paging.nextPage when vUWS sends one; otherwise, if
     a page comes back full, ask for the next offset ourselves. Stops on a
     short page, an empty page, or a page identical to the last one (in case
     the endpoint ignores offset). */
  const getActivityLog = async (courseId, userId, since, until) => {
    const base = "/v1/courses/" + courseId + "/users/" + userId + "/studentActivityLog"
      + "?since=" + encodeURIComponent(since)
      + "&until=" + encodeURIComponent(until)
      + "&filterType=ALL&limit=" + LOG_PAGE + "&sort=timestamp(desc)";
    let out = [];
    let next = base + "&offset=0";
    let offset = 0;
    let lastKey = null;
    for (let n = 0; next && n < LOG_MAX_PAGES; n++) {
      const page = await getJson(next);
      const rows = Array.isArray(page) ? page : (page.results || []);
      if (!rows.length) break;
      const key = JSON.stringify(rows[0]) + "|" + rows.length;
      if (key === lastKey) break;
      lastKey = key;
      out = out.concat(rows);
      if (page.paging && page.paging.nextPage) {
        next = page.paging.nextPage;
      } else if (rows.length >= LOG_PAGE) {
        offset += rows.length;
        next = base + "&offset=" + offset;
      } else {
        next = null;
      }
    }
    return out;
  };

  const csvCell = (v) => {
    v = v == null ? "" : String(v);
    return /[",\n\r]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v;
  };
  const html = (v) => String(v == null ? "" : v).replace(/[&<>"]/g,
    (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[ch]);
  const isoDay = (d) => d.getFullYear() + "-"
    + String(d.getMonth() + 1).padStart(2, "0") + "-"
    + String(d.getDate()).padStart(2, "0");

  const modal = document.createElement("div");
  modal.id = "vx-modal";
  modal.innerHTML = `
<style>
#vx-modal{position:fixed;inset:0;background:rgba(0,0,0,.45);z-index:2147483647;display:flex;align-items:center;justify-content:center;font:14px/1.4 system-ui,sans-serif;color:#222}
#vx-modal .bx{background:#fff;width:min(760px,94vw);max-height:90vh;display:flex;flex-direction:column;border-radius:8px;box-shadow:0 10px 40px rgba(0,0,0,.3)}
#vx-modal header{padding:14px 18px;border-bottom:1px solid #ddd;display:flex;justify-content:space-between;align-items:center}
#vx-modal h2{margin:0;font-size:17px}
#vx-modal .ctl{padding:12px 18px;display:flex;flex-wrap:wrap;gap:10px;align-items:center;border-bottom:1px solid #eee}
#vx-modal input[type=text]{flex:1;min-width:180px;padding:6px 8px;border:1px solid #bbb;border-radius:4px}
#vx-modal input[type=date]{padding:5px;border:1px solid #bbb;border-radius:4px}
#vx-modal .lst{overflow:auto;flex:1;padding:4px 18px}
#vx-modal label.row{display:flex;gap:10px;padding:6px 0;border-bottom:1px solid #f1f1f1;cursor:pointer}
#vx-modal .meta{color:#666;font-size:12px}
#vx-modal footer{padding:12px 18px;border-top:1px solid #ddd;display:flex;gap:10px;align-items:center}
#vx-modal button{padding:7px 14px;border-radius:4px;border:1px solid #888;background:#f4f4f4;cursor:pointer}
#vx-modal button.pri{background:#00627a;color:#fff;border-color:#00627a}
#vx-modal button:disabled{opacity:.5;cursor:default}
#vx-modal .st{flex:1;color:#444;font-size:13px}
#vx-modal input[type=checkbox]{appearance:auto!important;-webkit-appearance:checkbox!important;opacity:1!important;position:static!important;width:16px!important;height:16px!important;margin:2px 0 0!important;flex:none;clip:auto!important;pointer-events:auto!important}
#vx-modal input[type=date]{width:auto!important;display:inline-block!important}
#vx-modal .ctl label{display:inline-flex;gap:6px;align-items:center;margin:0}
</style>
<div class="bx">
  <header><h2>Export student activity logs</h2><button id="vx-x">Close</button></header>
  <div class="ctl">
    From <input type="date" id="vx-from"> to <input type="date" id="vx-to">
    <input type="text" id="vx-q" placeholder="Search courses (name or ID)">
    <label><input type="checkbox" id="vx-old"> Show older courses</label>
  </div>
  <div class="lst" id="vx-lst">Loading your courses…</div>
  <footer><span class="st" id="vx-st"></span><button id="vx-none">Clear</button><button class="pri" id="vx-go" disabled>Export CSV</button></footer>
</div>`;
  document.body.appendChild(modal);
  const $ = (id) => modal.querySelector("#" + id);
  $("vx-x").onclick = () => modal.remove();

  const today = new Date();
  const monthAgo = new Date(today);
  monthAgo.setDate(monthAgo.getDate() - 30);
  $("vx-from").value = isoDay(monthAgo);
  $("vx-to").value = isoDay(today);

  let courses = [];
  try {
    const me = await getJson("/v1/users/me");
    const memberships = await getAll("/public/v1/users/" + me.id
      + "/courses?expand=course&limit=200&fields=courseId,courseRoleId,course.name,course.courseId,course.created");
    courses = memberships
      .filter((m) => m.course && !/^student$/i.test(m.courseRoleId))
      .map((m) => ({
        id: m.courseId, code: m.course.courseId, name: m.course.name,
        created: m.course.created || "", role: m.courseRoleId,
      }))
      .sort((a, b) => b.created.localeCompare(a.created));
  } catch (err) {
    $("vx-lst").textContent = "Could not load courses: " + err.message + ". Make sure you are logged in.";
    return;
  }

  const here = (location.pathname.match(/courses\/(_\d+_1)/) || [])[1];
  const picked = new Set(here ? [here] : []);
  const sixMonthsAgo = new Date();
  sixMonthsAgo.setMonth(sixMonthsAgo.getMonth() - 6);

  const status = () => {
    $("vx-go").disabled = !picked.size;
    $("vx-st").textContent = picked.size + " course(s) selected · " + courses.length + " courses on your account";
  };
  const render = () => {
    const q = $("vx-q").value.trim().toLowerCase();
    const showOld = $("vx-old").checked;
    const shown = courses
      .filter((c) => (showOld || q || picked.has(c.id) || new Date(c.created) >= sixMonthsAgo)
        && (!q || (c.name + " " + c.code).toLowerCase().includes(q)))
      .sort((a, b) => picked.has(b.id) - picked.has(a.id));
    $("vx-lst").innerHTML = shown.length
      ? shown.map((c) => `<label class="row"><input type="checkbox" data-id="${html(c.id)}" ${picked.has(c.id) ? "checked" : ""}><span><b>${html(c.name)}</b><br><span class="meta">${html(c.code)} · ${html(c.role)} · created ${html(c.created.slice(0, 10))}</span></span></label>`).join("")
      : '<p class="meta">No courses match. Tick "Show older courses" to see everything.</p>';
    $("vx-lst").querySelectorAll("input[data-id]").forEach((box) => {
      box.onchange = () => {
        if (box.checked) picked.add(box.dataset.id); else picked.delete(box.dataset.id);
        status();
      };
    });
    status();
  };
  $("vx-q").oninput = render;
  $("vx-old").onchange = render;
  $("vx-none").onclick = () => { picked.clear(); render(); };
  render();

  $("vx-go").onclick = async () => {
    const from = $("vx-from").value;
    const to = $("vx-to").value;
    if (!from || !to || from > to) { alert("Please choose a valid date range."); return; }
    const [fy, fm, fd] = from.split("-").map(Number);
    const [ty, tm, td] = to.split("-").map(Number);
    const since = new Date(fy, fm - 1, fd, 0, 0, 0, 0).toISOString();
    const until = new Date(ty, tm - 1, td, 23, 59, 59, 999).toISOString();
    const sydney = new Intl.DateTimeFormat("en-AU", {
      timeZone: "Australia/Sydney", year: "numeric", month: "2-digit", day: "2-digit",
      hour: "2-digit", minute: "2-digit", second: "2-digit", hour12: false,
    });

    ["vx-go", "vx-none"].forEach((id) => { $(id).disabled = true; });
    const st = $("vx-st");
    const rows = [["Course ID", "Course Name", "Student Name", "Student ID", "Username",
      "Event Date (Sydney)", "Event", "Item Title", "Content Type", "Gradebook Category", "IP Address"]];
    const chosen = courses.filter((c) => picked.has(c.id));
    const noActivity = [];
    const notAvailable = [];
    const errors = [];
    let events = 0;
    let enrolled = 0;

    for (let ci = 0; ci < chosen.length; ci++) {
      const course = chosen[ci];
      let students = [];
      try {
        students = (await getAll("/public/v1/courses/" + course.id
          + "/users?role=Student&limit=200&expand=user"
          + "&fields=userId,courseRoleId,availability.available,user.name,user.studentId,user.userName,user.externalId"))
          .filter((m) => m.courseRoleId === "Student");
      } catch (err) {
        errors.push(course.code + ": " + err.message);
        continue;
      }
      let done = 0;
      const exportStudent = async (m) => {
        const u = m.user || {};
        const name = [u.name && u.name.given, u.name && u.name.family].filter(Boolean).join(" ");
        const sid = u.studentId || u.externalId || "";
        const available = !(m.availability && /^(no|disabled)$/i.test(m.availability.available || ""));
        if (available) {
          rows.push([course.code, course.name, name, sid, u.userName || "", "", "ENROLLED", "", "", "", ""]);
          enrolled++;
        } else {
          notAvailable.push(course.code + ": " + name);
        }
        try {
          const log = await getActivityLog(course.id, m.userId, since, until);
          if (!log.length) noActivity.push(course.code + ": " + name);
          log.forEach((e) => {
            rows.push([course.code, course.name, name, sid, u.userName || "",
              e.eventDate ? sydney.format(new Date(e.eventDate)) : "",
              e.event, e.itemTitle || e.itemTitleHistoric || "", e.contentHandler || "",
              typeof e.gradebookCategory === "string" ? e.gradebookCategory : "",
              e.ipAddress || ""]);
          });
          events += log.length;
        } catch (err) {
          errors.push(course.code + " / " + name + ": " + err.message);
        }
        done++;
        st.textContent = `Course ${ci + 1} of ${chosen.length} (${course.code}): ${done}/${students.length} students…`;
      };
      for (let k = 0; k < students.length; k += 4) {
        await Promise.all(students.slice(k, k + 4).map(exportStudent));
      }
    }

    const csv = "﻿" + rows.map((r) => r.map(csvCell).join(",")).join("\r\n");
    const a = document.createElement("a");
    a.href = URL.createObjectURL(new Blob([csv], { type: "text/csv" }));
    a.download = `vUWS_activity_${chosen.length === 1 ? chosen[0].code : chosen.length + "courses"}_${from}_to_${to}.csv`;
    document.body.appendChild(a);
    a.click();
    a.remove();

    st.textContent = `Done: ${events} events, ${enrolled} enrolled students from ${chosen.length} course(s).`
      + (noActivity.length ? ` ${noActivity.length} student(s) had no activity.` : "")
      + (notAvailable.length ? ` ${notAvailable.length} unavailable (not counted as enrolled).` : "")
      + (errors.length ? ` ${errors.length} error(s), see console.` : "");
    if (noActivity.length) console.log("[vUWS export] No activity in range:\n" + noActivity.join("\n"));
    if (notAvailable.length) console.log("[vUWS export] Unavailable memberships:\n" + notAvailable.join("\n"));
    if (errors.length) console.warn("[vUWS export] Errors:\n" + errors.join("\n"));
    ["vx-go", "vx-none"].forEach((id) => { $(id).disabled = false; });
  };
})();
