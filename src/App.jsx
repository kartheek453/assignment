import { useState, useEffect, useRef } from "react";
import * as XLSX from "xlsx";
import "./App.css";

const SEED = [
  { id: 1, name: "Alice Chen",     email: "alice.chen@uni.edu",    age: 21 },
  { id: 2, name: "Marcus Webb",    email: "marcus.webb@uni.edu",   age: 23 },
  { id: 3, name: "Priya Sharma",   email: "priya.sharma@uni.edu",  age: 20 },
  { id: 4, name: "Jordan Blake",   email: "jordan.blake@uni.edu",  age: 22 },
  { id: 5, name: "Yuna Park",      email: "yuna.park@uni.edu",     age: 24 },
  { id: 6, name: "Leo Martinez",   email: "leo.martinez@uni.edu",  age: 19 },
  { id: 7, name: "Fatima Al-Amin", email: "fatima.alamin@uni.edu", age: 21 },
  { id: 8, name: "Oliver Grant",   email: "oliver.grant@uni.edu",  age: 25 },
];

let nextId = SEED.length + 1;
const uid = () => nextId++;
const emailRe = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

const validate = ({ name, email, age }) => {
  const e = {};
  if (!name.trim())                  e.name  = "Name is required.";
  if (!email.trim())                 e.email = "Email is required.";
  else if (!emailRe.test(email))     e.email = "Enter a valid email address.";
  if (!age && age !== 0)             e.age   = "Age is required.";
  else if (+age < 1 || +age > 120)   e.age   = "Age must be between 1–120.";
  return e;
};

const exportExcel = (rows) => {
  const data = rows.map(({ id, name, email, age }) => ({ ID: id, Name: name, Email: email, Age: age }));
  const ws   = XLSX.utils.json_to_sheet(data);
  const wb   = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Students");
  XLSX.writeFile(wb, "students.xlsx");
};

const RippleBtn = ({ className = "", onClick, children, disabled, loading, type = "button" }) => {
  const ref = useRef();
  const handleClick = (e) => {
    if (disabled || loading) return;
    const rect = ref.current.getBoundingClientRect();
    const span = document.createElement("span");
    span.className = "btn-ripple";
    span.style.left = `${e.clientX - rect.left - 5}px`;
    span.style.top  = `${e.clientY - rect.top  - 5}px`;
    ref.current.appendChild(span);
    setTimeout(() => span.remove(), 600);
    onClick && onClick(e);
  };
  return (
    <button ref={ref} type={type} className={`btn ${className}`} onClick={handleClick} disabled={disabled || loading}>
      {loading ? <span className="spinner" /> : children}
    </button>
  );
};

const ToastContainer = ({ toasts }) => (
  <div className="toast-wrap">
    {toasts.map(t => (
      <div key={t.id} className={`toast ${t.type}`}>
        <span>{t.type === "success" ? "✓" : t.type === "error" ? "✕" : "i"}</span>
        {t.msg}
      </div>
    ))}
  </div>
);

// ── StudentForm ───────────────────────────────────────────────────────────
const StudentForm = ({ initial, onSave, onClose, loading }) => {
  const [vals, setVals] = useState(initial || { name: "", email: "", age: "" });
  const [errs, setErrs] = useState({});

  const set = (k, v) => {
    setVals(p => ({ ...p, [k]: v }));
    setErrs(p => ({ ...p, [k]: "" }));
  };

  const submit = () => {
    const e = validate(vals);
    if (Object.keys(e).length) { setErrs(e); return; }
    onSave({ ...vals, age: +vals.age });
  };

  return (
    <div className="overlay">
      <div className="modal">
        <div className="modal-header">
          <div className="modal-title">
            {initial
              ? <><span className="accent">Edit</span> Student</>
              : <><span className="accent">Add</span> Student</>}
          </div>
          <button className="close-btn" onClick={onClose}>✕</button>
        </div>
        <div className="modal-body">
          {[
            { key: "name",  label: "Full Name",     type: "text",   placeholder: "e.g. Jane Doe" },
            { key: "email", label: "Email Address", type: "email",  placeholder: "email@example.com" },
            { key: "age",   label: "Age",           type: "number", placeholder: "e.g. 21" },
          ].map(({ key, label, type, placeholder }) => (
            <div className="form-group" key={key}>
              <label className="form-label">{label}</label>
              <input
                className={`form-input${errs[key] ? " error" : ""}`}
                type={type}
                placeholder={placeholder}
                value={vals[key]}
                onChange={e => set(key, e.target.value)}
                onKeyDown={e => e.key === "Enter" && submit()}
                min={type === "number" ? 1 : undefined}
                max={type === "number" ? 120 : undefined}
              />
              {errs[key] && <div className="form-error">{errs[key]}</div>}
            </div>
          ))}
        </div>
        <div className="modal-footer">
          <RippleBtn className="btn-secondary" onClick={onClose}>Cancel</RippleBtn>
          <RippleBtn className="btn-primary" onClick={submit} loading={loading}>
            {initial ? "Save Changes" : "Add Student"}
          </RippleBtn>
        </div>
      </div>
    </div>
  );
};

// ── ConfirmDialog ─────────────────────────────────────────────────────────
const ConfirmDialog = ({ student, onConfirm, onClose, loading }) => (
  <div className="overlay">
    <div className="modal">
      <div className="modal-header">
        <div className="modal-title"><span className="danger">Delete</span> Student</div>
        <button className="close-btn" onClick={onClose}>✕</button>
      </div>
      <div className="modal-body">
        <div className="confirm-icon">🗑️</div>
        <p className="confirm-msg">
          Are you sure you want to remove{" "}
          <span className="confirm-name">{student.name}</span>?
          This action cannot be undone.
        </p>
      </div>
      <div className="modal-footer">
        <RippleBtn className="btn-secondary" onClick={onClose}>Cancel</RippleBtn>
        <RippleBtn className="btn-danger" onClick={onConfirm} loading={loading}>Delete</RippleBtn>
      </div>
    </div>
  </div>
);

// ── Main App ──────────────────────────────────────────────────────────────
const PAGE_SIZE = 5;

export default function App() {
  const [students, setStudents] = useState(SEED);
  const [loading,  setLoading]  = useState(true);
  const [search,   setSearch]   = useState("");
  const [sort,     setSort]     = useState({ key: "name", dir: 1 });
  const [page,     setPage]     = useState(1);
  const [modal,    setModal]    = useState(null);
  const [saving,   setSaving]   = useState(false);
  const [toasts,   setToasts]   = useState([]);

  // Simulated initial load
  useEffect(() => { setTimeout(() => setLoading(false), 1100); }, []);

  const toast = (msg, type = "success") => {
    const id = Date.now();
    setToasts(p => [...p, { id, msg, type }]);
    setTimeout(() => setToasts(p => p.filter(t => t.id !== id)), 3000);
  };

  const simulate = (cb) => {
    setSaving(true);
    setTimeout(() => { cb(); setSaving(false); }, 700);
  };

  // Filtered + sorted
  const filtered = students
    .filter(s =>
      s.name.toLowerCase().includes(search.toLowerCase()) ||
      s.email.toLowerCase().includes(search.toLowerCase()) ||
      String(s.age).includes(search)
    )
    .sort((a, b) => {
      const av = typeof a[sort.key] === "string" ? a[sort.key].toLowerCase() : a[sort.key];
      const bv = typeof b[sort.key] === "string" ? b[sort.key].toLowerCase() : b[sort.key];
      return av < bv ? -sort.dir : av > bv ? sort.dir : 0;
    });

  const totalPages = Math.max(1, Math.ceil(filtered.length / PAGE_SIZE));
  const safePage   = Math.min(page, totalPages);
  const paged      = filtered.slice((safePage - 1) * PAGE_SIZE, safePage * PAGE_SIZE);

  const toggleSort = (key) =>
    setSort(p => ({ key, dir: p.key === key ? -p.dir : 1 }));

  const sortIcon = (key) => {
    if (sort.key !== key) return "↕";
    return sort.dir === 1 ? "↑" : "↓";
  };

  // CRUD handlers
  const handleAdd = (data) =>
    simulate(() => {
      setStudents(p => [...p, { ...data, id: uid() }]);
      setModal(null);
      toast("Student added successfully!");
    });

  const handleEdit = (data) =>
    simulate(() => {
      setStudents(p => p.map(s => s.id === modal.student.id ? { ...s, ...data } : s));
      setModal(null);
      toast("Student updated successfully!");
    });

  const handleDelete = () =>
    simulate(() => {
      const name = modal.student.name;
      setStudents(p => p.filter(s => s.id !== modal.student.id));
      setModal(null);
      toast(`${name} removed.`, "info");
    });

  // Skeleton rows
  const skeletonRows = Array(PAGE_SIZE).fill(0).map((_, i) => (
    <tr key={i} className="skeleton-row">
      {[140, 200, 50, 80].map((w, j) => (
        <td key={j}>
          <div className="loading-skeleton" style={{ width: w, maxWidth: "100%" }} />
        </td>
      ))}
      <td>
        <div style={{ display: "flex", gap: 8 }}>
          <div className="loading-skeleton" style={{ width: 32, height: 32, borderRadius: 8 }} />
          <div className="loading-skeleton" style={{ width: 32, height: 32, borderRadius: 8 }} />
        </div>
      </td>
    </tr>
  ));

  // Pagination numbers with ellipsis
  const pageNums = Array.from({ length: totalPages }, (_, i) => i + 1)
    .filter(n => n === 1 || n === totalPages || Math.abs(n - safePage) <= 1)
    .reduce((acc, n, idx, arr) => {
      if (idx > 0 && n - arr[idx - 1] > 1) acc.push("…");
      acc.push(n);
      return acc;
    }, []);

  return (
    <div className="app-root">
      {/* Header */}
      <div className="header">
        <div>
          <h1 className="header-title">Student<span className="accent">s</span> Table</h1>
        </div>
        <RippleBtn className="btn-primary" onClick={() => setModal({ type: "add" })}>
          <svg width="14" height="14" viewBox="0 0 14 14" fill="none">
            <path d="M7 1v12M1 7h12" stroke="currentColor" strokeWidth="2" strokeLinecap="round"/>
          </svg>
          Add Student
        </RippleBtn>
      </div>

      {/* Controls */}
      <div className="controls">
        <div className="search-wrap">
          <svg className="search-icon" width="15" height="15" viewBox="0 0 15 15" fill="none">
            <circle cx="6" cy="6" r="4.5" stroke="currentColor" strokeWidth="1.5"/>
            <path d="M10 10l3 3" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round"/>
          </svg>
          <input
            className="search-input"
            placeholder="Search by name, email or age…"
            value={search}
            onChange={e => { setSearch(e.target.value); setPage(1); }}
          />
        </div>
        <RippleBtn
          className="btn-secondary"
          onClick={() => {
            try { exportExcel(filtered); toast("Excel exported!", "success"); }
            catch { toast("Export failed", "error"); }
          }}
        >
          <svg width="14" height="14" viewBox="0 0 14 14" fill="none">
            <path d="M7 1v8M4 6l3 3 3-3M2 11h10" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round"/>
          </svg>
          Export Excel
        </RippleBtn>
      </div>

      {/* Stats */}
      <div className="stats">
        <div className="stat-chip">Total: <b>{students.length}</b></div>
        <div className="stat-chip">Filtered: <b>{filtered.length}</b></div>
        {filtered.length > 0 && (
          <div className="stat-chip">
            Avg Age: <b>{(filtered.reduce((a, s) => a + s.age, 0) / filtered.length).toFixed(1)}</b>
          </div>
        )}
      </div>

      {/* Table */}
      <div className="table-wrap">
        <div className="table-scroll">
          <table>
            <thead>
              <tr>
                {[
                  { key: "name",  label: "Name"  },
                  { key: "email", label: "Email" },
                  { key: "age",   label: "Age"   },
                ].map(({ key, label }) => (
                  <th
                    key={key}
                    className={sort.key === key ? "sorted" : ""}
                    onClick={() => toggleSort(key)}
                  >
                    {label} <span className="sort-icon">{sortIcon(key)}</span>
                  </th>
                ))}
                <th>Actions</th>
              </tr>
            </thead>
            <tbody>
              {loading
                ? skeletonRows
                : paged.length === 0
                ? (
                  <tr className="empty-row">
                    <td colSpan={4}>
                      <div className="empty-icon">🎓</div>
                      <div>{search ? "No students match your search." : "No students yet. Add one!"}</div>
                    </td>
                  </tr>
                )
                : paged.map((s, i) => (
                  <tr key={s.id} style={{ animationDelay: `${i * 0.04}s` }}>
                    <td className="td-name">{s.name}</td>
                    <td className="td-email">{s.email}</td>
                    <td><span className="age-badge">{s.age}</span></td>
                    <td>
                      <div className="actions-cell">
                        <button
                          className="icon-btn edit"
                          title="Edit student"
                          onClick={() => setModal({ type: "edit", student: s })}
                        >
                          <svg width="13" height="13" viewBox="0 0 13 13" fill="none">
                            <path d="M9 2l2 2-7 7H2v-2L9 2z" stroke="currentColor" strokeWidth="1.4" strokeLinejoin="round"/>
                          </svg>
                        </button>
                        <button
                          className="icon-btn delete"
                          title="Delete student"
                          onClick={() => setModal({ type: "delete", student: s })}
                        >
                          <svg width="13" height="13" viewBox="0 0 13 13" fill="none">
                            <path d="M2 3.5h9M5 3.5V2.5h3v1M4.5 3.5l.5 7h3l.5-7" stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" strokeLinejoin="round"/>
                          </svg>
                        </button>
                      </div>
                    </td>
                  </tr>
                ))
              }
            </tbody>
          </table>
        </div>

        {/* Pagination */}
        {!loading && filtered.length > 0 && (
          <div className="pagination">
            <div className="page-info">
              Showing {(safePage - 1) * PAGE_SIZE + 1}–{Math.min(safePage * PAGE_SIZE, filtered.length)} of {filtered.length} students
            </div>
            <div className="page-btns">
              <button className="page-btn" onClick={() => setPage(p => p - 1)} disabled={safePage === 1}>‹</button>
              {pageNums.map((n, i) =>
                n === "…"
                  ? <span key={`e${i}`} className="page-btn ellipsis">…</span>
                  : <button key={n} className={`page-btn${n === safePage ? " active" : ""}`} onClick={() => setPage(n)}>{n}</button>
              )}
              <button className="page-btn" onClick={() => setPage(p => p + 1)} disabled={safePage === totalPages}>›</button>
            </div>
          </div>
        )}
      </div>

      {/* Modals */}
      {modal?.type === "add" && (
        <StudentForm onSave={handleAdd} onClose={() => setModal(null)} loading={saving} />
      )}
      {modal?.type === "edit" && (
        <StudentForm
          initial={{ name: modal.student.name, email: modal.student.email, age: modal.student.age }}
          onSave={handleEdit}
          onClose={() => setModal(null)}
          loading={saving}
        />
      )}
      {modal?.type === "delete" && (
        <ConfirmDialog
          student={modal.student}
          onConfirm={handleDelete}
          onClose={() => setModal(null)}
          loading={saving}
        />
      )}

      <ToastContainer toasts={toasts} />
    </div>
  );
}
