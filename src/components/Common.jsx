export function Message({ msg }) {
  return msg ? <p className={msg.type}>{msg.text}</p> : null;
}

export function Field({ field, form, setForm }) {
  const { name, label, type = 'text', options, required, max } = field;
  const props = {
    value: form[name] ?? '',
    required,
    onChange: (e) => setForm({ ...form, [name]: e.target.value }),
  };
  return (
    <label>{label}{required && ' *'}
      {options ? (
        <select {...props}>
          <option value="">Select</option>
          {options.map((o) => <option key={o} value={o}>{o}</option>)}
        </select>
      ) : <input type={type} maxLength={max} {...props} />}
    </label>
  );
}

export function Table({ columns, rows, action }) {
  return (
    <div className="scroll">
      <table>
        <thead>
          <tr>
            {columns.map((c) => <th key={c.name}>{c.label}</th>)}
            {action && <th>Action</th>}
          </tr>
        </thead>
        <tbody>
          {rows.map((r) => (
            <tr key={r.id ?? r.empId}>
              {columns.map((c) => <td key={c.name}>{r[c.name]}</td>)}
              {action && <td>{action(r)}</td>}
            </tr>
          ))}
        </tbody>
      </table>
      {rows.length === 0 && <p>No records.</p>}
    </div>
  );
}

export const clean = (form) =>
  Object.fromEntries(Object.entries(form).map(([k, v]) =>
    [k, typeof v === 'string' ? v.trim() || null : v]));