import { useEffect, useState } from 'react';
import { getResources, getTransactions, saveTransaction } from '../services/api';
import { Field, Message, Table, clean } from '../components/Common';

const skills = [
  'Java',
  'Spring Boot',
  'React.js',
  'Angular',
  'Python',
  'SQL',
  'JavaScript',
  '.NET',
  'DevOps',
  'Manual & Automation Testing',
];

const pmNames = [
  'Bharathi Selvaraj',
  'Rajasekaran R',
  'Arthy Ravi',
  'Srinivasan S',
  'Srivathsa S',
  'Praveen Santhanam',
  'Hemamalini',
];

const blank = {
  projectAssignStatus: 'PENDING',
};

const fields = [
  {
    name: 'assignDate',
    label: 'Assign Date',
    type: 'date',
    required: true,
  },
  {
    name: 'interviewDate',
    label: 'Interview Date',
    type: 'date',
    required: true,
  },
  {
    name: 'interviewStatus',
    label: 'Interview Status',
    required: true,
    options: [
      'SCHEDULED',
      'SELECT',
      'REJECT',
    ],
  },
  {
    name: 'interviewFeedback',
    label: 'Feedback',
    max: 1000,
  },
  {
    name: 'projectAllocationDate',
    label: 'Project Allocation Date',
    type: 'date',
  },
  {
    name: 'projectAssignStatus',
    label: 'Assign Status',
    required: true,
    options: [
      'ASSIGNED',
      'IN PROGRESS',
      'ON-HOLD',
    ],
  },
  {
    name: 'comments',
    label: 'Comments',
    max: 1000,
  },
];

const columns = [
  { name: 'empId', label: 'Emp ID' },
  { name: 'employeeName', label: 'Name' },
  { name: 'skill', label: 'Skill' },
  { name: 'assignPm', label: 'Assign PM' },
  ...fields,
];

export default function TransactionsPage() {
  const [rows, setRows] = useState([]);
  const [people, setPeople] = useState([]);
  const [form, setForm] = useState(blank);
  const [customSkill, setCustomSkill] = useState(false);
  const [msg, setMsg] = useState(null);

  const fail = (e) =>
    setMsg({
      type: 'error',
      text: e.message,
    });

  const load = () =>
    Promise.all([
      getTransactions(),
      getResources('AVAILABLE'),
    ])
      .then(([t, p]) => {
        setRows(t);
        setPeople(p);
      })
      .catch(fail);

  useEffect(() => {
    load();
  }, []);

  function pick(e) {
    const person = people.find(
      (p) => String(p.empId) === e.target.value
    );

    setForm((prev) => ({
      ...prev,
      empId: e.target.value,
      employeeName: person?.employeeName ?? '',
    }));
  }

  function handleSkillChange(e) {
    const value = e.target.value;

    if (value === 'OTHERS') {
      setCustomSkill(true);

      setForm((prev) => ({
        ...prev,
        skill: '',
      }));
    } else {
      setCustomSkill(false);

      setForm((prev) => ({
        ...prev,
        skill: value,
      }));
    }
  }

  function editTransaction(row) {
    setForm(row);
    setCustomSkill(
      Boolean(row.skill) && !skills.includes(row.skill)
    );
    setMsg(null);
  }

  function resetForm() {
    setForm(blank);
    setCustomSkill(false);
  }

  async function submit(e) {
    e.preventDefault();

    const data = clean(form);

    if (!data.empId) {
      return fail(new Error('Employee ID is required'));
    }

    if (!data.skill || !data.skill.trim()) {
      return fail(new Error('Skill cannot be blank'));
    }

    if (data.skill.length > 200) {
      return fail(
        new Error('Skill cannot exceed 200 characters')
      );
    }

    if (!data.assignPm) {
      return fail(new Error('Assign PM is required'));
    }

    if (!data.assignDate) {
      return fail(new Error('Assign Date is required'));
    }

    if (!data.interviewDate) {
      return fail(new Error('Interview Date is required'));
    }

    if (!data.interviewStatus) {
      return fail(new Error('Interview Status is required'));
    }

    if (!data.projectAssignStatus) {
      return fail(new Error('Assign Status is required'));
    }

    try {
      await saveTransaction(data);

      resetForm();

      setMsg({
        type: 'success',
        text: 'Transaction saved successfully',
      });

      load();
    } catch (err) {
      fail(err);
    }
  }

  return (
    <>
      <h2>
        {form.id ? 'Edit' : 'Add'} Transaction
      </h2>

      <Message msg={msg} />

      <form onSubmit={submit}>

        {/* Employee ID */}
        <label>
          Emp ID *
          <select
            value={form.empId ?? ''}
            onChange={pick}
            required
            disabled={!!form.id}
          >
            <option value="">Select</option>

            {form.id && (
              <option value={form.empId}>
                {form.empId}
              </option>
            )}

            {!form.id &&
              people.map((p) => (
                <option
                  key={p.empId}
                  value={p.empId}
                >
                  {p.empId}
                </option>
              ))}
          </select>
        </label>

        {/* Employee Name */}
        <label>
          Employee Name
          <input
            value={form.employeeName ?? ''}
            readOnly
          />
        </label>

        {/* Skill Dropdown */}
        <label>
          Skill *

          <select
            value={
              customSkill
                ? 'OTHERS'
                : form.skill ?? ''
            }
            onChange={handleSkillChange}
            required
          >
            <option value="">
              Select Skill
            </option>

            {skills.map((skill) => (
              <option
                key={skill}
                value={skill}
              >
                {skill}
              </option>
            ))}

            <option value="OTHERS">
              Others (Custom Skill)
            </option>
          </select>
        </label>

        {/* Custom Skill Input */}
        {customSkill && (
          <label>
            Enter Custom Skill *

            <input
              type="text"
              placeholder="Enter your skill"
              value={form.skill ?? ''}
              maxLength={200}
              required
              onChange={(e) =>
                setForm((prev) => ({
                  ...prev,
                  skill: e.target.value,
                }))
              }
            />
          </label>
        )}

        {/* Assign PM Dropdown */}
        <label>
          Assign PM *

          <select
            value={form.assignPm ?? ''}
            required
            onChange={(e) =>
              setForm((prev) => ({
                ...prev,
                assignPm: e.target.value,
              }))
            }
          >
            <option value="">
              Select PM
            </option>

            {pmNames.map((pm) => (
              <option
                key={pm}
                value={pm}
              >
                {pm}
              </option>
            ))}
          </select>
        </label>

        {/* Remaining Fields */}
        {fields.map((f) => (
          <Field
            key={f.name}
            field={f}
            form={form}
            setForm={setForm}
          />
        ))}

        {/* Save Button */}
        <button type="submit">
          Save
        </button>

        {/* Cancel Button */}
        {form.id && (
          <button
            type="button"
            onClick={resetForm}
          >
            Cancel
          </button>
        )}

      </form>

      <h2>All Transactions</h2>

      <Table
        columns={columns}
        rows={rows}
        action={(r) => (
          <button
            type="button"
            onClick={() => editTransaction(r)}
          >
            Edit
          </button>
        )}
      />
    </>
  );
}