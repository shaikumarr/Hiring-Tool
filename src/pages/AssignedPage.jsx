import { useEffect, useState } from 'react';
import { getResources, releaseResource } from '../services/api';
import { Message, Table } from '../components/Common';
import { fields } from './ResourcesPage';
import { addAging, withAging } from '../utils/aging';

export default function AssignedPage() {
  const [rows, setRows] = useState([]);
  const [msg, setMsg] = useState(null);
  const fail = (e) => setMsg({ type: 'error', text: e.message });
  const load = () => getResources('ASSIGNED').then(setRows).catch(fail);
  useEffect(() => { load(); }, []);

  async function release(id) {
    try {
      await releaseResource(id);
      setMsg({ type: 'success', text: `${id} released` });
      load();
    } catch (err) { fail(err); }
  }

  return (
    <>
      <h2>Assigned Resources</h2>
      <Message msg={msg} />
      <Table columns={withAging(fields)} rows={rows.map(addAging)}
        action={(r) => <button onClick={() => release(r.empId)}>Release</button>} />
    </>
  );
}