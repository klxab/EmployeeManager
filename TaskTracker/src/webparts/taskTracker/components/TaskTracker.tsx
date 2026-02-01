import * as React from 'react';
import { useState, useEffect } from 'react';
import { SPHttpClient, ISPHttpClientOptions } from '@microsoft/sp-http';
import { ITaskTrackerProps } from './ITaskTrackerProps';

const TaskTracker: React.FC<ITaskTrackerProps> = (props) => {
  const [tasks, setTasks] = useState([]);
  const [input, setInput] = useState('');

  const getTasks = async () => {
    const res = await props.spHttpClient.get(`${props.siteUrl}/_api/web/lists/getbytitle('Tasks')/items?$select=Id,Title,AssignedTo,Status`, SPHttpClient.configurations.v1);
    const data = await res.json();
    setTasks(data.value || []);
  };

  const addTask = async () => {
    if (!input) return;
    const opt: ISPHttpClientOptions = {
      headers: { 'Accept': 'application/json;odata=nometadata', 'Content-type': 'application/json;odata=nometadata' },
      body: JSON.stringify({ Title: input, AssignedTo: props.user, Status: 'Pending' })
    };
    await props.spHttpClient.post(`${props.siteUrl}/_api/web/lists/getbytitle('Tasks')/items`, SPHttpClient.configurations.v1, opt);
    setInput('');
    getTasks();
  };

  const completeTask = async (id: number) => {
    const opt: ISPHttpClientOptions = {
      headers: { 'Accept': 'application/json;odata=nometadata', 'Content-type': 'application/json;odata=nometadata', 'IF-MATCH': '*', 'X-HTTP-Method': 'MERGE' },
      body: JSON.stringify({ Status: 'Completed' })
    };
    await props.spHttpClient.post(`${props.siteUrl}/_api/web/lists/getbytitle('Tasks')/items(${id})`, SPHttpClient.configurations.v1, opt);
    getTasks();
  };

  useEffect(() => { getTasks(); }, []);

  return (
    <div style={{ padding: '15px', border: '1px solid #ddd', fontFamily: 'sans-serif' }}>
      <h3>Task Tracker</h3>
      <input value={input} onChange={e => setInput(e.target.value)} placeholder="Task name..." />
      <button onClick={addTask}>Add Task</button>
      <hr />
      {tasks.map((t: any) => (
        <div key={t.Id} style={{ marginTop: '10px', display: 'flex', justifyContent: 'space-between', borderBottom: '1px solid #eee', paddingBottom: '5px' }}>
          <span>{t.Title} - <b>{t.Status}</b></span>
          {t.Status !== 'Completed' && <button onClick={() => completeTask(t.Id)}>Mark Done</button>}
        </div>
      ))}
    </div>
  );
};
export default TaskTracker;