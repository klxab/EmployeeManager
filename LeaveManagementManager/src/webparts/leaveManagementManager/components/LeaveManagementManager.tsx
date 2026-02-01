import * as React from 'react';
import { useEffect, useState } from 'react';
import { SPHttpClient, ISPHttpClientOptions, SPHttpClientResponse } from '@microsoft/sp-http';
import { ILeaveManagementProps } from './ILeaveManagementManagerProps';

interface ILeaveItem {
  Id: number;
  Employee: string;
  StartDate: string;
  EndDate: string;
  LeaveType: string;
  Status: string;
}

const LeaveManagement: React.FC<ILeaveManagementProps> = (props) => {
  const [items, setItems] = useState<ILeaveItem[]>([]);
  const [startDate, setStartDate] = useState('');
  const [endDate, setEndDate] = useState('');
  const [leaveType, setLeaveType] = useState('Annual');
  const [loading, setLoading] = useState(false);
  const [listItemType, setListItemType] = useState('');
  const [metadataLoading, setMetadataLoading] = useState(true);

  const listTitle = 'LeaveRequests';

  // ===== GET LIST METADATA =====
  const getListMetadata = async (): Promise<string> => {
    try {
      const response = await props.spHttpClient.get(
        `${props.siteUrl}/_api/web/lists/getbytitle('${listTitle}')?$select=ListItemEntityTypeFullName`,
        SPHttpClient.configurations.v1,
        { headers: { 'Accept': 'application/json;odata=nometadata' } }
      );

      const data = await response.json();
      const entityType = data.ListItemEntityTypeFullName || 'SP.Data.LeaveRequestsListItem';
      setListItemType(entityType);
      setMetadataLoading(false);
      return entityType;
    } catch (error) {
      console.error('Error getting list metadata:', error);
      const fallback = 'SP.Data.LeaveRequestsListItem';
      setListItemType(fallback);
      setMetadataLoading(false);
      return fallback;
    }
  };

  // ===== FETCH ITEMS =====
  const fetchRequests = async (): Promise<void> => {
    try {
      const endpoint = `${props.siteUrl}/_api/web/lists/getbytitle('${listTitle}')/items?$select=Id,Employee,StartDate,EndDate,LeaveType,Status&$orderby=Id desc`;
      const response: SPHttpClientResponse = await props.spHttpClient.get(
        endpoint,
        SPHttpClient.configurations.v1,
        { headers: { 'Accept': 'application/json;odata=nometadata' } }
      );
      const data = await response.json();
      setItems(data.value || []);
    } catch (error) {
      console.error('Error fetching requests:', error);
    }
  };

  // ===== INITIALIZE =====
  useEffect(() => {
    const initialize = async () => {
      setLoading(true);
      await getListMetadata();
      await fetchRequests();
      setLoading(false);
    };
    initialize();
  }, []);

  // ===== SUBMIT REQUEST =====
  const submitRequest = async (): Promise<void> => {
    if (!startDate || !endDate) {
      alert('Please fill all fields');
      return;
    }
    if (new Date(endDate) < new Date(startDate)) {
      alert('End date must be after start date');
      return;
    }
    if (!listItemType) {
      alert('List metadata not loaded yet, please wait.');
      return;
    }

    setLoading(true);
    try {
      // 1️⃣ Get fresh form digest
      const digestResponse = await props.spHttpClient.post(
        `${props.siteUrl}/_api/contextinfo`,
        SPHttpClient.configurations.v1,
        { headers: { 'Accept': 'application/json;odata=nometadata' } }
      );
      const digestData = await digestResponse.json();
      const formDigest = digestData.FormDigestValue;

      // 2️⃣ Build request body (include Title, even if not required)
      const requestBody = {
        __metadata: { type: listItemType },
        Title: `Leave for ${props.user}`,
        Employee: props.user,
        StartDate: new Date(startDate).toISOString(),
        EndDate: new Date(endDate).toISOString(),
        LeaveType: leaveType,
        Status: 'Pending'
      };

      // 3️⃣ POST to SharePoint
      const options: ISPHttpClientOptions = {
        headers: {
          'Accept': 'application/json;odata=nometadata',
          'Content-Type': 'application/json;odata=nometadata',
          'X-RequestDigest': formDigest
        },
        body: JSON.stringify(requestBody)
      };

      const endpoint = `${props.siteUrl}/_api/web/lists/getbytitle('${listTitle}')/items`;
      const response = await props.spHttpClient.post(endpoint, SPHttpClient.configurations.v1, options);

      if (response.ok || response.status === 201) {
        alert('Leave request submitted successfully!');
        setStartDate('');
        setEndDate('');
        setLeaveType('Annual');
        await fetchRequests();
      } else {
        const text = await response.text();
        console.error('Submit failed:', text);
        alert(`Submit failed. Check console. Status: ${response.status}`);
      }
    } catch (e: any) {
      console.error('Submit exception:', e);
      alert('Submit failed. Error: ' + (e.message || 'Unknown error'));
    }
    setLoading(false);
  };

  const formatDate = (date: string) => date ? date.split('T')[0] : '';

  return (
    <div style={{ padding: '24px', fontFamily: 'Segoe UI, sans-serif', maxWidth: '1200px' }}>
      <h2 style={{ color: '#0078d4' }}>New Leave Request</h2>

      <div style={{ marginBottom: '16px', padding: '10px', backgroundColor: '#f3f2f1', borderRadius: '4px' }}>
        <strong>Employee:</strong> {props.user}<br />
        <small style={{ color: '#605e5c' }}>
          List Type: {metadataLoading ? 'Loading...' : listItemType}
        </small>
      </div>

      <div>
        <label>From Date *</label>
        <input type="date" value={startDate} onChange={(e) => setStartDate(e.target.value)} />
      </div>

      <div>
        <label>To Date *</label>
        <input type="date" value={endDate} onChange={(e) => setEndDate(e.target.value)} />
      </div>

      <div>
        <label>Leave Type *</label>
        <select value={leaveType} onChange={(e) => setLeaveType(e.target.value)}>
          <option value="Annual">Annual</option>
          <option value="Sick">Sick</option>
          <option value="Unpaid">Unpaid</option>
        </select>
      </div>

      <button
        onClick={submitRequest}
        disabled={loading || metadataLoading || !listItemType}
        style={{
          marginTop: '12px',
          padding: '8px 16px',
          backgroundColor: '#0078d4',
          color: 'white',
          border: 'none',
          cursor: 'pointer'
        }}
      >
        {loading ? 'Submitting...' : 'Submit Request'}
      </button>

      <hr />

      <h2>All Leave Requests ({items.length})</h2>
      {items.length === 0 ? <p>No leave requests found.</p> : items.map((item) => (
        <div key={item.Id} style={{ border: '1px solid #edebe9', padding: '16px', marginBottom: '12px' }}>
          <strong>{item.Employee}</strong> (ID: {item.Id})<br />
          📅 {formatDate(item.StartDate)} → {formatDate(item.EndDate)}<br />
          🏷️ Type: {item.LeaveType}<br />
          Status: {item.Status}
        </div>
      ))}
    </div>
  );
};

export default LeaveManagement;
