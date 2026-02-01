import * as React from 'react';
import { useEffect, useState } from 'react';
import { SPHttpClient, ISPHttpClientOptions, SPHttpClientResponse } from '@microsoft/sp-http';
import { IAnnouncementBoardProps } from './IAnnouncementsProps';

interface IAnnouncement {
  Id: number;
  Title: string;
  Description: string;
  AnnouncementDate: string;
  ExpiryDate: string;
  IsImportant: boolean;
  Author: string;
}

const AnnouncementBoard: React.FC<IAnnouncementBoardProps> = (props) => {
  const [announcements, setAnnouncements] = useState<IAnnouncement[]>([]);
  const [loading, setLoading] = useState(false);
  const [showAddForm, setShowAddForm] = useState(false);
  const [listItemType, setListItemType] = useState('');

  const [title, setTitle] = useState('');
  const [description, setDescription] = useState('');
  const [announcementDate, setAnnouncementDate] = useState('');
  const [expiryDate, setExpiryDate] = useState('');
  const [isImportant, setIsImportant] = useState(false);

  const [editMode, setEditMode] = useState(false);
  const [editId, setEditId] = useState(0);

  const listTitle = 'Announcements';

  const getListMetadata = async (): Promise<string> => {
    try {
      const response = await props.spHttpClient.get(
        `${props.siteUrl}/_api/web/lists/getbytitle('${listTitle}')?$select=ListItemEntityTypeFullName`,
        SPHttpClient.configurations.v1,
        { headers: { 'Accept': 'application/json;odata=verbose' } }
      );
      const data = await response.json();
      const entityType = data.d.ListItemEntityTypeFullName;
      setListItemType(entityType);
      return entityType;
    } catch (error) {
      console.error('Error getting list metadata:', error);
      return 'SP.Data.AnnouncementsListItem';
    }
  };

  const fetchAnnouncements = async (): Promise<void> => {
    setLoading(true);
    try {
      const endpoint = `${props.siteUrl}/_api/web/lists/getbytitle('${listTitle}')/items?$select=Id,Title,Description,AnnouncementDate,ExpiryDate,IsImportant,Author&$orderby=IsImportant desc,AnnouncementDate desc`;
      const response: SPHttpClientResponse = await props.spHttpClient.get(
        endpoint,
        SPHttpClient.configurations.v1,
        { headers: { 'Accept': 'application/json;odata=verbose' } }
      );
      const data = await response.json();
      if (data.d && data.d.results) {
        const today = new Date();
        today.setHours(0, 0, 0, 0);
        const activeAnnouncements = data.d.results.filter((ann: IAnnouncement) => {
          if (!ann.ExpiryDate) return true;
          const expiry = new Date(ann.ExpiryDate);
          return expiry >= today;
        });
        setAnnouncements(activeAnnouncements);
      }
    } catch (error) {
      console.error('Error fetching announcements:', error);
    }
    setLoading(false);
  };

  useEffect(() => {
    const initialize = async (): Promise<void> => {
      await getListMetadata();
      await fetchAnnouncements();
    };
    initialize();
  }, []);

  /* ===== ADD ANNOUNCEMENT (Fixed) ===== */
  const addAnnouncement = async (): Promise<void> => {
    if (!title || !description || !announcementDate) {
      alert('Please fill required fields');
      return;
    }
    setLoading(true);
    try {
      let entityType = listItemType || await getListMetadata();
      const requestBody = {
        __metadata: { type: entityType },
        Title: title,
        Description: description,
        AnnouncementDate: announcementDate,
        IsImportant: isImportant,
        Author: props.currentUser,
        ExpiryDate: expiryDate || null
      };

      const options: ISPHttpClientOptions = {
        headers: {
          'Accept': 'application/json;odata=verbose',
          'Content-Type': 'application/json;odata=verbose'
        },
        body: JSON.stringify(requestBody)
      };

      const response = await props.spHttpClient.post(
        `${props.siteUrl}/_api/web/lists/getbytitle('${listTitle}')/items`,
        SPHttpClient.configurations.v1,
        options
      );

      if (response.ok) {
        alert('Added successfully!');
        clearForm();
        setShowAddForm(false);
        await fetchAnnouncements();
      }
    } catch (e) {
      console.error(e);
    }
    setLoading(false);
  };

  /* ===== UPDATE ANNOUNCEMENT (Fixed) ===== */
  const updateAnnouncement = async (): Promise<void> => {
    setLoading(true);
    try {
      let entityType = listItemType || await getListMetadata();
      const options: ISPHttpClientOptions = {
        headers: {
          'Accept': 'application/json;odata=verbose',
          'Content-Type': 'application/json;odata=verbose',
          'IF-MATCH': '*',
          'X-HTTP-Method': 'MERGE'
        },
        body: JSON.stringify({
          __metadata: { type: entityType },
          Title: title,
          Description: description,
          AnnouncementDate: announcementDate,
          IsImportant: isImportant,
          ExpiryDate: expiryDate || null
        })
      };

      const response = await props.spHttpClient.post(
        `${props.siteUrl}/_api/web/lists/getbytitle('${listTitle}')/items(${editId})`,
        SPHttpClient.configurations.v1,
        options
      );

      if (response.ok) {
        alert('Updated successfully!');
        clearForm();
        setShowAddForm(false);
        await fetchAnnouncements();
      }
    } catch (e) {
      console.error(e);
    }
    setLoading(false);
  };

  /* ===== DELETE ANNOUNCEMENT (Fixed) ===== */
  const deleteAnnouncement = async (id: number, announcementTitle: string): Promise<void> => {
    if (!confirm(`Delete "${announcementTitle}"?`)) return;
    try {
      const options: ISPHttpClientOptions = {
        headers: {
          'Accept': 'application/json;odata=verbose',
          'IF-MATCH': '*',
          'X-HTTP-Method': 'DELETE'
        }
      };
      const response = await props.spHttpClient.post(
        `${props.siteUrl}/_api/web/lists/getbytitle('${listTitle}')/items(${id})`,
        SPHttpClient.configurations.v1,
        options
      );
      if (response.ok) await fetchAnnouncements();
    } catch (error) {
      console.error(error);
    }
  };

  const startEdit = (announcement: IAnnouncement): void => {
    setEditMode(true);
    setEditId(announcement.Id);
    setTitle(announcement.Title);
    setDescription(announcement.Description);
    setAnnouncementDate(announcement.AnnouncementDate.split('T')[0]);
    setExpiryDate(announcement.ExpiryDate ? announcement.ExpiryDate.split('T')[0] : '');
    setIsImportant(announcement.IsImportant);
    setShowAddForm(true);
  };

  const clearForm = (): void => {
    setTitle('');
    setDescription('');
    setAnnouncementDate('');
    setExpiryDate('');
    setIsImportant(false);
    setEditMode(false);
  };

  const formatDate = (dateString: string): string => {
    if (!dateString) return '';
    return new Date(dateString).toLocaleDateString();
  };

  return (
    <div style={{ padding: '24px', fontFamily: 'Segoe UI', maxWidth: '1200px' }}>
      <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: '24px' }}>
        <h2>📢 Announcements Board</h2>
        <button onClick={() => { if (showAddForm) clearForm(); setShowAddForm(!showAddForm); }}>
          {showAddForm ? 'Cancel' : '+ New Announcement'}
        </button>
      </div>

      {showAddForm && (
        <div style={{ padding: '20px', backgroundColor: '#f3f2f1', marginBottom: '24px' }}>
          <h3>{editMode ? 'Edit' : 'New'} Announcement</h3>
          <input type="text" value={title} onChange={(e) => setTitle(e.target.value)} placeholder="Title" style={{ width: '100%', marginBottom: '10px' }} />
          <textarea value={description} onChange={(e) => setDescription(e.target.value)} placeholder="Description" rows={4} style={{ width: '100%', marginBottom: '10px' }} />
          <input type="date" value={announcementDate} onChange={(e) => setAnnouncementDate(e.target.value)} style={{ marginRight: '10px' }} />
          <input type="date" value={expiryDate} onChange={(e) => setExpiryDate(e.target.value)} />
          <label style={{ display: 'block', margin: '10px 0' }}>
            <input type="checkbox" checked={isImportant} onChange={(e) => setIsImportant(e.target.checked)} /> Important
          </label>
          <button onClick={editMode ? updateAnnouncement : addAnnouncement} disabled={loading}>
            {loading ? 'Saving...' : 'Publish'}
          </button>
        </div>
      )}

      <div>
        {announcements.map((ann) => (
          <div key={ann.Id} style={{ border: '1px solid #ccc', padding: '15px', marginBottom: '10px', backgroundColor: ann.IsImportant ? '#fff4f4' : '#fff' }}>
            <div style={{ float: 'right' }}>
              <button onClick={() => startEdit(ann)}>Edit</button>
              <button onClick={() => deleteAnnouncement(ann.Id, ann.Title)}>Delete</button>
            </div>
            <h4>{ann.Title}</h4>
            <p><small>{formatDate(ann.AnnouncementDate)} | {ann.Author}</small></p>
            <p>{ann.Description}</p>
          </div>
        ))}
      </div>
    </div>
  );
};

export default AnnouncementBoard;