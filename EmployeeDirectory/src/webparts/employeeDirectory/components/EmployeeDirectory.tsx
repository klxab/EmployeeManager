import * as React from 'react';
import { useEffect, useState } from 'react';
import { SPHttpClient, ISPHttpClientOptions, SPHttpClientResponse } from '@microsoft/sp-http';
import { IEmployeeDirectoryProps } from './IEmployeeDirectoryProps';

interface IEmployee {
  Id: number;
  FullName: string;
  Email: string;
  Phone: string;
  Department: string;
  JobTitle: string;
  Location: string;
  Photo: { Url: string };
}

const EmployeeDirectory: React.FC<IEmployeeDirectoryProps> = (props) => {
  const [employees, setEmployees] = useState<IEmployee[]>([]);
  const [filteredEmployees, setFilteredEmployees] = useState<IEmployee[]>([]);
  const [searchQuery, setSearchQuery] = useState('');
  const [selectedDept, setSelectedDept] = useState('All');
  const [selectedLocation, setSelectedLocation] = useState('All');
  const [loading, setLoading] = useState(false);
  const [showAddForm, setShowAddForm] = useState(false);
  const [listItemType, setListItemType] = useState('');

  // Form fields
  const [fullName, setFullName] = useState('');
  const [email, setEmail] = useState('');
  const [phone, setPhone] = useState('');
  const [department, setDepartment] = useState('IT');
  const [jobTitle, setJobTitle] = useState('');
  const [location, setLocation] = useState('Main Office');
  const [photoUrl, setPhotoUrl] = useState('');

  const listTitle = 'Employees';

  /* ===== GET LIST METADATA ===== */
  const getListMetadata = async (): Promise<string> => {
    try {
      const response = await props.spHttpClient.get(
        `${props.siteUrl}/_api/web/lists/getbytitle('${listTitle}')?$select=ListItemEntityTypeFullName`,
        SPHttpClient.configurations.v1,
        {
          headers: {
            'Accept': 'application/json;odata=verbose'
          }
        }
      );
      const data = await response.json();
      const entityType = data.d.ListItemEntityTypeFullName;
      setListItemType(entityType);
      return entityType;
    } catch (error) {
      console.error('Error getting list metadata:', error);
      return 'SP.Data.EmployeesListItem';
    }
  };

  /* ===== FETCH EMPLOYEES ===== */
  const fetchEmployees = async (): Promise<void> => {
    setLoading(true);
    try {
      const endpoint = `${props.siteUrl}/_api/web/lists/getbytitle('${listTitle}')/items?$select=Id,FullName,Email,Phone,Department,JobTitle,Location,Photo&$orderby=FullName asc`;
      
      const response: SPHttpClientResponse = await props.spHttpClient.get(
        endpoint,
        SPHttpClient.configurations.v1,
        {
          headers: {
            'Accept': 'application/json;odata=verbose'
          }
        }
      );
      
      const data = await response.json();
      
      if (data.d && data.d.results) {
        setEmployees(data.d.results);
        setFilteredEmployees(data.d.results);
      }
    } catch (error) {
      console.error('Error fetching employees:', error);
      alert('Failed to load employees');
    }
    setLoading(false);
  };

  useEffect(() => {
    const initialize = async (): Promise<void> => {
      await getListMetadata();
      await fetchEmployees();
    };
    initialize();
  }, []);

  /* ===== FILTER EMPLOYEES ===== */
  useEffect(() => {
    let filtered = employees;

    // Filter by search query
    if (searchQuery) {
      filtered = filtered.filter(emp => 
        emp.FullName.toLowerCase().includes(searchQuery.toLowerCase()) ||
        emp.Email.toLowerCase().includes(searchQuery.toLowerCase()) ||
        emp.JobTitle.toLowerCase().includes(searchQuery.toLowerCase())
      );
    }

    // Filter by department
    if (selectedDept !== 'All') {
      filtered = filtered.filter(emp => emp.Department === selectedDept);
    }

    // Filter by location
    if (selectedLocation !== 'All') {
      filtered = filtered.filter(emp => emp.Location === selectedLocation);
    }

    setFilteredEmployees(filtered);
  }, [searchQuery, selectedDept, selectedLocation, employees]);

  /* ===== ADD EMPLOYEE ===== */
  const addEmployee = async (): Promise<void> => {
    if (!fullName || !email || !jobTitle) {
      alert('Please fill required fields (Name, Email, Job Title)');
      return;
    }

    setLoading(true);

    try {
      let entityType = listItemType;
      if (!entityType) {
        entityType = await getListMetadata();
      }

      const digestResponse = await props.spHttpClient.post(
        `${props.siteUrl}/_api/contextinfo`,
        SPHttpClient.configurations.v1,
        {
          headers: {
            'Accept': 'application/json;odata=nometadata'
          }
        }
      );
      const digestData = await digestResponse.json();
      const formDigest = digestData.FormDigestValue;

      console.log('Form Digest:', formDigest);

      const requestBody: any = {
        __metadata: { 
          type: entityType
        },
        FullName: fullName,
        Email: email,
        Phone: phone,
        Department: department,
        JobTitle: jobTitle,
        Location: location
      };

      // Add photo URL if provided
      if (photoUrl) {
        requestBody.Photo = {
          __metadata: { type: 'SP.FieldUrlValue' },
          Url: photoUrl,
          Description: fullName
        };
      }

      const options: ISPHttpClientOptions = {
        headers: {
          'Accept': 'application/json;odata=verbose',
          'Content-Type': 'application/json;odata=verbose',
          'X-RequestDigest': formDigest
        },
        body: JSON.stringify(requestBody)
      };

      const endpoint = `${props.siteUrl}/_api/web/lists/getbytitle('${listTitle}')/items`;
      const response: SPHttpClientResponse = await props.spHttpClient.post(
        endpoint,
        SPHttpClient.configurations.v1,
        options
      );

      if (response.ok || response.status === 201) {
        alert('Employee added successfully!');
        setFullName('');
        setEmail('');
        setPhone('');
        setDepartment('IT');
        setJobTitle('');
        setLocation('Main Office');
        setPhotoUrl('');
        setShowAddForm(false);
        await fetchEmployees();
      } else {
        const errorText = await response.text();
        console.error('Error response:', errorText);
        alert('Failed to add employee. Check console.');
      }
    } catch (e: any) {
      console.error('Add employee error:', e);
      alert('Error: ' + (e.message || 'Unknown error'));
    }

    setLoading(false);
  };

  /* ===== DELETE EMPLOYEE ===== */
  const deleteEmployee = async (id: number, name: string): Promise<void> => {
    if (!confirm(`Are you sure you want to delete ${name}?`)) {
      return;
    }

    try {
      let entityType = listItemType;
      if (!entityType) {
        entityType = await getListMetadata();
      }

      const digestResponse = await props.spHttpClient.post(
        `${props.siteUrl}/_api/contextinfo`,
        SPHttpClient.configurations.v1,
        {
          headers: {
            'Accept': 'application/json;odata=nometadata'
          }
        }
      );
      const digestData = await digestResponse.json();
      const formDigest = digestData.FormDigestValue;

      const options: ISPHttpClientOptions = {
        headers: {
          'Accept': 'application/json;odata=verbose',
          'IF-MATCH': '*',
          'X-HTTP-Method': 'DELETE',
          'X-RequestDigest': formDigest
        }
      };

      const endpoint = `${props.siteUrl}/_api/web/lists/getbytitle('${listTitle}')/items(${id})`;
      const response: SPHttpClientResponse = await props.spHttpClient.post(
        endpoint,
        SPHttpClient.configurations.v1,
        options
      );

      if (response.ok || response.status === 204) {
        alert('Employee deleted successfully!');
        await fetchEmployees();
      } else {
        alert('Failed to delete employee');
      }
    } catch (error: any) {
      console.error('Delete error:', error);
      alert('Error: ' + (error.message || 'Unknown error'));
    }
  };

  /* ===== FORMAT DATE ===== */
  const formatDate = (dateString: string): string => {
    if (!dateString) return '';
    return dateString.split('T')[0];
  };

  /* ===== UI ===== */
  return (
    <div style={{ padding: '24px', fontFamily: 'Segoe UI, sans-serif', maxWidth: '1400px' }}>
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '24px' }}>
        <h2 style={{ color: '#0078d4', margin: 0 }}>👥 Employee Directory</h2>
        <button 
          onClick={() => setShowAddForm(!showAddForm)}
          style={{
            backgroundColor: '#0078d4',
            color: 'white',
            padding: '10px 20px',
            border: 'none',
            cursor: 'pointer',
            fontSize: '14px',
            fontWeight: 600,
            borderRadius: '4px'
          }}
        >
          {showAddForm ? '✖ Cancel' : '+ Add Employee'}
        </button>
      </div>

      {/* ADD EMPLOYEE FORM */}
      {showAddForm && (
        <div style={{ 
          backgroundColor: '#f3f2f1', 
          padding: '20px', 
          borderRadius: '8px', 
          marginBottom: '24px',
          border: '2px solid #0078d4'
        }}>
          <h3 style={{ marginTop: 0, color: '#323130' }}>Add New Employee</h3>
          
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
            <div>
              <label style={{ fontWeight: 600, display: 'block', marginBottom: '4px' }}>Full Name *</label>
              <input 
                type="text" 
                value={fullName}
                onChange={(e) => setFullName(e.target.value)}
                style={{ width: '100%', padding: '8px', fontSize: '14px', border: '1px solid #8a8886' }}
              />
            </div>

            <div>
              <label style={{ fontWeight: 600, display: 'block', marginBottom: '4px' }}>Email *</label>
              <input 
                type="email" 
                value={email}
                onChange={(e) => setEmail(e.target.value)}
                style={{ width: '100%', padding: '8px', fontSize: '14px', border: '1px solid #8a8886' }}
              />
            </div>

            <div>
              <label style={{ fontWeight: 600, display: 'block', marginBottom: '4px' }}>Phone</label>
              <input 
                type="text" 
                value={phone}
                onChange={(e) => setPhone(e.target.value)}
                style={{ width: '100%', padding: '8px', fontSize: '14px', border: '1px solid #8a8886' }}
              />
            </div>

            <div>
              <label style={{ fontWeight: 600, display: 'block', marginBottom: '4px' }}>Job Title *</label>
              <input 
                type="text" 
                value={jobTitle}
                onChange={(e) => setJobTitle(e.target.value)}
                style={{ width: '100%', padding: '8px', fontSize: '14px', border: '1px solid #8a8886' }}
              />
            </div>

            <div>
              <label style={{ fontWeight: 600, display: 'block', marginBottom: '4px' }}>Department</label>
              <select 
                value={department}
                onChange={(e) => setDepartment(e.target.value)}
                style={{ width: '100%', padding: '8px', fontSize: '14px', border: '1px solid #8a8886' }}
              >
                <option value="IT">IT</option>
                <option value="HR">HR</option>
                <option value="Finance">Finance</option>
                <option value="Marketing">Marketing</option>
                <option value="Sales">Sales</option>
                <option value="Operations">Operations</option>
              </select>
            </div>

            <div>
              <label style={{ fontWeight: 600, display: 'block', marginBottom: '4px' }}>Location</label>
              <select 
                value={location}
                onChange={(e) => setLocation(e.target.value)}
                style={{ width: '100%', padding: '8px', fontSize: '14px', border: '1px solid #8a8886' }}
              >
                <option value="Main Office">Main Office</option>
                <option value="Branch A">Branch A</option>
                <option value="Branch B">Branch B</option>
                <option value="Remote">Remote</option>
              </select>
            </div>

            <div style={{ gridColumn: '1 / -1' }}>
              <label style={{ fontWeight: 600, display: 'block', marginBottom: '4px' }}>Photo URL (optional)</label>
              <input 
                type="text" 
                value={photoUrl}
                onChange={(e) => setPhotoUrl(e.target.value)}
                placeholder="https://example.com/photo.jpg"
                style={{ width: '100%', padding: '8px', fontSize: '14px', border: '1px solid #8a8886' }}
              />
            </div>
          </div>

          <button 
            onClick={addEmployee}
            disabled={loading}
            style={{
              backgroundColor: loading ? '#a19f9d' : '#107c10',
              color: 'white',
              padding: '10px 24px',
              border: 'none',
              cursor: loading ? 'not-allowed' : 'pointer',
              fontSize: '14px',
              fontWeight: 600,
              borderRadius: '4px',
              marginTop: '16px'
            }}
          >
            {loading ? 'Adding...' : '✓ Add Employee'}
          </button>
        </div>
      )}

      {/* FILTERS */}
      <div style={{ 
        backgroundColor: '#faf9f8', 
        padding: '16px', 
        borderRadius: '8px', 
        marginBottom: '24px',
        display: 'flex',
        gap: '16px',
        flexWrap: 'wrap',
        alignItems: 'center'
      }}>
        <div style={{ flex: '1 1 300px' }}>
          <input 
            type="text"
            placeholder="🔍 Search by name, email, or job title..."
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
            style={{ 
              width: '100%', 
              padding: '10px', 
              fontSize: '14px', 
              border: '1px solid #8a8886',
              borderRadius: '4px'
            }}
          />
        </div>

        <div>
          <select 
            value={selectedDept}
            onChange={(e) => setSelectedDept(e.target.value)}
            style={{ padding: '10px', fontSize: '14px', border: '1px solid #8a8886', borderRadius: '4px' }}
          >
            <option value="All">All Departments</option>
            <option value="IT">IT</option>
            <option value="HR">HR</option>
            <option value="Finance">Finance</option>
            <option value="Marketing">Marketing</option>
            <option value="Sales">Sales</option>
            <option value="Operations">Operations</option>
          </select>
        </div>

        <div>
          <select 
            value={selectedLocation}
            onChange={(e) => setSelectedLocation(e.target.value)}
            style={{ padding: '10px', fontSize: '14px', border: '1px solid #8a8886', borderRadius: '4px' }}
          >
            <option value="All">All Locations</option>
            <option value="Main Office">Main Office</option>
            <option value="Branch A">Branch A</option>
            <option value="Branch B">Branch B</option>
            <option value="Remote">Remote</option>
          </select>
        </div>
      </div>

      {/* EMPLOYEE CARDS */}
      <div style={{ marginBottom: '16px', color: '#605e5c' }}>
        Showing <strong>{filteredEmployees.length}</strong> of <strong>{employees.length}</strong> employees
      </div>

      {loading ? (
        <div style={{ textAlign: 'center', padding: '40px', color: '#605e5c' }}>
          Loading employees...
        </div>
      ) : filteredEmployees.length === 0 ? (
        <div style={{ 
          textAlign: 'center', 
          padding: '40px', 
          backgroundColor: '#f3f2f1', 
          borderRadius: '8px',
          color: '#605e5c'
        }}>
          No employees found
        </div>
      ) : (
        <div style={{ 
          display: 'grid', 
          gridTemplateColumns: 'repeat(auto-fill, minmax(300px, 1fr))', 
          gap: '20px' 
        }}>
          {filteredEmployees.map((emp) => (
            <div 
              key={emp.Id}
              style={{ 
                border: '1px solid #edebe9', 
                borderRadius: '8px', 
                padding: '20px',
                backgroundColor: 'white',
                boxShadow: '0 2px 4px rgba(0,0,0,0.1)',
                transition: 'transform 0.2s',
                position: 'relative'
              }}
              onMouseEnter={(e) => {
                e.currentTarget.style.transform = 'translateY(-4px)';
                e.currentTarget.style.boxShadow = '0 4px 8px rgba(0,0,0,0.15)';
              }}
              onMouseLeave={(e) => {
                e.currentTarget.style.transform = 'translateY(0)';
                e.currentTarget.style.boxShadow = '0 2px 4px rgba(0,0,0,0.1)';
              }}
            >
              {/* Delete button */}
              <button 
                onClick={() => deleteEmployee(emp.Id, emp.FullName)}
                style={{
                  position: 'absolute',
                  top: '10px',
                  right: '10px',
                  backgroundColor: '#d13438',
                  color: 'white',
                  border: 'none',
                  borderRadius: '4px',
                  padding: '4px 8px',
                  fontSize: '12px',
                  cursor: 'pointer',
                  fontWeight: 600
                }}
                title="Delete employee"
              >
                ✖
              </button>

              <div style={{ textAlign: 'center', marginBottom: '16px' }}>
                {emp.Photo && emp.Photo.Url ? (
                  <img 
                    src={emp.Photo.Url} 
                    alt={emp.FullName}
                    style={{ 
                      width: '80px', 
                      height: '80px', 
                      borderRadius: '50%', 
                      objectFit: 'cover',
                      border: '3px solid #0078d4'
                    }}
                  />
                ) : (
                  <div style={{ 
                    width: '80px', 
                    height: '80px', 
                    borderRadius: '50%', 
                    backgroundColor: '#0078d4',
                    display: 'flex',
                    alignItems: 'center',
                    justifyContent: 'center',
                    margin: '0 auto',
                    fontSize: '32px',
                    color: 'white',
                    fontWeight: 600
                  }}>
                    {emp.FullName.charAt(0).toUpperCase()}
                  </div>
                )}
              </div>

              <h3 style={{ 
                margin: '0 0 4px 0', 
                fontSize: '18px', 
                color: '#323130',
                textAlign: 'center'
              }}>
                {emp.FullName}
              </h3>

              <p style={{ 
                margin: '0 0 12px 0', 
                fontSize: '14px', 
                color: '#605e5c',
                textAlign: 'center',
                fontStyle: 'italic'
              }}>
                {emp.JobTitle}
              </p>

              <div style={{ 
                borderTop: '1px solid #edebe9', 
                paddingTop: '12px',
                fontSize: '13px'
              }}>
                <div style={{ marginBottom: '8px', display: 'flex', alignItems: 'center' }}>
                  <span style={{ marginRight: '8px' }}>📧</span>
                  <a href={`mailto:${emp.Email}`} style={{ color: '#0078d4', textDecoration: 'none' }}>
                    {emp.Email}
                  </a>
                </div>

                {emp.Phone && (
                  <div style={{ marginBottom: '8px', display: 'flex', alignItems: 'center' }}>
                    <span style={{ marginRight: '8px' }}>📞</span>
                    <span style={{ color: '#605e5c' }}>{emp.Phone}</span>
                  </div>
                )}

                <div style={{ marginBottom: '8px', display: 'flex', alignItems: 'center' }}>
                  <span style={{ marginRight: '8px' }}>🏢</span>
                  <span style={{ 
                    backgroundColor: '#e1dfdd', 
                    padding: '2px 8px', 
                    borderRadius: '3px',
                    fontSize: '12px',
                    fontWeight: 600,
                    color: '#323130'
                  }}>
                    {emp.Department}
                  </span>
                </div>

                <div style={{ display: 'flex', alignItems: 'center' }}>
                  <span style={{ marginRight: '8px' }}>📍</span>
                  <span style={{ color: '#605e5c' }}>{emp.Location}</span>
                </div>
              </div>
            </div>
          ))}
        </div>
      )}
    </div>
  );
};

export default EmployeeDirectory;