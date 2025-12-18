import React, { useState, useMemo } from 'react';
import { Upload, Database, Trash2, AlertCircle, CheckCircle, Download, Search, ChevronLeft, ChevronRight } from 'lucide-react';
import * as XLSX from 'xlsx';

const ExcelToSQLite = () => {
  const [file, setFile] = useState(null);
  const [status, setStatus] = useState('');
  const [records, setRecords] = useState([]);
  const [dbReady, setDbReady] = useState(false);
  const [insertCount, setInsertCount] = useState(0);
  const [flaggedForDeletion, setFlaggedForDeletion] = useState(false);
  
  // Pagination state
  const [currentPage, setCurrentPage] = useState(1);
  const [recordsPerPage] = useState(10);
  
  // Search and filter state
  const [searchTerm, setSearchTerm] = useState('');
  const [filterColumn, setFilterColumn] = useState('all');

  // Initialize SQLite database
  const initDatabase = () => {
    return new Promise((resolve) => {
      const db = {
        records: [],
        insertCount: 0,
        flaggedForDeletion: false
      };
      resolve(db);
    });
  };

  // Process Excel file
  const handleFileUpload = async (e) => {
    const uploadedFile = e.target.files[0];
    if (!uploadedFile) return;

    setFile(uploadedFile);
    setStatus('Processing Excel file...');

    try {
      const data = await uploadedFile.arrayBuffer();
      const workbook = XLSX.read(data);
      const worksheet = workbook.Sheets[workbook.SheetNames[0]];
      const jsonData = XLSX.utils.sheet_to_json(worksheet);

      setStatus(`Loaded ${jsonData.length} records from Excel`);
      await insertRecordsToDb(jsonData);
    } catch (error) {
      setStatus(`Error: ${error.message}`);
    }
  };

  // Insert records to database
  const insertRecordsToDb = async (data) => {
    setStatus('Inserting records into database...');
    
    const db = await initDatabase();
    let count = 0;
    const processedRecords = [];

    for (const row of data) {
      const record = {
        id: count + 1,
        sl_no: row.sl_no,
        patient_name: row.patient_name,
        uhid: row.uhid,
        doctor_name: row.doctor_name,
        gender: row.gender,
        age: row.age,
        study_date: row.study_date,
        onviewscan: row.onviewscan,
        ct_scan_details: row.ct_scan_details,
        indication_1: row.indication_1,
        ct_findings: row.ct_findings,
        pet_findings: row.pet_findings,
        impression: row.impression,
        pet_ct_dates: row.pet_ct_dates,
        filename: row.filename,
        indication_2: row.indication_2,
        inserted_at: new Date().toISOString()
      };

      processedRecords.push(record);
      count++;

      if (count >= 1000 && !flaggedForDeletion) {
        setFlaggedForDeletion(true);
        setStatus(`⚠️ Warning: 1000+ records inserted. Data flagged for deletion!`);
      }
    }

    setRecords(processedRecords);
    setInsertCount(count);
    setDbReady(true);
    setStatus(`✓ Successfully inserted ${count} records into database`);
  };

  // Filter and search records
  const filteredRecords = useMemo(() => {
    if (!searchTerm) return records;

    return records.filter(record => {
      const searchLower = searchTerm.toLowerCase();
      
      if (filterColumn === 'all') {
        return Object.values(record).some(val => 
          val && String(val).toLowerCase().includes(searchLower)
        );
      } else {
        const value = record[filterColumn];
        return value && String(value).toLowerCase().includes(searchLower);
      }
    });
  }, [records, searchTerm, filterColumn]);

  // Pagination logic
  const indexOfLastRecord = currentPage * recordsPerPage;
  const indexOfFirstRecord = indexOfLastRecord - recordsPerPage;
  const currentRecords = filteredRecords.slice(indexOfFirstRecord, indexOfLastRecord);
  const totalPages = Math.ceil(filteredRecords.length / recordsPerPage);

  const paginate = (pageNumber) => setCurrentPage(pageNumber);

  // Export database to SQL file
  const exportToSQL = () => {
    const sqlStatements = [
      '-- SQLite Database Export',
      '-- Generated: ' + new Date().toISOString(),
      '',
      'CREATE TABLE IF NOT EXISTS patient_records (',
      '  id INTEGER PRIMARY KEY AUTOINCREMENT,',
      '  sl_no TEXT,',
      '  patient_name TEXT,',
      '  uhid TEXT,',
      '  doctor_name TEXT,',
      '  gender TEXT,',
      '  age TEXT,',
      '  study_date TEXT,',
      '  onviewscan TEXT,',
      '  ct_scan_details TEXT,',
      '  indication_1 TEXT,',
      '  ct_findings TEXT,',
      '  pet_findings TEXT,',
      '  impression TEXT,',
      '  pet_ct_dates TEXT,',
      '  filename TEXT,',
      '  indication_2 TEXT,',
      '  inserted_at TEXT',
      ');',
      ''
    ];

    records.forEach(record => {
      const values = [
        record.id,
        record.sl_no,
        record.patient_name,
        record.uhid,
        record.doctor_name,
        record.gender,
        record.age,
        record.study_date,
        record.onviewscan,
        record.ct_scan_details,
        record.indication_1,
        record.ct_findings,
        record.pet_findings,
        record.impression,
        record.pet_ct_dates,
        record.filename,
        record.indication_2,
        record.inserted_at
      ].map(v => v ? `'${String(v).replace(/'/g, "''")}'` : 'NULL');

      sqlStatements.push(
        `INSERT INTO patient_records VALUES (${values.join(', ')});`
      );
    });

    const blob = new Blob([sqlStatements.join('\n')], { type: 'text/plain' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'patient_records.sql';
    a.click();
    URL.revokeObjectURL(url);
  };

  // Clear all records
  const clearDatabase = () => {
    if (window.confirm('Are you sure you want to delete all records?')) {
      setRecords([]);
      setInsertCount(0);
      setDbReady(false);
      setFlaggedForDeletion(false);
      setFile(null);
      setStatus('Database cleared');
      setSearchTerm('');
      setCurrentPage(1);
    }
  };

  return (
    <div className="min-h-screen bg-gradient-to-br from-blue-50 to-indigo-100 p-8">
      <div className="max-w-7xl mx-auto">
        <div className="bg-white rounded-lg shadow-xl p-8">
          <div className="flex items-center gap-3 mb-8">
            <Database className="w-8 h-8 text-indigo-600" />
            <h1 className="text-3xl font-bold text-gray-800">Excel to SQLite Manager</h1>
          </div>

          {/* File Upload Section */}
          <div className="mb-8">
            <label className="flex flex-col items-center justify-center w-full h-32 border-2 border-dashed border-indigo-300 rounded-lg cursor-pointer hover:bg-indigo-50 transition-colors">
              <div className="flex flex-col items-center justify-center pt-5 pb-6">
                <Upload className="w-10 h-10 text-indigo-500 mb-2" />
                <p className="mb-2 text-sm text-gray-600">
                  <span className="font-semibold">Click to upload</span> Excel file
                </p>
                <p className="text-xs text-gray-500">XLSX, XLS files supported</p>
              </div>
              <input
                type="file"
                className="hidden"
                accept=".xlsx,.xls"
                onChange={handleFileUpload}
              />
            </label>
            {file && (
              <p className="mt-2 text-sm text-gray-600">
                Selected: <span className="font-semibold">{file.name}</span>
              </p>
            )}
          </div>

          {/* Status Section */}
          {status && (
            <div className={`mb-6 p-4 rounded-lg flex items-center gap-3 ${
              flaggedForDeletion 
                ? 'bg-red-50 border border-red-200' 
                : dbReady 
                ? 'bg-green-50 border border-green-200' 
                : 'bg-blue-50 border border-blue-200'
            }`}>
              {flaggedForDeletion ? (
                <AlertCircle className="w-5 h-5 text-red-600" />
              ) : dbReady ? (
                <CheckCircle className="w-5 h-5 text-green-600" />
              ) : (
                <Database className="w-5 h-5 text-blue-600" />
              )}
              <p className={`text-sm font-medium ${
                flaggedForDeletion ? 'text-red-800' : dbReady ? 'text-green-800' : 'text-blue-800'
              }`}>
                {status}
              </p>
            </div>
          )}

          {/* Stats Section */}
          {dbReady && (
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-6">
              <div className="bg-indigo-50 p-4 rounded-lg">
                <p className="text-sm text-indigo-600 font-medium">Total Records</p>
                <p className="text-2xl font-bold text-indigo-900">{insertCount}</p>
              </div>
              <div className={`p-4 rounded-lg ${flaggedForDeletion ? 'bg-red-50' : 'bg-green-50'}`}>
                <p className={`text-sm font-medium ${flaggedForDeletion ? 'text-red-600' : 'text-green-600'}`}>
                  Status
                </p>
                <p className={`text-2xl font-bold ${flaggedForDeletion ? 'text-red-900' : 'text-green-900'}`}>
                  {flaggedForDeletion ? 'Flagged' : 'Active'}
                </p>
              </div>
              <div className="bg-purple-50 p-4 rounded-lg">
                <p className="text-sm text-purple-600 font-medium">Filtered Results</p>
                <p className="text-2xl font-bold text-purple-900">{filteredRecords.length}</p>
              </div>
            </div>
          )}

          {/* Search and Filter Section */}
          {dbReady && (
            <div className="mb-6 flex flex-col md:flex-row gap-4">
              <div className="flex-1 relative">
                <Search className="absolute left-3 top-1/2 transform -translate-y-1/2 w-5 h-5 text-gray-400" />
                <input
                  type="text"
                  placeholder="Search records..."
                  value={searchTerm}
                  onChange={(e) => {
                    setSearchTerm(e.target.value);
                    setCurrentPage(1);
                  }}
                  className="w-full pl-10 pr-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                />
              </div>
              <select
                value={filterColumn}
                onChange={(e) => {
                  setFilterColumn(e.target.value);
                  setCurrentPage(1);
                }}
                className="px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
              >
                <option value="all">All Columns</option>
                <option value="patient_name">Patient Name</option>
                <option value="uhid">UHID</option>
                <option value="doctor_name">Doctor Name</option>
                <option value="gender">Gender</option>
                <option value="age">Age</option>
                <option value="study_date">Study Date</option>
              </select>
            </div>
          )}

          {/* Actions Section */}
          {dbReady && (
            <div className="flex gap-4 mb-6">
              <button
                onClick={exportToSQL}
                className="flex items-center gap-2 px-6 py-3 bg-indigo-600 text-white rounded-lg hover:bg-indigo-700 transition-colors"
              >
                <Download className="w-5 h-5" />
                Export SQL
              </button>
              <button
                onClick={clearDatabase}
                className="flex items-center gap-2 px-6 py-3 bg-red-600 text-white rounded-lg hover:bg-red-700 transition-colors"
              >
                <Trash2 className="w-5 h-5" />
                Clear Database
              </button>
            </div>
          )}

          {/* Records Table */}
          {dbReady && records.length > 0 && (
            <div className="mt-6">
              <h2 className="text-xl font-bold text-gray-800 mb-4">
                Records ({filteredRecords.length} found)
              </h2>
              <div className="overflow-x-auto">
                <table className="min-w-full bg-white border border-gray-200">
                  <thead className="bg-gray-50">
                    <tr>
                      <th className="px-4 py-2 text-left text-xs font-medium text-gray-500">ID</th>
                      <th className="px-4 py-2 text-left text-xs font-medium text-gray-500">Patient Name</th>
                      <th className="px-4 py-2 text-left text-xs font-medium text-gray-500">UHID</th>
                      <th className="px-4 py-2 text-left text-xs font-medium text-gray-500">Doctor</th>
                      <th className="px-4 py-2 text-left text-xs font-medium text-gray-500">Age</th>
                      <th className="px-4 py-2 text-left text-xs font-medium text-gray-500">Gender</th>
                      <th className="px-4 py-2 text-left text-xs font-medium text-gray-500">Study Date</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-gray-200">
                    {currentRecords.map((record) => (
                      <tr key={record.id} className="hover:bg-gray-50">
                        <td className="px-4 py-2 text-sm text-gray-900">{record.id}</td>
                        <td className="px-4 py-2 text-sm text-gray-900">{record.patient_name}</td>
                        <td className="px-4 py-2 text-sm text-gray-900">{record.uhid}</td>
                        <td className="px-4 py-2 text-sm text-gray-900">{record.doctor_name}</td>
                        <td className="px-4 py-2 text-sm text-gray-900">{record.age}</td>
                        <td className="px-4 py-2 text-sm text-gray-900">{record.gender}</td>
                        <td className="px-4 py-2 text-sm text-gray-900">{record.study_date}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>

              {/* Pagination */}
              <div className="mt-4 flex items-center justify-between">
                <p className="text-sm text-gray-600">
                  Showing {indexOfFirstRecord + 1} to {Math.min(indexOfLastRecord, filteredRecords.length)} of {filteredRecords.length} records
                </p>
                <div className="flex gap-2">
                  <button
                    onClick={() => paginate(currentPage - 1)}
                    disabled={currentPage === 1}
                    className="flex items-center gap-1 px-3 py-2 border border-gray-300 rounded-lg hover:bg-gray-50 disabled:opacity-50 disabled:cursor-not-allowed"
                  >
                    <ChevronLeft className="w-4 h-4" />
                    Previous
                  </button>
                  
                  <div className="flex gap-1">
                    {[...Array(Math.min(totalPages, 5))].map((_, idx) => {
                      let pageNum;
                      if (totalPages <= 5) {
                        pageNum = idx + 1;
                      } else if (currentPage <= 3) {
                        pageNum = idx + 1;
                      } else if (currentPage >= totalPages - 2) {
                        pageNum = totalPages - 4 + idx;
                      } else {
                        pageNum = currentPage - 2 + idx;
                      }
                      
                      return (
                        <button
                          key={pageNum}
                          onClick={() => paginate(pageNum)}
                          className={`px-3 py-2 rounded-lg ${
                            currentPage === pageNum
                              ? 'bg-indigo-600 text-white'
                              : 'border border-gray-300 hover:bg-gray-50'
                          }`}
                        >
                          {pageNum}
                        </button>
                      );
                    })}
                  </div>

                  <button
                    onClick={() => paginate(currentPage + 1)}
                    disabled={currentPage === totalPages}
                    className="flex items-center gap-1 px-3 py-2 border border-gray-300 rounded-lg hover:bg-gray-50 disabled:opacity-50 disabled:cursor-not-allowed"
                  >
                    Next
                    <ChevronRight className="w-4 h-4" />
                  </button>
                </div>
              </div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
};

export default ExcelToSQLite;