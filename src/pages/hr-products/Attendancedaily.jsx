import React, { useEffect, useState } from 'react';
import { Search, Download, Calendar, Loader2, ChevronDown, X, Clock } from 'lucide-react';
import * as XLSX from 'xlsx';
import { SCRIPT_URLS } from '../../utils/envConfig';

const DEVICES = [
  { name: 'ALL DEVICES', serial: 'ALL', apiName: 'ALL' },
  { name: 'BAWDHAN', apiName: 'BAVDHAN', serial: 'C26238441B1E342D' },
  { name: 'HINJEWADI', apiName: 'HINJEWADI', serial: 'AMDB25061400335' },
  { name: 'WAGHOLI', apiName: 'WAGHOLI', serial: 'AMDB25061400343' },
  { name: 'AKOLE', apiName: 'AKOLE', serial: 'C262CC13CF202038' },
  { name: 'MUMBAI', apiName: 'MUMBAI', serial: 'C2630450C32A2327' }
];


const JOINING_API_URL = `${SCRIPT_URLS.HR_JOINING}?sheet=JOINING&action=fetch`;

const Attendancedaily = () => {
  const [searchTerm, setSearchTerm] = useState('');
  const [startDate, setStartDate] = useState('2026-04-01');
  const [endDate, setEndDate] = useState('2026-04-30');
  const [selectedDevice, setSelectedDevice] = useState(DEVICES[0]);
  const [attendanceData, setAttendanceData] = useState([]);
  const [rawPunchesData, setRawPunchesData] = useState([]);
  const [joiningData, setJoiningData] = useState([]);
  const [deviceMapping, setDeviceMapping] = useState([]);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState(null);
  const [syncing, setSyncing] = useState(false);
  const [syncProgress, setSyncProgress] = useState(0);
  const [rawSearchTerm, setRawSearchTerm] = useState('');
  const [rawStoreFilter, setRawStoreFilter] = useState('');



  const formatTime12h = (dateStr) => {
    if (!dateStr || dateStr === '-') return '-';
    try {
      const parts = dateStr.trim().split(' ');
      const timePart = parts[1] || parts[0];
      if (!timePart || !timePart.includes(':')) return dateStr;

      let [hours, minutes] = timePart.split(':');
      hours = parseInt(hours);
      const ampm = hours >= 12 ? 'PM' : 'AM';
      const h12 = hours % 12 || 12;
      return `${h12}:${minutes} ${ampm}`;
    } catch (e) {
      return dateStr;
    }
  };

  const calculateHoursMins = (diffMs) => {
    if (diffMs <= 0) return '00:00:00';
    const totalSeconds = Math.floor(diffMs / 1000);
    const hrs = Math.floor(totalSeconds / 3600);
    const mins = Math.floor((totalSeconds % 3600) / 60);
    const secs = totalSeconds % 60;
    return [hrs, mins, secs].map(v => v.toString().padStart(2, '0')).join(':');
  };

  const calculateWorkHours = (inStr, outStr) => {
    if (!inStr || !outStr || inStr === '-' || outStr === '-' || inStr === outStr) return '00:00:00';
    try {
      const inDate = new Date(inStr.replace(/-/g, '/'));
      const outDate = new Date(outStr.replace(/-/g, '/'));
      const diffMs = outDate - inDate;
      return calculateHoursMins(diffMs);
    } catch (e) {
      return '00:00:00';
    }
  };

  const calculateOvertime = (workHoursStr) => {
    if (!workHoursStr || workHoursStr === '0h 0m' || workHoursStr === '00:00:00') return '0h 0m';
    try {
      let totalMinutes = 0;
      if (workHoursStr.includes(':')) {
        const parts = workHoursStr.split(':').map(s => parseInt(s) || 0);
        totalMinutes = (parts[0] || 0) * 60 + (parts[1] || 0);
      } else {
        const parts = workHoursStr.split(' ').map(s => parseInt(s) || 0);
        totalMinutes = (parts[0] || 0) * 60 + (parts[1] || 0);
      }
      const standardMinutes = 8 * 60;
      if (totalMinutes <= standardMinutes) return '0h 0m';
      const otMinutes = totalMinutes - standardMinutes;
      return `${Math.floor(otMinutes / 60)}h ${otMinutes % 60}m`;
    } catch (e) { return '0h 0m'; }
  };

  const calculateLateMinutes = (inStr) => {
    if (!inStr || inStr === '-') return 0;
    try {
      const timePart = inStr.split(' ')[1];
      if (!timePart) return 0;
      const [hours, minutes] = timePart.split(':').map(Number);
      const totalMinutes = hours * 60 + minutes;

      const officialStartTime = 10 * 60 + 0; // 10:00 AM
      const graceTimeThreshold = 10 * 60 + 10; // 10:10 AM

      if (totalMinutes > graceTimeThreshold) {
        return totalMinutes - officialStartTime;
      }
      return 0;
    } catch (e) {
      return 0;
    }
  };

  const syncToMachineDataSheet = async (data) => {
    if (!data || data.length === 0) return;

    setSyncing(true);
    setSyncProgress(0);
    const SCRIPT_URL = SCRIPT_URLS.HR_ATTENDANCE_SYNC;
    const SPECIFIED_SPREADSHEET_ID = '1lg8cvRaYHpnR75bWxHoh-a30-gGL94-_WAnE7Zue6r8';

    let successCount = 0;
    let failCount = 0;
    const batchSize = 5; // Sync 5 records at a time for speed

    for (let i = 0; i < data.length; i += batchSize) {
      const batch = data.slice(i, i + batchSize);

      await Promise.all(batch.map(async (item) => {
        const rowData = [
          item.EmployeeID || item.EmployeeCode || '-',
          item.EmployeeName || '-',
          item.Date || '-',
          formatTime12h(item.InTime),
          formatTime12h(item.OutTime),
          item.WorkingHour || '-',
          item.StoreName || '-'
        ];


        try {
          const response = await fetch(SCRIPT_URL, {
            method: 'POST',
            headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
            body: new URLSearchParams({
              sheetName: 'Formatted_Attendance',
              spreadsheetId: SPECIFIED_SPREADSHEET_ID,
              action: 'insert',
              rowData: JSON.stringify(rowData)
            })
          });
          const result = await response.json();
          if (result.success) successCount++;
          else failCount++;
        } catch (err) {
          console.error('Sync failed for row:', item, err);
          failCount++;
        }
      }));

      setSyncProgress(Math.round((Math.min(i + batchSize, data.length) / data.length) * 100));
    }

    setSyncing(false);
    if (successCount > 0) {
      console.log(`Synced ${successCount} records to Formatted_Attendance Sheet. ${failCount} failed.`);
    }
  };



  const fetchDeviceLogs = async () => {
    setLoading(true);
    setError(null);

    try {
      // 1. Fetch Joining Data if not already loaded
      let currentJoining = joiningData;
      if (joiningData.length === 0) {
        const jResponse = await fetch(JOINING_API_URL);
        const jResult = await jResponse.json();
        if (jResult.success) {
          const rawRows = jResult.data || jResult;
          const headers = rawRows[5];
          const dataRows = rawRows.slice(6);

          const getIdx = (name) => headers.findIndex(h => h && h.toString().trim().toLowerCase() === name.toLowerCase());
          const empIdIdx = getIdx('Employee ID');
          const nameIdx = getIdx('Name As Per Aadhar');
          const desIdx = getIdx('Designation');
          const storeIdx = getIdx('Joining Place');

          currentJoining = dataRows.map(r => ({
            id: r[empIdIdx]?.toString().trim(),
            name: r[nameIdx]?.toString().trim(),
            designation: r[getIdx('Designation')]?.toString().trim() || r[desIdx]?.toString().trim(),
            store: r[getIdx('Joining Place')]?.toString().trim() || r[storeIdx]?.toString().trim()
          })).filter(h => h.id);
          setJoiningData(currentJoining);
        }
      }

      // 1b. Fetch Device User Mapping from MASTER sheet (HR FMS V.1)
      const MASTER_MAP_URL = `${SCRIPT_URLS.HR_JOINING}?sheet=MASTER&action=fetch`;
      const dmResponse = await fetch(MASTER_MAP_URL);
      const dmResult = await dmResponse.json();
      let currentMapping = [];
      if (dmResult.success) {
        const rows = dmResult.data.slice(1); // Skip headers
        currentMapping = rows.map(r => ({
          userId: r[5]?.toString().trim(),
          name: r[6]?.toString().trim(),
          deviceId: r[7]?.toString().trim(),
          serialNo: r[8]?.toString().trim(),
          storeName: r[9]?.toString().trim()
        }));
        setDeviceMapping(currentMapping);
      }

      // 2. Fetch Device Logs
      const queryStart = startDate || '2026-04-01';
      const queryEnd = endDate || '2026-04-30';

      let rawLogs = [];
      if (selectedDevice.name === 'ALL DEVICES') {
        const otherDevices = DEVICES.filter(d => d.name !== 'ALL DEVICES');
        const allResponses = await Promise.all(
          otherDevices.map(async (device) => {
            try {
              const url = `/api/device-logs?APIKey=211616032630&SerialNumber=${device.serial}&DeviceName=${device.apiName}&FromDate=${queryStart}&ToDate=${queryEnd}`;
              const res = await fetch(url);
              if (!res.ok) return [];
              const logs = await res.json();
              // Inject Device Name for identification
              return Array.isArray(logs) ? logs.map(l => ({ ...l, _DeviceName: device.name })) : [];
            } catch (e) {
              console.error(`Error fetching for ${device.name}:`, e);
              return [];
            }
          })
        );
        rawLogs = allResponses.flat();
      } else {
        const API_URL = `/api/device-logs?APIKey=211616032630&SerialNumber=${selectedDevice.serial}&DeviceName=${selectedDevice.apiName}&FromDate=${queryStart}&ToDate=${queryEnd}`;
        const response = await fetch(API_URL);
        if (!response.ok) throw new Error(`HTTP error! status: ${response.status}`);
        const data = await response.json();
        rawLogs = Array.isArray(data) ? data.map(l => ({ ...l, _DeviceName: selectedDevice.name })) : [];
      }

      if (!rawLogs || rawLogs.length === 0) {
        setAttendanceData([]);
        return;
      }


      // Strict filter for records from April 1st, 2026 onwards
      const filteredLogs = rawLogs.filter(log => {
        if (!log.LogDate) return false;
        const logDateStr = log.LogDate.split(' ')[0];
        return logDateStr >= '2026-04-01';
      });

      filteredLogs.sort((a, b) => new Date(a.LogDate) - new Date(b.LogDate));
      
      // Store Raw Punches for the second section
      const rawRecords = filteredLogs.map(log => {
        const code = log.EmployeeCode.toString().trim();
        const empMeta = currentJoining.find(e => 
          (e.id && e.id.toLowerCase() === code.toLowerCase()) || 
          (e.name && e.name.toLowerCase() === code.toLowerCase())
        );
        let dMap = currentMapping.find(m => m.userId && m.userId.toString().toLowerCase() === code.toLowerCase());
        const displayName = dMap ? dMap.name : (empMeta ? empMeta.name : (!isNaN(code) && code !== '' ? 'Unknown' : code));
        
        return {
          ...log,
          EmployeeName: displayName,
          StoreName: dMap?.storeName || empMeta?.store || log._DeviceName || '-',
          DeviceId: dMap?.deviceId || '-',
          Date: log.LogDate.split(' ')[0],
          Time: formatTime12h(log.LogDate),
          DayName: new Intl.DateTimeFormat('en-US', { weekday: 'long' }).format(new Date(log.LogDate))
        };
      });
      setRawPunchesData(rawRecords.reverse()); // Show latest first

      const grouped = {};
      filteredLogs.forEach(log => {
        if (!log.EmployeeCode || !log.LogDate) return;
        const dateStr = log.LogDate.split(' ')[0];
        const key = `${log.EmployeeCode}_${dateStr}`;

        if (!grouped[key]) {
          grouped[key] = {
            EmployeeCode: log.EmployeeCode.toString().trim(),
            Date: dateStr,
            SerialNumber: log.SerialNumber,
            SourceDeviceName: log._DeviceName, // Store the source device
            logs: []
          };
        }
        grouped[key].logs.push(log.LogDate);

      });

      const aggregatedData = Object.values(grouped).map(group => {
        const logs = group.logs;
        let inTime = '-';
        let outTime = '-';
        let lunchOut = '-';
        let lunchIn = '-';
        let punchMiss = 'No';
        let punchMissMsg = '';

        if (logs.length === 1) {
          const punchTime = logs[0];
          const timePart = punchTime.split(' ')[1] || '';
          const hours = parseInt(timePart.split(':')[0]) || 0;

          punchMiss = 'Yes';
          if (hours >= 15) { // 3:00 PM cutoff for evening punch
            outTime = punchTime;
            punchMissMsg = 'Morning Punch Miss';
          } else {
            inTime = punchTime;
            punchMissMsg = 'Evening Punch Miss';
          }
        } else {
          inTime = logs[0];
          outTime = logs[logs.length - 1];
          if (logs.length >= 4) {
            lunchOut = logs[1];
            lunchIn = logs[2];
          } else if (logs.length === 3) {
            lunchOut = logs[1];
          }
        }

        const serial = group.SerialNumber.toString().trim();
        const code = group.EmployeeCode.toString().trim();
        const isNumeric = !isNaN(code) && code !== '';

        // Fallback to Joining Meta (Original Source)
        const empMeta = currentJoining.find(e =>
          (e.id && e.id.toLowerCase() === code.toLowerCase()) ||
          (e.name && e.name.toLowerCase() === code.toLowerCase())
        );

        // Flexible Mapping: Find in MASTER mapping
        // Priority 1: Match by UserId (Employee Code)
        let dMap = currentMapping.find(m => m.userId && m.userId.toString().toLowerCase() === code.toLowerCase());

        // Priority 2: Match by Name if UserId didn't match (for some "Unknown" cases where code is actually a name)
        if (!dMap) {
          const entryName = (empMeta?.name || code).toString().trim().toLowerCase();
          dMap = currentMapping.find(m => m.name && m.name.toString().toLowerCase() === entryName);
        }

        const displayName = dMap ? dMap.name : (empMeta ? empMeta.name : (isNumeric ? 'Unknown' : code));
        const displayCode = dMap ? dMap.userId : (empMeta ? empMeta.id : (isNumeric ? code : 'Unknown'));
        const displayStore = dMap ? dMap.storeName : (empMeta ? empMeta.store : group.SourceDeviceName);
        const displayDeviceId = dMap ? dMap.deviceId : '-';
        const displayAssignedSerial = dMap ? dMap.serialNo : serial;


        const lateMins = calculateLateMinutes(inTime);
        const workHrs = punchMiss === 'Yes' ? '0h 0m' : calculateWorkHours(inTime, outTime);
        const overtimeHrs = calculateOvertime(workHrs);

        const dateObj = new Date(group.Date);
        const dayName = new Intl.DateTimeFormat('en-US', { weekday: 'long' }).format(dateObj);
        const isWorkingDay = 'Yes';

        let status = 'Present';
        if (lateMins > 0) status = 'Late';

        const punchLogsString = logs.map(l => formatTime12h(l)).join(' | ');
        const westTime = calculateWorkHours(lunchOut, lunchIn);

        return {
          EmployeeID: displayCode,
          EmployeeName: displayName,
          Date: group.Date,
          Day: dayName,
          IsWorkingDay: isWorkingDay,
          InTime: inTime,
          LunchTime: '02:30:00', // Static as per user image
          WestTime: westTime,
          LunchOut: lunchOut,
          LunchIn: lunchIn,
          OutTime: outTime,
          StoreName: displayStore,
          DeviceID: displayDeviceId,
          Designation: empMeta ? empMeta.designation : '-',
          SerialNumber: serial,
          AssignedSerial: displayAssignedSerial,
          Status: status,
          WorkingHour: workHrs,
          Overtime: overtimeHrs,
          LateMinute: lateMins,
          PunchMiss: punchMiss,
          PunchMissMsg: punchMissMsg,
          PunchLogs: punchLogsString
        };
      });

      aggregatedData.sort((a, b) => new Date(b.InTime) - new Date(a.InTime));
      setAttendanceData(aggregatedData);

      // Automatic background sync to Google Sheet
      syncToMachineDataSheet(aggregatedData);
    } catch (error) {

      console.error('Error fetching data:', error);
      setError(error.message);
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    fetchDeviceLogs();
  }, [startDate, endDate, selectedDevice]);

  const filteredData = attendanceData.filter(item => {
    const matchesSearch =
      (item.EmployeeID && item.EmployeeID.toString().toLowerCase().includes(searchTerm.toLowerCase())) ||
      (item.EmployeeName && item.EmployeeName.toString().toLowerCase().includes(searchTerm.toLowerCase())) ||
      (item.SerialNumber && item.SerialNumber.toString().toLowerCase().includes(searchTerm.toLowerCase()));

    return matchesSearch;
  });

  const filteredRawLogs = rawPunchesData.filter(item => {
    const matchesID = !rawSearchTerm || item.EmployeeCode.toString().toLowerCase().includes(rawSearchTerm.toLowerCase()) || item.EmployeeName.toLowerCase().includes(rawSearchTerm.toLowerCase());
    const matchesStore = !rawStoreFilter || item.StoreName.toLowerCase().includes(rawStoreFilter.toLowerCase());
    return matchesID && matchesStore;
  });

  const downloadExcel = () => {
    const dataToExport = filteredData.map((item, index) => ({
      'S.No.': index + 1,
      'Date': item.Date,
      'Day': item.Day,
      'Working Day': item.IsWorkingDay,
      'Employee ID': item.EmployeeID,
      'Employee Name': item.EmployeeName,
      'Designation': item.Designation,
      'IN Time': formatTime12h(item.InTime),

      'Lunch Out': formatTime12h(item.LunchOut),
      'Lunch In': formatTime12h(item.LunchIn),
      'OUT Time': formatTime12h(item.OutTime),
      'Status': item.Status,
      'Working Hour': item.WorkingHour,
      'Overtime': item.Overtime,
      'Late Minute': item.LateMinute,
      'Punch Miss': item.PunchMiss,
      'Store Name': item.StoreName,
      'Device ID': item.DeviceID,
      'Serial NO': item.AssignedSerial
    }));

    const worksheet = XLSX.utils.json_to_sheet(dataToExport);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Device Logs");
    XLSX.writeFile(workbook, `device_logs_${startDate || 'all'}_to_${endDate || 'all'}.xlsx`);
  };

  return (
    <div className="min-h-screen bg-[#f5f6fa] p-4 lg:p-8 space-y-6">
      {/* Header Section */}
      <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
        <div>
          <h1 className="text-2xl font-extrabold text-slate-800 tracking-tight">
            Daily Device Logs
          </h1>
          <p className="text-slate-500 text-sm mt-1">
            Track real-time device check-ins and check-outs
          </p>
        </div>
        <div className="flex flex-col sm:flex-row items-center gap-4">
          {syncing && (
            <div className="flex items-center bg-indigo-50 px-4 py-2 rounded-xl border border-indigo-100 shadow-sm animate-pulse">
              <Loader2 size={16} className="text-indigo-600 animate-spin mr-2" />
              <span className="text-[10px] font-black uppercase tracking-widest text-indigo-600">
                Syncing... {syncProgress}%
              </span>
            </div>
          )}
          <button
            onClick={downloadExcel}
            disabled={filteredData.length === 0}
            className={`flex items-center justify-center px-6 py-3 rounded-xl text-white font-bold transition-all shadow-lg active:scale-95 w-full sm:w-auto ${
              filteredData.length === 0 
                ? 'bg-slate-300 cursor-not-allowed shadow-none' 
                : 'bg-indigo-600 hover:bg-indigo-700 hover:shadow-indigo-200 shadow-indigo-100'
            }`}
          >
            <Download size={20} className="mr-2" />
            Download Excel
          </button>
        </div>
      </div>

      {/* Main Container Card */}
      <div className="bg-white rounded-3xl shadow-xl shadow-slate-200/60 border border-slate-100 overflow-hidden">
        
        {/* Filter Section */}
        <div className="p-6 lg:p-8 border-b border-slate-50 bg-slate-50/40">
          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-6 items-end">
            <div className="lg:col-span-1">
              <label className="block text-[10px] font-black uppercase tracking-widest text-slate-400 mb-2 ml-1">Search Logs</label>
              <div className="relative group">
                <input
                  type="text"
                  placeholder="ID, Name or Serial..."
                  className="w-full pl-11 pr-4 py-3 bg-white border border-slate-200 rounded-2xl focus:outline-none focus:ring-4 focus:ring-indigo-500/10 focus:border-indigo-500 text-sm font-medium transition-all group-hover:border-slate-300"
                  value={searchTerm}
                  onChange={(e) => setSearchTerm(e.target.value)}
                />
                <Search size={18} className="absolute left-4 top-1/2 transform -translate-y-1/2 text-slate-400 group-focus-within:text-indigo-500 transition-colors" />
              </div>
            </div>
            
            <div>
              <label className="block text-[10px] font-black uppercase tracking-widest text-slate-400 mb-2 ml-1">Device Name</label>
              <div className="relative group">
                <select
                  value={selectedDevice.name}
                  onChange={(e) => setSelectedDevice(DEVICES.find(d => d.name === e.target.value))}
                  className="w-full appearance-none pl-4 pr-10 py-3 bg-white border border-slate-200 rounded-2xl focus:outline-none focus:ring-4 focus:ring-indigo-500/10 focus:border-indigo-500 text-sm font-bold text-slate-700 cursor-pointer transition-all group-hover:border-slate-300 shadow-sm"
                >
                  {DEVICES.map(d => (
                    <option key={d.name} value={d.name}>{d.name}</option>
                  ))}
                </select>
                <div className="absolute right-4 top-1/2 -translate-y-1/2 pointer-events-none text-slate-400 transition-colors group-hover:text-slate-600">
                  <ChevronDown size={18} />
                </div>
              </div>
            </div>

            <div>
              <label className="block text-[10px] font-black uppercase tracking-widest text-slate-400 mb-2 ml-1">Start Date</label>
              <div className="relative group">
                <input
                  type="date"
                  className="w-full pl-4 pr-4 py-3 bg-white border border-slate-200 rounded-2xl focus:outline-none focus:ring-4 focus:ring-indigo-500/10 focus:border-indigo-500 text-sm font-bold text-slate-700 transition-all group-hover:border-slate-300 shadow-sm"
                  value={startDate}
                  onChange={(e) => setStartDate(e.target.value)}
                />
              </div>
            </div>

            <div>
              <label className="block text-[10px] font-black uppercase tracking-widest text-slate-400 mb-2 ml-1">End Date</label>
              <div className="relative group">
                <input
                  type="date"
                  className="w-full pl-4 pr-4 py-3 bg-white border border-slate-200 rounded-2xl focus:outline-none focus:ring-4 focus:ring-indigo-500/10 focus:border-indigo-500 text-sm font-bold text-slate-700 transition-all group-hover:border-slate-300 shadow-sm"
                  value={endDate}
                  onChange={(e) => setEndDate(e.target.value)}
                />
              </div>
            </div>
          </div>
        </div>

        {/* Table Section */}
        <div className="overflow-x-auto overflow-y-auto max-h-[65vh] scrollbar-hide">
          <table className="min-w-full table-fixed border-separate border-spacing-0" style={{ minWidth: '1800px' }}>
            <colgroup>
              <col style={{ width: '60px' }} />
              <col style={{ width: '100px' }} />
              <col style={{ width: '100px' }} />
              <col style={{ width: '100px' }} />
              <col style={{ width: '100px' }} />
              <col style={{ width: '160px' }} />
              <col style={{ width: '150px' }} />
              <col style={{ width: '100px' }} />
              <col style={{ width: '100px' }} />
              <col style={{ width: '100px' }} />
              <col style={{ width: '100px' }} />
              <col style={{ width: '250px' }} />
              <col style={{ width: '100px' }} />
              <col style={{ width: '120px' }} />
              <col style={{ width: '100px' }} />
            </colgroup>
            <thead className="sticky top-0 z-10">
              <tr className="bg-slate-50 shadow-sm shadow-slate-200/50">
                <th className="px-4 py-4 text-left text-[10px] font-black text-slate-400 uppercase tracking-widest border-b border-slate-100">S.NO.</th>
                <th className="px-4 py-4 text-left text-[10px] font-black text-slate-400 uppercase tracking-widest border-b border-slate-100 whitespace-nowrap">DATE</th>
                <th className="px-4 py-4 text-center text-[10px] font-black text-slate-400 uppercase tracking-widest border-b border-slate-100">DAY</th>
                <th className="px-4 py-4 text-center text-[10px] font-black text-slate-400 uppercase tracking-widest border-b border-slate-100">WORKING DAY</th>
                <th className="px-4 py-4 text-left text-[10px] font-black text-slate-400 uppercase tracking-widest border-b border-slate-100">EMPLOYEE ID</th>
                <th className="px-4 py-4 text-left text-[10px] font-black text-slate-400 uppercase tracking-widest border-b border-slate-100">EMPLOYEE NAME</th>
                <th className="px-4 py-4 text-left text-[10px] font-black text-slate-400 uppercase tracking-widest border-b border-slate-100">DESIGNATION</th>
                <th className="px-4 py-4 text-center text-[10px] font-black text-indigo-600 uppercase tracking-widest border-b border-slate-100">IN TIME</th>
                <th className="px-4 py-4 text-center text-[10px] font-black text-orange-500 uppercase tracking-widest border-b border-slate-100">LUNCH TIME</th>
                <th className="px-4 py-4 text-center text-[10px] font-black text-orange-600 uppercase tracking-widest border-b border-slate-100">WEST TIME</th>
                <th className="px-4 py-4 text-center text-[10px] font-black text-red-600 uppercase tracking-widest border-b border-slate-100">OUT TIME</th>
                <th className="px-4 py-4 text-left text-[10px] font-black text-blue-600 uppercase tracking-widest border-b border-slate-100">PUNCH LOGS</th>
                <th className="px-4 py-4 text-center text-[10px] font-black text-slate-400 uppercase tracking-widest border-b border-slate-100">STATUS</th>
                <th className="px-4 py-4 text-center text-[10px] font-black text-slate-400 uppercase tracking-widest border-b border-slate-100">WORKING HOUR</th>
                <th className="px-4 py-4 text-center text-[10px] font-black text-blue-600 uppercase tracking-widest border-b border-slate-100">OVERTIME</th>
              </tr>
            </thead>
            <tbody className="bg-white divide-y divide-slate-50">
              {loading ? (
                <tr>
                  <td colSpan="13" className="px-6 py-20 text-center">
                    <div className="flex flex-col items-center">
                      <div className="relative">
                        <div className="w-12 h-12 border-4 border-indigo-100 rounded-full"></div>
                        <div className="w-12 h-12 border-4 border-indigo-600 border-t-transparent rounded-full animate-spin absolute inset-0"></div>
                      </div>
                      <span className="mt-4 text-slate-500 font-bold text-sm tracking-wide">Fetching Logs...</span>
                    </div>
                  </td>
                </tr>
              ) : error ? (
                <tr>
                  <td colSpan="13" className="px-6 py-20 text-center">
                    <div className="inline-flex flex-col items-center p-8 bg-rose-50 rounded-3xl border border-rose-100">
                      <div className="w-12 h-12 bg-rose-100 text-rose-600 rounded-2xl flex items-center justify-center mb-4">
                        <X size={24} />
                      </div>
                      <p className="text-rose-600 font-bold mb-4">Connection Error: {error}</p>
                      <button
                        onClick={fetchDeviceLogs}
                        className="px-6 py-2 bg-rose-600 text-white rounded-xl hover:bg-rose-700 font-bold shadow-lg shadow-rose-200 transition-all active:scale-95 text-sm"
                      >
                        Retry Connection
                      </button>
                    </div>
                  </td>
                </tr>
              ) : filteredData.length > 0 ? (
                filteredData.map((item, index) => (
                  <tr key={index} className="hover:bg-slate-50/80 transition-colors group">
                    <td className="px-4 py-4 whitespace-nowrap text-[10px] font-bold text-slate-300 group-hover:text-slate-500">{index + 1}</td>
                    <td className="px-4 py-4 whitespace-nowrap text-[10px] font-black text-slate-700">{item.Date}</td>
                    <td className="px-4 py-4 whitespace-nowrap text-center text-[9px] font-bold text-slate-400 uppercase tracking-tighter">{item.Day}</td>
                    <td className="px-4 py-4 whitespace-nowrap text-center">
                      <span className={`px-2 py-0.5 text-[9px] font-black uppercase rounded border ${item.IsWorkingDay === 'Yes' ? 'bg-emerald-50 text-emerald-600 border-emerald-100' : 'bg-rose-50 text-rose-600 border-rose-100'}`}>
                        {item.IsWorkingDay}
                      </span>
                    </td>
                    <td className="px-4 py-4 whitespace-nowrap text-[10px] font-bold text-indigo-500/70">{item.EmployeeID}</td>
                    <td className="px-4 py-4 whitespace-nowrap text-sm font-black text-slate-900 uppercase tracking-tight">{item.EmployeeName}</td>
                    <td className="px-4 py-4 whitespace-nowrap text-[10px] font-bold text-slate-500">{item.Designation}</td>
                    <td className="px-4 py-4 whitespace-nowrap text-center text-xs font-black text-indigo-700">
                      {formatTime12h(item.InTime)}
                    </td>
                    <td className="px-4 py-4 whitespace-nowrap text-center text-[10px] font-bold text-orange-600">
                      {item.LunchTime}
                    </td>
                    <td className="px-4 py-4 whitespace-nowrap text-center text-[10px] font-bold text-orange-700">
                      {item.WestTime === '00:00:00' ? '0h 0m' : item.WestTime}
                    </td>
                    <td className="px-4 py-4 whitespace-nowrap text-center text-xs font-bold text-rose-600">
                      {formatTime12h(item.OutTime)}
                    </td>
                    <td className="px-4 py-4 whitespace-nowrap text-left text-[11px] font-bold text-blue-600">
                      {item.PunchLogs}
                    </td>
                    <td className="px-4 py-4 whitespace-nowrap text-center">
                      <span className={`px-2.5 py-1 text-[9px] font-black uppercase rounded shadow-sm border ${
                        item.Status === 'Present' ? 'bg-green-50 text-green-700 border-green-200' :
                        item.Status === 'Late' ? 'bg-amber-50 text-amber-600 border-amber-200 ring-1 ring-amber-100' :
                        'bg-red-50 text-red-700 border-red-200'
                      }`}>
                        {item.Status}
                      </span>
                    </td>
                    <td className="px-4 py-4 whitespace-nowrap text-center text-xs font-black text-slate-800">{item.WorkingHour}</td>
                    <td className="px-4 py-4 whitespace-nowrap text-center text-xs font-bold text-blue-600">{item.Overtime}</td>
                  </tr>
                ))
              ) : (
                <tr>
                  <td colSpan="13" className="px-6 py-32 text-center text-slate-500">
                    <div className="flex flex-col items-center justify-center">
                      <div className="w-20 h-20 bg-slate-50 rounded-full flex items-center justify-center mb-6">
                        <Search size={32} className="text-slate-200" />
                      </div>
                      <p className="font-extrabold text-xl text-slate-800 uppercase tracking-tight">No Logs Found</p>
                      <p className="text-sm mt-1 font-medium text-slate-400">Try adjusting your filters or search term</p>
                    </div>
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
        
        {/* Footer info */}
        <div className="p-4 bg-slate-50/30 border-t border-slate-50 text-[10px] font-bold text-slate-400 text-center tracking-widest uppercase">
          Displaying {filteredData.length} logs for {selectedDevice.name}
        </div>
      </div>

      {/* Attendance Log (Raw Punches) Section - PERFECT MATCH IMAGE 3 */}
      <div className="bg-white rounded-3xl shadow-xl shadow-slate-200/60 border border-slate-100 overflow-hidden mb-12">
        <div className="p-8 border-b border-slate-50 flex flex-col md:flex-row md:items-center justify-between gap-6">
          <div>
            <h2 className="text-3xl font-extrabold text-indigo-600 tracking-tight">
              Attendance Log (Raw Punches)
            </h2>
            <p className="text-slate-400 text-xs font-bold uppercase tracking-[0.2em] mt-1">
              COMPLETE HISTORY OF ALL DEVICE PUNCHES
            </p>
          </div>
          <div className="flex flex-col sm:flex-row gap-4">
            <div className="relative group">
              <input
                type="text"
                placeholder="Filter ID..."
                className="pl-12 pr-4 py-3 bg-slate-50 border border-slate-200 rounded-2xl text-sm focus:outline-none focus:ring-4 focus:ring-indigo-500/10 focus:bg-white transition-all w-full sm:w-60 shadow-sm"
                value={rawSearchTerm}
                onChange={(e) => setRawSearchTerm(e.target.value)}
              />
              <Search size={18} className="absolute left-4 top-1/2 -translate-y-1/2 text-slate-300 pointer-events-none" />
            </div>
            <div className="relative group">
              <input
                type="text"
                placeholder="Filter Store..."
                className="pl-12 pr-4 py-3 bg-slate-50 border border-slate-200 rounded-2xl text-sm focus:outline-none focus:ring-4 focus:ring-indigo-500/10 focus:bg-white transition-all w-full sm:w-60 shadow-sm"
                value={rawStoreFilter}
                onChange={(e) => setRawStoreFilter(e.target.value)}
              />
              <Search size={18} className="absolute left-4 top-1/2 -translate-y-1/2 text-slate-300 pointer-events-none" />
            </div>
          </div>
        </div>

        <div className="overflow-x-auto overflow-y-auto max-h-[70vh] scrollbar-hide">
          <table className="min-w-full table-fixed border-separate border-spacing-0">
            <colgroup>
              <col style={{ width: '200px' }} />
              <col style={{ width: '180px' }} />
              <col style={{ width: '300px' }} />
              <col style={{ width: '180px' }} />
              <col style={{ width: '200px' }} />
            </colgroup>
            <thead className="sticky top-0 z-10">
              <tr className="bg-slate-50/90 backdrop-blur-md border-b border-slate-100">
                <th className="px-10 py-6 text-left text-[11px] font-black text-slate-400 uppercase tracking-widest">DATE & DAY</th>
                <th className="px-10 py-6 text-left text-[11px] font-black text-indigo-500 uppercase tracking-widest">PUNCH TIME</th>
                <th className="px-10 py-6 text-left text-[11px] font-black text-slate-400 uppercase tracking-widest">EMPLOYEE DETAILS</th>
                <th className="px-10 py-6 text-left text-[11px] font-black text-slate-400 uppercase tracking-widest">LOCATION/STORE</th>
                <th className="px-10 py-6 text-left text-[11px] font-black text-slate-400 uppercase tracking-widest">DEVICE INFO</th>
              </tr>
            </thead>
            <tbody className="bg-white divide-y divide-slate-50/50">
              {loading ? (
                <tr>
                  <td colSpan="5" className="px-10 py-24 text-center">
                    <div className="flex flex-col items-center">
                      <Loader2 size={40} className="text-indigo-600 animate-spin mb-4" />
                      <span className="text-slate-500 font-black text-sm tracking-widest uppercase">Fetching Records...</span>
                    </div>
                  </td>
                </tr>
              ) : filteredRawLogs.length > 0 ? (
                filteredRawLogs.map((log, idx) => (
                  <tr key={idx} className="hover:bg-slate-50/50 transition-all group border-b border-slate-50">
                    <td className="px-10 py-8">
                      <div className="flex flex-col">
                        <span className="text-[15px] font-black text-slate-800">{log.Date}</span>
                        <span className="text-[11px] font-black text-slate-400 uppercase tracking-[0.1em]">{log.DayName}</span>
                      </div>
                    </td>
                    <td className="px-10 py-8">
                      <div className="inline-flex items-center px-5 py-2.5 bg-indigo-50 text-indigo-700 rounded-2xl font-black text-sm border border-indigo-100/50 shadow-sm">
                        <Clock size={16} className="mr-3 opacity-60" />
                        {log.Time}
                      </div>
                    </td>
                    <td className="px-10 py-8">
                      <div className="flex items-center gap-5">
                        <div className="w-12 h-12 rounded-2xl bg-slate-100 flex items-center justify-center text-slate-400 font-black text-sm border border-white shadow-sm ring-4 ring-slate-50">
                          {log.EmployeeName.charAt(0)}
                        </div>
                        <div className="flex flex-col">
                          <span className="text-[15px] font-black text-slate-800 uppercase tracking-tight">{log.EmployeeName}</span>
                          <span className="text-[11px] font-black text-slate-400 tracking-wider">ID: {log.EmployeeCode}</span>
                        </div>
                      </div>
                    </td>
                    <td className="px-10 py-8">
                      <span className="px-4 py-1.5 bg-slate-100 text-slate-500 rounded-xl text-[10px] font-black uppercase tracking-[0.15em] border border-slate-200 shadow-sm">
                        {log.StoreName}
                      </span>
                    </td>
                    <td className="px-10 py-8">
                      <div className="flex flex-col gap-2">
                        <span className="px-3 py-1 bg-emerald-50 text-emerald-600 rounded-lg text-[10px] font-black w-fit border border-emerald-100/50 shadow-sm">
                          ID: {log.DeviceId}
                        </span>
                        <span className="text-[10px] font-bold text-slate-400 uppercase tracking-tighter truncate max-w-[150px]" title={log.SerialNumber}>
                          SN: {log.SerialNumber}
                        </span>
                      </div>
                    </td>
                  </tr>
                ))
              ) : (
                <tr>
                  <td colSpan="5" className="px-10 py-32 text-center text-slate-400 font-black tracking-widest uppercase text-sm">
                    No matching punch records found
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
        <div className="p-6 bg-slate-50/50 border-t border-slate-50 flex justify-center">
           <p className="text-[11px] font-black text-slate-400 uppercase tracking-[0.2em]">
             Powered by <span className="text-indigo-600 underline">Botivate</span>
           </p>
        </div>
      </div>
    </div>
  );
};

export default Attendancedaily;
