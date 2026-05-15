import React, { useEffect, useMemo, useRef, useState } from 'react';
import { Clock, CheckCircle2, Circle, Download, Plus, ChevronDown, ChevronRight, Link2 } from 'lucide-react';
import * as XLSX from 'xlsx';

const SHEET_HEADERS = [
  'ID',
  'Date',
  'Topic',
  'Subtopic',
  'Category',
  'Task',
  'Status',
  'Start Time',
  'End Time',
  'Total Time',
  'Remarks'
];

const GOOGLE_SCOPES = 'https://www.googleapis.com/auth/spreadsheets';
const GOOGLE_CLIENT_ID = import.meta.env.VITE_GOOGLE_CLIENT_ID;
const STORAGE_KEY = 'dsa-tracker-sheet-id';

const initialData = [
  { id: 1, date: '2026-05-15', topic: 'Linked List', subtopic: 'Singly Linked List', category: 'Create', task: 'Create Linked List', status: 'Not Started', startTime: '', endTime: '', remarks: '' },
  { id: 2, date: '2026-05-15', topic: 'Linked List', subtopic: 'Singly Linked List', category: 'Display', task: 'Display Linked List', status: 'Not Started', startTime: '', endTime: '', remarks: '' },
  { id: 3, date: '2026-05-15', topic: 'Linked List', subtopic: 'Singly Linked List', category: 'Display', task: 'Reverse Linked List', status: 'Not Started', startTime: '', endTime: '', remarks: '' },
  { id: 4, date: '2026-05-15', topic: 'Linked List', subtopic: 'Singly Linked List', category: 'Size', task: 'Find Size', status: 'Not Started', startTime: '', endTime: '', remarks: '' },
  { id: 5, date: '2026-05-15', topic: 'Linked List', subtopic: 'Singly Linked List', category: 'Insert', task: 'Insert at Beginning', status: 'Not Started', startTime: '', endTime: '', remarks: '' },
  { id: 6, date: '2026-05-15', topic: 'Linked List', subtopic: 'Singly Linked List', category: 'Insert', task: 'Insert at Position', status: 'Not Started', startTime: '', endTime: '', remarks: '' },
  { id: 7, date: '2026-05-15', topic: 'Linked List', subtopic: 'Singly Linked List', category: 'Insert', task: 'Insert at End', status: 'Not Started', startTime: '', endTime: '', remarks: '' },
  { id: 8, date: '2026-05-15', topic: 'Linked List', subtopic: 'Singly Linked List', category: 'Insert', task: 'Insert after First Occurrence', status: 'Not Started', startTime: '', endTime: '', remarks: '' },
  { id: 9, date: '2026-05-15', topic: 'Linked List', subtopic: 'Singly Linked List', category: 'Insert', task: 'Insert after Every Occurrence', status: 'Not Started', startTime: '', endTime: '', remarks: '' },
  { id: 10, date: '2026-05-15', topic: 'Linked List', subtopic: 'Singly Linked List', category: 'Search', task: 'Search by Value', status: 'Not Started', startTime: '', endTime: '', remarks: '' },
  { id: 11, date: '2026-05-15', topic: 'Linked List', subtopic: 'Singly Linked List', category: 'Search', task: 'Search by Position', status: 'Not Started', startTime: '', endTime: '', remarks: '' },
  { id: 12, date: '2026-05-15', topic: 'Linked List', subtopic: 'Singly Linked List', category: 'Search', task: 'Find Mid Element', status: 'Not Started', startTime: '', endTime: '', remarks: '' },
  { id: 13, date: '2026-05-15', topic: 'Linked List', subtopic: 'Singly Linked List', category: 'Search', task: 'Count Occurrence', status: 'Not Started', startTime: '', endTime: '', remarks: '' },
  { id: 14, date: '2026-05-15', topic: 'Linked List', subtopic: 'Singly Linked List', category: 'Search', task: 'Find Min or Max', status: 'Not Started', startTime: '', endTime: '', remarks: '' },
  { id: 15, date: '2026-05-15', topic: 'Linked List', subtopic: 'Singly Linked List', category: 'Delete / Remove', task: 'Delete from Beginning', status: 'Not Started', startTime: '', endTime: '', remarks: '' },
  { id: 16, date: '2026-05-15', topic: 'Linked List', subtopic: 'Singly Linked List', category: 'Delete / Remove', task: 'Delete by Position', status: 'Not Started', startTime: '', endTime: '', remarks: '' },
  { id: 17, date: '2026-05-15', topic: 'Linked List', subtopic: 'Singly Linked List', category: 'Delete / Remove', task: 'Delete by Value', status: 'Not Started', startTime: '', endTime: '', remarks: '' },
  { id: 18, date: '2026-05-15', topic: 'Linked List', subtopic: 'Singly Linked List', category: 'Delete / Remove', task: 'Delete from End', status: 'Not Started', startTime: '', endTime: '', remarks: '' },
  { id: 19, date: '2026-05-15', topic: 'Linked List', subtopic: 'Singly Linked List', category: 'Delete / Remove', task: 'Delete Nth Node from Last', status: 'Not Started', startTime: '', endTime: '', remarks: '' },
  { id: 20, date: '2026-05-15', topic: 'Linked List', subtopic: 'Singly Linked List', category: 'Delete / Remove', task: 'Delete All Elements', status: 'Not Started', startTime: '', endTime: '', remarks: '' },
];

const columns = [
  { key: 'date', label: 'Date' },
  { key: 'topic', label: 'Topic' },
  { key: 'subtopic', label: 'Subtopic' },
  { key: 'category', label: 'Task Category' },
  { key: 'task', label: 'Task' },
  { key: 'status', label: 'Status' },
  { key: 'startTime', label: 'Start Time' },
  { key: 'endTime', label: 'End Time' },
  { key: 'totalTime', label: 'Total Time' },
  { key: 'remarks', label: 'Remarks' }
];

export default function App() {
  const [tasks, setTasks] = useState(initialData);
  const [filters, setFilters] = useState({});
  const [sheetId, setSheetId] = useState(() => localStorage.getItem(STORAGE_KEY) || '');
  const [accessToken, setAccessToken] = useState('');
  const [googleStatus, setGoogleStatus] = useState('Google Sheets: not connected');
  const [tokenClient, setTokenClient] = useState(null);
  const [isHydratingFromSheet, setIsHydratingFromSheet] = useState(false);
  const [newTask, setNewTask] = useState({
    date: new Date().toISOString().slice(0, 10),
    topic: 'Linked List',
    subtopic: '',
    category: '',
    task: '',
    status: 'Not Started',
    startTime: '',
    endTime: '',
    remarks: ''
  });
  const [expandedGroups, setExpandedGroups] = useState(() => {
    const groups = {};
    initialData.forEach((task) => {
      groups[`${task.topic}__${task.subtopic}`] = true;
    });
    return groups;
  });
  const autoConnectAttemptedRef = useRef(false);
  const saveTimeoutRef = useRef(null);

  // Automatically calculate total time in 'Xh Ym' format
  const calculateTotalTime = (start, end) => {
    if (!start || !end) return '';
    const [startH, startM] = start.split(':').map(Number);
    const [endH, endM] = end.split(':').map(Number);
    
    let diffInMinutes = (endH * 60 + endM) - (startH * 60 + startM);
    if (diffInMinutes < 0) diffInMinutes += 24 * 60; // Handle overnight crossing
    
    const h = Math.floor(diffInMinutes / 60);
    const m = diffInMinutes % 60;
    
    if (h === 0) return `${m}m`;
    if (m === 0) return `${h}h`;
    return `${h}h ${m}m`;
  };

  const handleUpdate = (id, field, value) => {
    setTasks(prevTasks => prevTasks.map(task => 
      task.id === id ? { ...task, [field]: value } : task
    ));
  };

  const handleFilterChange = (key, value) => {
    setFilters(prev => ({ ...prev, [key]: value.toLowerCase() }));
  };

  const mapTaskToSheetRow = (task) => [
    task.id,
    task.date,
    task.topic,
    task.subtopic,
    task.category,
    task.task,
    task.status,
    task.startTime,
    task.endTime,
    calculateTotalTime(task.startTime, task.endTime),
    task.remarks
  ];

  const mapSheetRowToTask = (row, fallbackId) => ({
    id: Number(row[0]) || fallbackId,
    date: row[1] || new Date().toISOString().slice(0, 10),
    topic: row[2] || 'Linked List',
    subtopic: row[3] || '',
    category: row[4] || '',
    task: row[5] || '',
    status: row[6] || 'Not Started',
    startTime: row[7] || '',
    endTime: row[8] || '',
    remarks: row[10] || ''
  });

  const ensureSheetAndGetId = async (token) => {
    if (sheetId) return sheetId;

    const createRes = await fetch('https://sheets.googleapis.com/v4/spreadsheets', {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${token}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({
        properties: { title: `DSA Tracker - ${new Date().toISOString().slice(0, 10)}` },
        sheets: [{ properties: { title: 'Tasks' } }]
      })
    });

    if (!createRes.ok) {
      throw new Error('Unable to create Google Sheet');
    }

    const createJson = await createRes.json();
    const createdSheetId = createJson.spreadsheetId;
    localStorage.setItem(STORAGE_KEY, createdSheetId);
    setSheetId(createdSheetId);
    return createdSheetId;
  };

  const saveTasksToSheet = async (token, targetSheetId, taskRows) => {
    const values = [SHEET_HEADERS, ...taskRows.map(mapTaskToSheetRow)];

    const updateRes = await fetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${targetSheetId}/values/Tasks!A1:K?valueInputOption=RAW`,
      {
        method: 'PUT',
        headers: {
          Authorization: `Bearer ${token}`,
          'Content-Type': 'application/json'
        },
        body: JSON.stringify({ values })
      }
    );

    if (!updateRes.ok) {
      throw new Error('Unable to save tasks to Google Sheet');
    }
  };

  const loadTasksFromSheet = async (token, targetSheetId) => {
    const readRes = await fetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${targetSheetId}/values/Tasks!A2:K`,
      {
        headers: {
          Authorization: `Bearer ${token}`
        }
      }
    );

    if (!readRes.ok) {
      throw new Error('Unable to read tasks from Google Sheet');
    }

    const readJson = await readRes.json();
    const rows = readJson.values || [];
    if (rows.length === 0) {
      await saveTasksToSheet(token, targetSheetId, tasks);
      return;
    }

    const parsedTasks = rows
      .map((row, index) => mapSheetRowToTask(row, index + 1))
      .filter((task) => task.task.trim() || task.category.trim() || task.subtopic.trim());

    if (parsedTasks.length > 0) {
      setIsHydratingFromSheet(true);
      setTasks(parsedTasks);
      setExpandedGroups((prev) => {
        const next = { ...prev };
        parsedTasks.forEach((task) => {
          next[`${task.topic}__${task.subtopic}`] = true;
        });
        return next;
      });
      setIsHydratingFromSheet(false);
    }
  };

  const connectGoogleSheets = (promptMode = 'consent') => {
    if (!tokenClient) {
      setGoogleStatus('Google Sheets: script still loading');
      return;
    }

    setGoogleStatus('Google Sheets: requesting access...');
    tokenClient.requestAccessToken({ prompt: promptMode });
  };

  const nextId = useMemo(() => {
    if (tasks.length === 0) return 1;
    return Math.max(...tasks.map((task) => task.id)) + 1;
  }, [tasks]);

  useEffect(() => {
    if (!GOOGLE_CLIENT_ID) {
      setGoogleStatus('Google Sheets: missing VITE_GOOGLE_CLIENT_ID');
      return;
    }

    const initGoogleClient = () => {
      if (!window.google?.accounts?.oauth2) {
        return false;
      }

      const client = window.google.accounts.oauth2.initTokenClient({
        client_id: GOOGLE_CLIENT_ID,
        scope: GOOGLE_SCOPES,
        callback: async (response) => {
          if (!response.access_token) {
            setGoogleStatus('Google Sheets: connection failed');
            return;
          }

          try {
            setAccessToken(response.access_token);
            setGoogleStatus('Google Sheets: connected, syncing...');
            const targetSheetId = await ensureSheetAndGetId(response.access_token);
            await loadTasksFromSheet(response.access_token, targetSheetId);
            setGoogleStatus('Google Sheets: connected and synced');
          } catch (error) {
            setGoogleStatus('Google Sheets: sync failed');
          }
        }
      });

      setTokenClient(client);
      setGoogleStatus('Google Sheets: ready to connect');
      return true;
    };

    if (initGoogleClient()) {
      return undefined;
    }

    const intervalId = window.setInterval(() => {
      if (initGoogleClient()) {
        window.clearInterval(intervalId);
      }
    }, 350);

    return () => window.clearInterval(intervalId);
  }, []);

  useEffect(() => {
    if (!tokenClient || autoConnectAttemptedRef.current) {
      return;
    }

    autoConnectAttemptedRef.current = true;
    connectGoogleSheets('consent');
  }, [tokenClient]);

  useEffect(() => {
    if (!accessToken || !sheetId || isHydratingFromSheet) {
      return;
    }

    if (saveTimeoutRef.current) {
      window.clearTimeout(saveTimeoutRef.current);
    }

    saveTimeoutRef.current = window.setTimeout(async () => {
      try {
        await saveTasksToSheet(accessToken, sheetId, tasks);
        setGoogleStatus('Google Sheets: changes saved');
      } catch (error) {
        setGoogleStatus('Google Sheets: auto-save failed');
      }
    }, 800);

    return () => {
      if (saveTimeoutRef.current) {
        window.clearTimeout(saveTimeoutRef.current);
      }
    };
  }, [tasks, accessToken, sheetId, isHydratingFromSheet]);

  const handleNewTaskChange = (field, value) => {
    setNewTask((prev) => ({ ...prev, [field]: value }));
  };

  const handleAddTask = () => {
    if (!newTask.subtopic.trim() || !newTask.category.trim() || !newTask.task.trim()) {
      return;
    }

    const taskToAdd = {
      ...newTask,
      id: nextId,
      subtopic: newTask.subtopic.trim(),
      category: newTask.category.trim(),
      task: newTask.task.trim(),
      remarks: newTask.remarks.trim()
    };

    setTasks((prev) => [...prev, taskToAdd]);
    setExpandedGroups((prev) => ({
      ...prev,
      [`${taskToAdd.topic}__${taskToAdd.subtopic}`]: true
    }));
    setNewTask((prev) => ({
      ...prev,
      subtopic: '',
      category: '',
      task: '',
      startTime: '',
      endTime: '',
      remarks: '',
      status: 'Not Started'
    }));
  };

  const toggleGroup = (groupKey) => {
    setExpandedGroups((prev) => ({
      ...prev,
      [groupKey]: !prev[groupKey]
    }));
  };

  const exportToExcel = () => {
    const exportRows = filteredTasks.map((task) => ({
      Date: task.date,
      Topic: task.topic,
      Subtopic: task.subtopic,
      Category: task.category,
      Task: task.task,
      Status: task.status,
      'Start Time': task.startTime,
      'End Time': task.endTime,
      'Total Time': calculateTotalTime(task.startTime, task.endTime),
      Remarks: task.remarks
    }));

    const worksheet = XLSX.utils.json_to_sheet(exportRows);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'DSA Tasks');
    XLSX.writeFile(workbook, `dsa-learning-tracker-${new Date().toISOString().slice(0, 10)}.xlsx`);
  };

  // Filter tasks based on all active filters
  const filteredTasks = useMemo(() => {
    return tasks.filter(task => {
      return Object.entries(filters).every(([key, filterValue]) => {
        if (!filterValue) return true;
        
        // Handle calculated field filtering
        if (key === 'totalTime') {
           const timeStr = calculateTotalTime(task.startTime, task.endTime);
           return timeStr.toLowerCase().includes(filterValue);
        }
        
        const taskValue = String(task[key] || '').toLowerCase();
        return taskValue.includes(filterValue);
      });
    });
  }, [tasks, filters]);

  const groupedTasks = useMemo(() => {
    return filteredTasks.reduce((acc, task) => {
      const groupKey = `${task.topic}__${task.subtopic}`;
      if (!acc[groupKey]) {
        acc[groupKey] = {
          topic: task.topic,
          subtopic: task.subtopic,
          items: []
        };
      }
      acc[groupKey].items.push(task);
      return acc;
    }, {});
  }, [filteredTasks]);

  const getStatusColor = (status) => {
    switch(status) {
      case 'Completed': return 'bg-green-100 text-green-800 border-green-300';
      case 'In Progress': return 'bg-yellow-100 text-yellow-800 border-yellow-300';
      case 'Not Started': return 'bg-red-100 text-red-800 border-red-300';
      default: return 'bg-gray-100 text-gray-800 border-gray-300';
    }
  };

  return (
    <div className="min-h-screen bg-gray-50 p-4 md:p-8 font-sans text-gray-800">
      <div className="max-w-[1600px] mx-auto">
        
        {/* Header Section */}
        <div className="mb-6 flex flex-col md:flex-row justify-between items-start md:items-center gap-4">
          <div>
            <h1 className="text-3xl font-extrabold text-indigo-900 tracking-tight flex items-center gap-3">
              <Clock className="w-8 h-8 text-indigo-600" />
              DSA Learning Tracker
            </h1>
            <p className="text-gray-500 mt-1">Track your daily data structures and algorithms preparation cleanly.</p>
            <div className="mt-2 inline-flex items-center gap-2 bg-white border border-gray-200 px-3 py-1.5 rounded-lg text-xs text-gray-700">
              <Link2 className="w-3.5 h-3.5 text-indigo-600" />
              <span>{googleStatus}</span>
            </div>
          </div>
          
          {/* Quick Stats */}
          <div className="flex flex-wrap gap-3 text-sm font-medium">
            <div className="bg-white px-4 py-2 rounded-lg shadow-sm border border-gray-200 flex items-center gap-2">
              <CheckCircle2 className="w-4 h-4 text-green-600" />
              <span>{tasks.filter(t => t.status === 'Completed').length} Done</span>
            </div>
            <div className="bg-white px-4 py-2 rounded-lg shadow-sm border border-gray-200 flex items-center gap-2">
              <Circle className="w-4 h-4 text-red-600" />
              <span>{tasks.filter(t => t.status === 'Not Started').length} Left</span>
            </div>
            <button
              type="button"
              onClick={exportToExcel}
              className="bg-indigo-600 hover:bg-indigo-700 text-white px-4 py-2 rounded-lg shadow-sm border border-indigo-600 flex items-center gap-2 transition-colors"
            >
              <Download className="w-4 h-4" />
              Export Excel
            </button>
            <button
              type="button"
              onClick={() => connectGoogleSheets('consent')}
              className="bg-white hover:bg-gray-50 text-gray-700 px-4 py-2 rounded-lg shadow-sm border border-gray-300 flex items-center gap-2 transition-colors"
            >
              <Link2 className="w-4 h-4" />
              Connect Google Sheet
            </button>
          </div>
        </div>

        {/* Add Task */}
        <div className="mb-6 bg-white rounded-xl shadow-sm border border-gray-200 p-4">
          <h2 className="text-lg font-bold text-gray-800 mb-3">Add New Task</h2>
          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-5 gap-3">
            <input
              type="date"
              value={newTask.date}
              onChange={(e) => handleNewTaskChange('date', e.target.value)}
              className="border border-gray-300 rounded px-3 py-2 text-sm"
            />
            <input
              type="text"
              placeholder="Topic (e.g., Linked List)"
              value={newTask.topic}
              onChange={(e) => handleNewTaskChange('topic', e.target.value)}
              className="border border-gray-300 rounded px-3 py-2 text-sm"
            />
            <input
              type="text"
              placeholder="Subtopic (e.g., Singly Linked List)"
              value={newTask.subtopic}
              onChange={(e) => handleNewTaskChange('subtopic', e.target.value)}
              className="border border-gray-300 rounded px-3 py-2 text-sm"
            />
            <input
              type="text"
              placeholder="Category"
              value={newTask.category}
              onChange={(e) => handleNewTaskChange('category', e.target.value)}
              className="border border-gray-300 rounded px-3 py-2 text-sm"
            />
            <input
              type="text"
              placeholder="Task"
              value={newTask.task}
              onChange={(e) => handleNewTaskChange('task', e.target.value)}
              className="border border-gray-300 rounded px-3 py-2 text-sm"
            />
            <select
              value={newTask.status}
              onChange={(e) => handleNewTaskChange('status', e.target.value)}
              className="border border-gray-300 rounded px-3 py-2 text-sm"
            >
              <option value="Not Started">Not Started</option>
              <option value="In Progress">In Progress</option>
              <option value="Completed">Completed</option>
            </select>
            <input
              type="time"
              value={newTask.startTime}
              onChange={(e) => handleNewTaskChange('startTime', e.target.value)}
              className="border border-gray-300 rounded px-3 py-2 text-sm"
            />
            <input
              type="time"
              value={newTask.endTime}
              onChange={(e) => handleNewTaskChange('endTime', e.target.value)}
              className="border border-gray-300 rounded px-3 py-2 text-sm"
            />
            <input
              type="text"
              placeholder="Remarks"
              value={newTask.remarks}
              onChange={(e) => handleNewTaskChange('remarks', e.target.value)}
              className="border border-gray-300 rounded px-3 py-2 text-sm lg:col-span-2"
            />
          </div>
          <div className="mt-3">
            <button
              type="button"
              onClick={handleAddTask}
              className="bg-emerald-600 hover:bg-emerald-700 text-white px-4 py-2 rounded-lg shadow-sm border border-emerald-600 flex items-center gap-2 transition-colors"
            >
              <Plus className="w-4 h-4" />
              Add Task
            </button>
          </div>
        </div>

        {/* Table Container */}
        <div className="bg-white rounded-xl shadow-lg border border-gray-200 overflow-hidden">
          <div className="overflow-x-auto h-[75vh]">
            <table className="w-full text-sm text-left border-collapse min-w-max">
              
              {/* Sticky Header */}
              <thead className="sticky top-0 z-20 shadow-sm bg-indigo-600 text-white">
                <tr>
                  {columns.map(col => (
                    <th key={col.key} className="px-4 py-3 font-semibold whitespace-nowrap border-b border-indigo-500">
                      <div className="flex flex-col gap-2">
                        <span className="uppercase tracking-wider text-xs">{col.label}</span>
                        {/* Filter Input */}
                        <div className="relative">
                          <input
                            type="text"
                            placeholder="Filter..."
                            onChange={(e) => handleFilterChange(col.key, e.target.value)}
                            className="w-full bg-indigo-500/50 text-white placeholder-indigo-200 border border-indigo-400 rounded px-2 py-1 text-xs focus:outline-none focus:ring-2 focus:ring-white/50"
                          />
                        </div>
                      </div>
                    </th>
                  ))}
                </tr>
              </thead>

              {/* Table Body */}
              <tbody className="divide-y divide-gray-200">
                {filteredTasks.length === 0 ? (
                  <tr>
                    <td colSpan={columns.length} className="px-4 py-8 text-center text-gray-500 bg-white">
                      No tasks match your filters.
                    </td>
                  </tr>
                ) : (
                  Object.entries(groupedTasks).map(([groupKey, group]) => {
                    const isExpanded = expandedGroups[groupKey] !== false;
                    return (
                      <React.Fragment key={groupKey}>
                        <tr className="bg-indigo-50 border-y border-indigo-200">
                          <td colSpan={columns.length} className="px-4 py-3">
                            <button
                              type="button"
                              onClick={() => toggleGroup(groupKey)}
                              className="flex items-center gap-2 text-indigo-900 font-semibold"
                            >
                              {isExpanded ? <ChevronDown className="w-4 h-4" /> : <ChevronRight className="w-4 h-4" />}
                              <span>{group.topic}</span>
                              <span className="text-indigo-600">/</span>
                              <span className="text-indigo-700">{group.subtopic}</span>
                              <span className="ml-2 text-xs bg-indigo-100 text-indigo-700 px-2 py-0.5 rounded-full">{group.items.length} tasks</span>
                            </button>
                          </td>
                        </tr>

                        {isExpanded && group.items.map((task, index) => (
                          <tr
                            key={task.id}
                            className={`hover:bg-indigo-50/50 transition-colors ${index % 2 === 0 ? 'bg-white' : 'bg-gray-50'}`}
                          >
                            {/* Standard Text Cells */}
                            <td className="px-4 py-3 whitespace-nowrap font-medium text-gray-600">{task.date}</td>
                            <td className="px-4 py-3 whitespace-nowrap font-semibold text-gray-800">{task.topic}</td>
                            <td className="px-4 py-3 whitespace-nowrap text-gray-600">{task.subtopic}</td>
                            <td className="px-4 py-3 whitespace-nowrap">
                              <span className="bg-gray-200 text-gray-700 py-1 px-2 rounded-md text-xs font-medium">
                                {task.category}
                              </span>
                            </td>
                            <td className="px-4 py-3 min-w-[200px] text-gray-800">{task.task}</td>

                            {/* Status Dropdown */}
                            <td className="px-4 py-3 whitespace-nowrap">
                              <select
                                value={task.status}
                                onChange={(e) => handleUpdate(task.id, 'status', e.target.value)}
                                className={`border rounded-full px-3 py-1 text-xs font-bold focus:outline-none focus:ring-2 focus:ring-indigo-500 cursor-pointer appearance-none ${getStatusColor(task.status)}`}
                                style={{ backgroundImage: `url("data:image/svg+xml;charset=US-ASCII,%3Csvg%20xmlns%3D%22http%3A%2F%2Fwww.w3.org%2F2000%2Fsvg%22%20width%3D%22292.4%22%20height%3D%22292.4%22%3E%3Cpath%20fill%3D%22%23000000%22%20d%3D%22M287%2069.4a17.6%2017.6%200%200%200-13-5.4H18.4c-5%200-9.3%201.8-12.9%205.4A17.6%2017.6%200%200%200%200%2082.2c0%205%201.8%209.3%205.4%2012.9l128%20127.9c3.6%203.6%207.8%205.4%2012.8%205.4s9.2-1.8%2012.8-5.4L287%2095c3.5-3.5%205.4-7.8%205.4-12.8%200-5-1.9-9.2-5.5-12.8z%22%2F%3E%3C%2Fsvg%3E")`, backgroundRepeat: 'no-repeat', backgroundPosition: 'right .7em top 50%', backgroundSize: '.65em auto', paddingRight: '1.5em' }}
                              >
                                <option value="Not Started" className="bg-white text-gray-800">Not Started</option>
                                <option value="In Progress" className="bg-white text-gray-800">In Progress</option>
                                <option value="Completed" className="bg-white text-gray-800">Completed</option>
                              </select>
                            </td>

                            {/* Time Inputs */}
                            <td className="px-4 py-3 whitespace-nowrap">
                              <input
                                type="time"
                                value={task.startTime}
                                onChange={(e) => handleUpdate(task.id, 'startTime', e.target.value)}
                                className="bg-transparent border border-gray-300 rounded px-2 py-1 focus:outline-none focus:border-indigo-500 focus:ring-1 focus:ring-indigo-500 text-gray-700"
                              />
                            </td>
                            <td className="px-4 py-3 whitespace-nowrap">
                              <input
                                type="time"
                                value={task.endTime}
                                onChange={(e) => handleUpdate(task.id, 'endTime', e.target.value)}
                                className="bg-transparent border border-gray-300 rounded px-2 py-1 focus:outline-none focus:border-indigo-500 focus:ring-1 focus:ring-indigo-500 text-gray-700"
                              />
                            </td>

                            {/* Auto-calculated Total Time */}
                            <td className="px-4 py-3 whitespace-nowrap font-medium text-indigo-700">
                              {calculateTotalTime(task.startTime, task.endTime) || <span className="text-gray-400 font-normal">-</span>}
                            </td>

                            {/* Remarks Input */}
                            <td className="px-4 py-3 min-w-[250px]">
                              <input
                                type="text"
                                placeholder="Add notes..."
                                value={task.remarks}
                                onChange={(e) => handleUpdate(task.id, 'remarks', e.target.value)}
                                className="w-full bg-transparent border border-transparent hover:border-gray-300 focus:border-indigo-500 focus:ring-1 focus:ring-indigo-500 rounded px-2 py-1 transition-colors"
                              />
                            </td>
                          </tr>
                        ))}
                      </React.Fragment>
                    );
                  })
                )}
              </tbody>
            </table>
          </div>
        </div>
        
      </div>
    </div>
  );
}
