import React, { useEffect,useMemo, useState, useCallback, useRef } from 'react';
import { collection, collectionGroup, getDocs, writeBatch, doc, deleteDoc, onSnapshot, query, where } from 'firebase/firestore';
import { db,storage } from '../firebase/firebaseConfig';
import { FaFileCsv, FaFileExcel, FaFileAlt, FaFilePdf, FaFile } from 'react-icons/fa';
import axios from 'axios';
import { FaSort, FaSearch } from 'react-icons/fa';
import { Dialog, DialogTitle, DialogContent, LinearProgress, Typography, Box } from '@mui/material';
import { toast } from 'react-toastify'; // Adjust as needed// Import your AddNewFile component
import { deleteObject, ref, ref as storageRef, uploadBytes, getDownloadURL } from 'firebase/storage';
// Import your AddNewFile component
import { Menu, MenuItem } from '@mui/material'; // Using MUI for pop menu
import { FiMoreVertical } from 'react-icons/fi'; // Vertical three dots icon
import SafaricomUpload from './SafaricomUpload';
import jsPDF from 'jspdf';
import 'jspdf-autotable';
import * as XLSX from 'xlsx';
import DatePicker from 'react-datepicker';
import 'react-datepicker/dist/react-datepicker.css';
import { collection as firestoreCollection, addDoc } from 'firebase/firestore';
import debounce from 'lodash.debounce';
import { useData } from '../context/DataProvider';
import ExcelJS from 'exceljs';
import { saveAs } from 'file-saver';

// Debounce hook for search input
function useDebouncedValue(value, delay) {
  const [debouncedValue, setDebouncedValue] = useState(value);
  useEffect(() => {
    const handler = setTimeout(() => setDebouncedValue(value), delay);
    return () => clearTimeout(handler);
  }, [value, delay]);
  return debouncedValue;
}

const FileTable  = ({ fileUrl, fileName, onBack }) => {
  const [data, setData] = useState([]);
  const [transferData, setTransferData] = useState([]);
  const [loading, setLoading] = useState(true);
  const [page, setPage] = useState(0);
  const [rowsPerPage, setRowsPerPage] = useState(5);
  const [searchTerm, setSearchTerm] = useState('');
  const [sortConfig, setSortConfig] = useState(null);
  const [statusFilter, setStatusFilter] = useState('');
  const [startDate, setStartDate] = useState(null);
  const [endDate, setEndDate] = useState(null);
  const [validating, setValidating] = useState(false);
  const [savingReport, setSavingReport] = useState(false);
  const [typeFilter, setTypeFilter] = useState(''); // '', 'van', 'sso', 'ba'
  const [entityFilter, setEntityFilter] = useState(''); // docid of selected van/sso/ba

  const debouncedSearchTerm = useDebouncedValue(searchTerm, 300);

  // Get users and vans from context
  const { users, vans } = useData();


  useEffect(() => {
    if (!fileUrl) return;

    const fetchAll = async () => {
      setLoading(true);
      try {
        const fileResponse = await axios.post(
          'https://us-central1-oseo-dms.cloudfunctions.net/getFileJsonData',
          { publicUrl: fileUrl },
          { headers: { 'Content-Type': 'application/json' } }
        );

        if (!fileResponse.data || !fileResponse.data.data) {
          throw new Error('Invalid file response structure');
        }
        setData(fileResponse.data.data);

        const snapshot = await getDocs(collectionGroup(db, 'transfers'));
        const transfers = snapshot.docs.map(doc => ({
          id: doc.id,
          path: doc.ref.path,
          ...doc.data(),
        }));

        setTransferData(transfers);
      } catch (error) {
        console.error('Error fetching data:', error.message);
      } finally {
        setLoading(false);
      }
    };

    fetchAll();
  }, [fileUrl]);

  const convertSafaricomJson = (rawData) => {
    return rawData.map(row => ({
      idDate: row['ID Date'] || '',
      serial: String(row['Sim Serial Number'] || '').trim(),
      topUpAmount: row['Top Up Amount'] === '-' ? 0 : parseFloat(row['Top Up Amount']) || 0,
      topUpDate: row['Top Up Date'] || '',
      cumulativeUsage: parseFloat(row['Cumulative Usage']) || 0,
    }));
  };

  const chunkArray = (array, size) => {
    const chunks = [];
    for (let i = 0; i < array.length; i += size) {
      chunks.push(array.slice(i, i + size));
    }
    return chunks;
  };
  const [progress, setProgress] = useState({ done: 0, total: 0 });
  const updateDocumentsByFullPath = async (documentsArray, chunkSize = 500, onProgress) => {
    const chunks = chunkArray(documentsArray, chunkSize);
    let batchCount = 0;
    let totalOps = 0;
    let totalToUpdate = documentsArray.length;

    for (const chunk of chunks) {
      const batch = writeBatch(db);
      let validOps = 0;
      for (const item of chunk) {
        const { path, classifications: newClassifications, ...dataToUpdate } = item;
        if (!path || !newClassifications || Object.keys(newClassifications).length === 0) {
          console.warn('Skipping invalid or empty update:', item);
          continue;
        }
        const pathParts = path.split('/');
        if (pathParts.length % 2 !== 0) {
          console.error('Invalid Firestore document path:', path);
          continue;
        }
        const docRef = doc(db, ...pathParts);
        try {
          // Fetch the current document to compare and merge classifications
          const docSnap = await getDocs(query(collection(db, pathParts.slice(0, -1).join('/')), where('__name__', '==', pathParts[pathParts.length - 1])));
          let existingClassifications = {};
          if (!docSnap.empty) {
            const docData = docSnap.docs[0].data();
            existingClassifications = docData.classifications || {};
          }
          // Only update serials whose status is changing
          const updatedClassifications = { ...existingClassifications };
          let hasChange = false;
          Object.entries(newClassifications).forEach(([serial, v]) => {
            const existing = existingClassifications[serial];
            if (!existing) {
              updatedClassifications[serial] = v;
              hasChange = true;
            } else if (typeof existing === 'object' && existing.status !== v.status) {
              updatedClassifications[serial] = v;
              hasChange = true;
            }
          });
          // Add 'no_match' for serials in newClassifications not present in existingClassifications
          Object.keys(newClassifications).forEach(serial => {
            if (!existingClassifications.hasOwnProperty(serial)) {
              updatedClassifications[serial] = { status: 'no_match' };
              hasChange = true;
            }
          });
          if (!hasChange) {
            // No affected serials, skip update
            continue;
          }
          batch.set(docRef, { ...dataToUpdate, classifications: updatedClassifications }, { merge: true });
          validOps++;
        } catch (error) {
          console.error('Error fetching or updating document:', path, error);
          continue;
        }
      }
      if (validOps === 0) {
        console.warn('No valid operations in this batch, skipping commit.');
        continue;
      }
      try {
        await batch.commit();
        batchCount++;
        totalOps += validOps;
        toast.success(`Validation for batch ${batchCount} complete! (${totalOps}/${totalToUpdate})`);
        if (onProgress) onProgress(totalOps, totalToUpdate);
      } catch (error) {
        toast.error(`Error committing batch ${batchCount + 1}: ${error.message}`);
        throw error; // Stop further processing
      }
    }
  };

const validateClassifications = (transfersArray, safaricomData) => {
  // Build a map for quick lookup from Safaricom data
  const excelMap = {};
  safaricomData.forEach(row => {
    if (row.serial) {
      excelMap[row.serial] = {
        topupAmount: Number(row.topUpAmount || 0),
        usage: Number(row.cumulativeUsage || 0),
        activated_at: row.idDate || '',
      };
    }
  });

  // For each transfer, update only serials that exist in both transfer and spreadsheet
 const validatedTransfers = transfersArray.map(transfer => {
    const newClassifications = { ...transfer.classifications };
    if (transfer.serials && Array.isArray(transfer.serials)) {
      transfer.serials.forEach(serial => {
        if (excelMap[serial]) {
    const data = excelMap[serial];
          const status = (data.usage >= 50 || data.topupAmount >= 50) ? 'quality' : 'not_quality';
      newClassifications[serial] = {
            status,
            topupAmount: data.topupAmount,
            usage: data.usage,
            activated_at: data.activated_at,
          };
        } else {
          // Serial in transfer but not in spreadsheet: keep as is or mark as no_match if you want
        }
      });
    }
    // Optionally, add serials from spreadsheet not in transfer as 'no_match'
    Object.keys(excelMap).forEach(serial => {
      if (!newClassifications.hasOwnProperty(serial)) {
        newClassifications[serial] = { status: 'no_match' };
      }
    });
  return {
    ...transfer,
    classifications: newClassifications,
  };
});

  return validatedTransfers;
};


const handleValidate = useCallback(async () => {
  setValidating(true);
  setProgress({ done: 0, total: 0 });
  try {
    const parsedData = await convertSafaricomJson(data);
    const updatedClassifications = await validateClassifications(transferData, parsedData);
    await updateDocumentsByFullPath(
      updatedClassifications,
      500,
      (done, total) => setProgress({ done, total })
    );
  } finally {
    setValidating(false);
  }
}, [data, transferData]);

  const handleSearch = (e) => {
    setSearchTerm(e.target.value);
  };

  const handleSort = (key) => {
    const direction = sortConfig && sortConfig.key === key && sortConfig.direction === 'asc' ? 'desc' : 'asc';
    setSortConfig({ key, direction });
  };

  const getFilePathFromUrl = (url) => {
    try {
      const decodedUrl = decodeURIComponent(url);
      const match = decodedUrl.match(/\/o\/(.+?)\?/);
      if (match && match[1]) {
        return match[1]; // This is the file path inside Storage
      }
      return null;
    } catch (error) {
      console.error('Error extracting file path:', error);
      return null;
    }
  };
  

 const sortedData = useMemo(() => {
  if (sortConfig) {
    const { key, direction } = sortConfig;
    return [...data].sort((a, b) => {
      const valA = a[key];
      const valB = b[key];
      if (valA < valB) return direction === 'asc' ? -1 : 1;
      if (valA > valB) return direction === 'asc' ? 1 : -1;
      return 0;
    });
  }
  return data;
}, [data, sortConfig]);

const getStatus = (row) => (row['Cumulative Usage'] >= 50 || row['Top Up Amount'] >= 50) ? 'quality' : 'not_quality';

const filteredData = useMemo(() => {
  return sortedData.filter((row) => {
    const status = getStatus(row);
    const matchesStatus = statusFilter ? status === statusFilter : true;
    const matchesDate = (() => {
      if (!startDate && !endDate) return true;
      // Parse 'ID Date' in 'YYYYMMDD' format
      const idDateStr = row['ID Date'];
      if (!idDateStr || typeof idDateStr !== 'string' || idDateStr.length !== 8) return false;
      // Convert to Date object
      const year = parseInt(idDateStr.slice(0, 4), 10);
      const month = parseInt(idDateStr.slice(4, 6), 10) - 1; // JS months are 0-based
      const day = parseInt(idDateStr.slice(6, 8), 10);
      const idDate = new Date(year, month, day);
      if (isNaN(idDate.getTime())) return false;
      if (startDate && idDate < startDate) return false;
      if (endDate && idDate > endDate) return false;
      return true;
    })();
    const matchesSearch = Object.values(row).some(value =>
      String(value).toLowerCase().includes(debouncedSearchTerm.toLowerCase())
    );
    // Entity filter logic
    let matchesEntity = true;
    if (typeFilter && entityFilter) {
      let selectedName = '';
      if (typeFilter === 'van') {
        const selectedVan = (vans || []).find(v => v.id === entityFilter);
        selectedName = selectedVan?.plate || selectedVan?.id || '';
      } else if (typeFilter === 'ba') {
        const selectedBA = (users || []).find(u => u.id === entityFilter);
        selectedName = selectedBA?.name || selectedBA?.id || '';
      } else if (typeFilter === 'sso') {
        const selectedSSO = (users || []).find(u => u.id === entityFilter);
        selectedName = selectedSSO?.name || selectedSSO?.id || '';
      }
      matchesEntity = row.recipientId === entityFilter || row.from === selectedName;
    }
    return matchesStatus && matchesDate && matchesSearch && matchesEntity;
  });
}, [sortedData, debouncedSearchTerm, statusFilter, startDate, endDate, typeFilter, entityFilter, vans, users]);

  // Export helpers
  const handleExportExcel = () => {
    const exportData = filteredData.map(row => ({
      'ID Date': row['ID Date'],
      'Sim Serial Number': row['Sim Serial Number'],
      'Top Up Amount': row['Top Up Amount'],
      'Top Up Date': row['Top Up Date'],
      'Cumulative Usage': row['Cumulative Usage'],
      'Status': getStatus(row),
    }));
    const ws = XLSX.utils.json_to_sheet(exportData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'SafaricomData');
    XLSX.writeFile(wb, `${fileName || 'SafaricomData'}.xlsx`);
  };

  const handleExportPDF = () => {
    const doc = new jsPDF('l', 'mm', 'a4');
    doc.setFontSize(16);
    doc.text(`Safaricom Data - ${fileName}`, 10, 14);
    const tableData = filteredData.map(row => [
      row['ID Date'],
      row['Sim Serial Number'],
      row['Top Up Amount'],
      row['Top Up Date'],
      row['Cumulative Usage'],
      getStatus(row),
    ]);
    doc.autoTable({
      head: [['ID Date', 'Sim Serial Number', 'Top Up Amount', 'Top Up Date', 'Cumulative Usage', 'Status']],
      body: tableData,
      startY: 22,
      theme: 'grid',
      headStyles: { fillColor: [46, 134, 171], textColor: [255,255,255], fontStyle: 'bold', fontSize: 10 },
      styles: { fontSize: 9, cellPadding: 2 },
      alternateRowStyles: { fillColor: [248, 249, 250] }
    });
    doc.save(`${fileName || 'SafaricomData'}.pdf`);
  };

  // Helper to build report data from transfers and Safaricom data
  const buildReportRows = () => {
    // Map serial to Safaricom data for quick lookup
    const safMap = {};
    data.forEach(row => {
      safMap[row['Sim Serial Number']] = row;
    });
    // Build rows
    let rows = [];
    transferData.forEach(transfer => {
      const { batchNo, from, fromType, to, toType, transferredAt, classifications = {}, serials = [] } = transfer;
      serials.forEach(serial => {
        const saf = safMap[serial] || {};
        const usage = Number(saf['Cumulative Usage'] || 0);
        const topupAmount = Number(saf['Top Up Amount'] || 0);
        const status = (usage >= 50 || topupAmount >= 50) ? 'quality' : 'not_quality';
        rows.push({
          serial,
          status,
          batchNo: batchNo || '',
          from: from || '',
          fromType: fromType || '',
          to: to || '',
          toType: toType || '',
          transferredAt: transferredAt ? (transferredAt.toDate ? transferredAt.toDate().toISOString() : new Date(transferredAt).toISOString()) : '',
          activated_at: saf['ID Date'] || '',
          topupAmount,
          usage,
        });
      });
    });
    return rows;
  };

  // Save report handler
  const handleSaveReport = async () => {
    setSavingReport(true);
    try {
      const rows = buildReportRows();
      // Build worksheet and workbook
      const ws = XLSX.utils.json_to_sheet(rows);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Activations');
      // Write workbook to blob
      const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
      const blob = new Blob([wbout], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      // Build storage path
      const now = new Date();
      const yearMonth = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}`;
      const fileBase = `activations_report_${now.toISOString().split('T')[0]}.xlsx`;
      const path = `reports/activations/${yearMonth}/${fileBase}`;
      // Upload to Firebase Storage
      const fileRef = storageRef(storage, path);
      await uploadBytes(fileRef, blob);
      const downloadURL = await getDownloadURL(fileRef);
      // Save metadata to Firestore
      await addDoc(firestoreCollection(db, 'activation_reports'), {
        url: downloadURL,
        path,
        yearMonth,
        createdAt: new Date(),
        fileName: fileBase,
        generatedBy: 'admin', // Optionally use auth info
        count: rows.length,
      });
      toast.success('Report saved and uploaded!');
    } catch (err) {
      toast.error('Failed to save report: ' + err.message);
    } finally {
      setSavingReport(false);
    }
  };

  // Map userId to user object
  const userMap = useMemo(() => {
    const map = {};
    (users || []).forEach(u => { map[u.id] = u; });
    return map;
  }, [users]);

  // Map vanId to van object
  const vanMap = useMemo(() => {
    const map = {};
    (vans || []).forEach(v => { map[v.id] = v; });
    return map;
  }, [vans]);

  // Map vanId to array of BA user objects
  const vanBasMap = useMemo(() => {
    const map = {};
    (vans || []).forEach(van => {
      map[van.id] = (van.bas || []).map(baId => userMap[baId]).filter(Boolean);
    });
    return map;
  }, [vans, userMap]);

  // Map vanId to array of SSO user objects
  const vanSsoMap = useMemo(() => {
    const map = {};
    (vans || []).forEach(van => {
      map[van.id] = (van.ssos || []).map(ssoId => userMap[ssoId]).filter(Boolean);
    });
    return map;
  }, [vans, userMap]);

  // Flatten and deduplicate transfers into serialRows with realName
  const serialRows = useMemo(() => {
    const serialMap = {};
    (transferData || []).forEach(transfer => {
      const { serials = [], to, toType, batchNo, transferredAt, id: docId, from, fromType } = transfer;
      serials.forEach(serial => {
        const prev = serialMap[serial];
        let prevDate = prev ? (prev.transferredAt?.toDate ? prev.transferredAt.toDate() : new Date(prev.transferredAt)) : null;
        let currDate = transferredAt?.toDate ? transferredAt.toDate() : new Date(transferredAt);
        if (!prev || currDate > prevDate) {
          let realName = '';
          if (toType === 'van') {
            realName = vanMap[to]?.plate || to;
          } else if (toType === 'bas' || toType === 'sso') {
            realName = userMap[to]?.name || to;
          } else {
            realName = to;
          }
          serialMap[serial] = {
            serial,
            recipientType: toType,
            recipientId: to,
            realName,
            transferredAt: currDate,
            batchNo,
            docId,
            from,
            fromType,
          };
        }
      });
    });
    return Object.values(serialMap);
  }, [transferData, userMap, vanMap]);

  // Build safMap from spreadsheet data
  const safMap = useMemo(() => {
    const map = {};
    (data || []).forEach(row => {
      map[String(row['Sim Serial Number']).trim()] = row;
    });
    return map;
  }, [data]);

 

  // Build serialMap for fast lookup by serial
  const serialMap = useMemo(() => {
    const map = {};
    serialRows.forEach(row => {
      map[row.serial] = row;
    });
    return map;
  }, [serialRows]);

  // Merge spreadsheet rows with only recipientName from transfer info
  const mergedRows = useMemo(() => {
    return (data || []).map(row => {
      const serial = String(row['Sim Serial Number']).trim();
      const transfer = serialMap[serial] || {};
      return {
        ...row,
        recipientName: transfer.realName || '',
        recipientType: transfer.recipientType || '',
        recipientId: transfer.recipientId || '',
        from: transfer.from || '',
        fromType: transfer.fromType || '',
        batchNo: transfer.batchNo || '',
        docId: transfer.docId || '',
        transferredAt: transfer.transferredAt || '',
        activated_at: transfer.activated_at || '',
        topupAmount: transfer.topupAmount || '',
      };
    });
  }, [data, serialMap]);

  // Compute no match serials
  const safSerialsSet = useMemo(() => new Set((data || []).map(row => String(row['Sim Serial Number']).trim())), [data]);
  const transferSerialsSet = useMemo(() => new Set((transferData || []).flatMap(t => t.serials || []).map(s => String(s).trim())), [transferData]);
  const noMatchSerials = useMemo(() => {
    return (data || []).filter(row => !transferSerialsSet.has(String(row['Sim Serial Number']).trim()));
  }, [data, transferSerialsSet]);

  // Apply filters and pagination as before
  const filteredMergedRows = useMemo(() => {
    if (typeFilter === 'no_match') {
      return noMatchSerials;
    }
    return mergedRows.filter(row => {
      // Search filter
      const matchesSearch = Object.values(row).some(value =>
        String(value).toLowerCase().includes(debouncedSearchTerm.toLowerCase())
      );
      // Status filter
      const status = getStatus(row);
      const matchesStatus = statusFilter ? status === statusFilter : true;
      // Date filter (top up date)
      let matchesDate = true;
      if (startDate || endDate) {
        const date = row['Top Up Date'] ? new Date(row['Top Up Date']) : null;
        if (startDate && (!date || date < startDate)) matchesDate = false;
        if (endDate && (!date || date > endDate)) matchesDate = false;
      }
      // Entity filter logic
      let matchesEntity = true;
      if (typeFilter && entityFilter) {
        let selectedName = '';
        if (typeFilter === 'van') {
          const selectedVan = (vans || []).find(v => v.id === entityFilter);
          selectedName = selectedVan?.plate || selectedVan?.id || '';
        } else if (typeFilter === 'ba') {
          const selectedBA = (users || []).find(u => u.id === entityFilter);
          selectedName = selectedBA?.name || selectedBA?.id || '';
        } else if (typeFilter === 'sso') {
          const selectedSSO = (users || []).find(u => u.id === entityFilter);
          selectedName = selectedSSO?.name || selectedSSO?.id || '';
        }
        matchesEntity = row.recipientId === entityFilter || row.from === selectedName;
      }
      return matchesSearch && matchesStatus && matchesDate && matchesEntity;
    });
  }, [mergedRows, debouncedSearchTerm, statusFilter, startDate, endDate, typeFilter, entityFilter, vans, users, noMatchSerials]);

  const paginatedRows = useMemo(() => {
    return filteredMergedRows.slice(page * rowsPerPage, page * rowsPerPage + rowsPerPage);
  }, [filteredMergedRows, page, rowsPerPage]);

  // Debug logging for data existence and mapping
  useEffect(() => {
    console.log('users:', users);
    console.log('vans:', vans);
    console.log('transferData:', transferData);
    console.log('userMap:', userMap);
    console.log('vanMap:', vanMap);
    console.log('serialRows sample:', serialRows.slice(0, 5));
  }, [users, vans, transferData, userMap, vanMap, serialRows]);

  useEffect(() => {
    console.log('paginatedRows sample:', paginatedRows.slice(0, 5));
  }, [paginatedRows]);

  useEffect(() => {
    if (!typeFilter || !entityFilter) return;
    let selectedName = '';
    if (typeFilter === 'van') {
      const selectedVan = (vans || []).find(v => v.id === entityFilter);
      selectedName = selectedVan?.plate || selectedVan?.id || '';
      console.log('Selected Van:', { id: entityFilter, name: selectedName });
    } else if (typeFilter === 'ba') {
      const selectedBA = (users || []).find(u => u.id === entityFilter);
      selectedName = selectedBA?.name || selectedBA?.id || '';
      console.log('Selected BA:', { id: entityFilter, name: selectedName });
    } else if (typeFilter === 'sso') {
      const selectedSSO = (users || []).find(u => u.id === entityFilter);
      selectedName = selectedSSO?.name || selectedSSO?.id || '';
      console.log('Selected SSO:', { id: entityFilter, name: selectedName });
    }
  }, [typeFilter, entityFilter, vans, users]);

  // Reset page to 0 whenever filters change
  useEffect(() => {
    setPage(0);
  }, [filteredMergedRows.length, rowsPerPage]);

  // Export to Excel with summary and grouped sheets
  const handleExportExcelAdvanced = async () => {
    const lightColors = [
      'E3F2FD', 'F1F8E9', 'FFF8E1', 'FCE4EC',
      'E8EAF6', 'E0F7FA', 'FFF3E0', 'F9FBE7',
      'EDE7F6', 'F3E5F5'
    ];
    const workbook = new ExcelJS.Workbook();
    workbook.creator = 'OSEO_DMS';
    workbook.created = new Date();

    // Helper to get name for filter
    let filterName = '';
    if (typeFilter && entityFilter) {
      if (typeFilter === 'van') {
        const selectedVan = (vans || []).find(v => v.id === entityFilter);
        filterName = selectedVan?.plate || selectedVan?.id || '';
      } else if (typeFilter === 'ba') {
        const selectedBA = (users || []).find(u => u.id === entityFilter);
        filterName = selectedBA?.name || selectedBA?.id || '';
      } else if (typeFilter === 'sso') {
        const selectedSSO = (users || []).find(u => u.id === entityFilter);
        filterName = selectedSSO?.name || selectedSSO?.id || '';
      }
    }
    // Helper to get date range string
    let dateRange = '';
    if (startDate || endDate) {
      const fmt = d => d ? (d.toISOString ? d.toISOString().slice(0,10) : String(d).slice(0,10)) : '';
      dateRange = `_${fmt(startDate)}-${fmt(endDate)}`;
    }
    // Group by van
    const vansToExport = (typeFilter === 'van' && entityFilter)
      ? vans.filter(v => v.id === entityFilter)
      : vans;
    // Build a summary for all vans
    const summarySheet = workbook.addWorksheet('Summary', {
      properties: { defaultRowHeight: 20 },
      pageSetup: { orientation: 'landscape', fitToWidth: 1 }
    });
    summarySheet.mergeCells('A1:G1');
    const headerCell = summarySheet.getCell('A1');
    headerCell.value = `Performance Summary`;
    headerCell.font = { name: 'Times New Roman', size: 16, bold: true };
    headerCell.alignment = { horizontal: 'left', vertical: 'middle' };
    headerCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE3F2FD' } };
    summarySheet.addRow([]); // Blank row
    const tableHeader = [
      'Van', 'Category', 'Name', 'Total Transferred', 'Activated', 'Quality', 'Not Quality', 'Inactive'
    ];
    summarySheet.addRow(tableHeader);
    const tableHeaderRow = summarySheet.getRow(3);
    tableHeaderRow.font = { name: 'Times New Roman', size: 12, bold: true };
    tableHeaderRow.alignment = { horizontal: 'left', vertical: 'middle' };
    tableHeaderRow.eachCell(cell => {
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF90CAF9' } };
      cell.border = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };
    });
    let grandTotals = { transferred: 0, activated: 0, quality: 0, notQuality: 0, inactive: 0 };
    for (const van of vansToExport) {
      const vanPlate = van.plate || van.id;
      // Main (van itself)
      const mainRows = filteredMergedRows.filter(row => row.recipientId === van.id);
      const basList = (van.bas || []).map(baId => users.find(u => u.id === baId)).filter(Boolean);
      const ssoList = (van.ssos || []).map(ssoId => users.find(u => u.id === ssoId)).filter(Boolean);
      // BA and SSO rows
      const baRows = basList.map(ba => ({
        ba,
        rows: filteredMergedRows.filter(row => row.recipientId === ba.id)
      }));
      const ssoRows = ssoList.map(sso => ({
        sso,
        rows: filteredMergedRows.filter(row => row.recipientId === sso.id)
      }));
      // For summary
      const allRows = [
        { category: 'Main', name: vanPlate, rows: mainRows },
        ...baRows.map(b => ({ category: 'BAS', name: b.ba.name || b.ba.id, rows: b.rows })),
        ...ssoRows.map(s => ({ category: 'SSO', name: s.sso.name || s.sso.id, rows: s.rows }))
      ];
      for (const group of allRows) {
        const quality = group.rows.filter(s => getStatus(s) === 'quality').length;
        const notQuality = group.rows.filter(s => getStatus(s) === 'not_quality').length;
        const inactive = group.rows.filter(s => s.status === 'inactive').length;
        const activated = quality + notQuality;
        const transferred = group.rows.length;
        grandTotals.transferred += transferred;
        grandTotals.activated += activated;
        grandTotals.quality += quality;
        grandTotals.notQuality += notQuality;
        grandTotals.inactive += inactive;
        const dataRow = summarySheet.addRow([
          vanPlate,
          group.category,
          group.name,
          transferred,
          activated,
          quality,
          notQuality,
          inactive
        ]);
        dataRow.font = { name: 'Times New Roman', size: 11 };
        dataRow.alignment = { horizontal: 'left', vertical: 'middle' };
        dataRow.eachCell(cell => {
          cell.border = { top: { style: 'hair' }, left: { style: 'hair' }, bottom: { style: 'hair' }, right: { style: 'hair' } };
        });
      }
      // --- Van Worksheet ---
      const sheetName = vanPlate.length > 31 ? vanPlate.slice(0, 31) : vanPlate;
      const sheet = workbook.addWorksheet(sheetName, {
        properties: { defaultRowHeight: 18 },
        pageSetup: { orientation: 'landscape', fitToWidth: 1 }
      });
      // Summary table at top
      sheet.addRow([`${vanPlate} Performance Summary`]);
      sheet.mergeCells('A1:H1');
      const summaryHeader = sheet.getCell('A1');
      summaryHeader.font = { name: 'Times New Roman', size: 16, bold: true };
      summaryHeader.alignment = { horizontal: 'left', vertical: 'middle' };
      summaryHeader.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE3F2FD' } };
      sheet.addRow([]);
      sheet.addRow(['Category', 'Name', 'Total Transferred', 'Activated', 'Quality', 'Not Quality', 'Inactive']);
      const summaryTableRow = sheet.getRow(3);
      summaryTableRow.font = { name: 'Times New Roman', size: 12, bold: true };
      summaryTableRow.alignment = { horizontal: 'left', vertical: 'middle' };
      summaryTableRow.eachCell(cell => {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF90CAF9' } };
        cell.border = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };
      });
      let rowIdx = 4;
      for (const group of allRows) {
        const quality = group.rows.filter(s => getStatus(s) === 'quality').length;
        const notQuality = group.rows.filter(s => getStatus(s) === 'not_quality').length;
        const inactive = group.rows.filter(s => s.status === 'inactive').length;
        const activated = quality + notQuality;
        const transferred = group.rows.length;
        const dataRow = sheet.addRow([
          group.category,
          group.name,
          transferred,
          activated,
          quality,
          notQuality,
          inactive
        ]);
        dataRow.font = { name: 'Times New Roman', size: 11 };
        dataRow.alignment = { horizontal: 'left', vertical: 'middle' };
        dataRow.eachCell(cell => {
          cell.border = { top: { style: 'hair' }, left: { style: 'hair' }, bottom: { style: 'hair' }, right: { style: 'hair' } };
        });
        rowIdx++;
      }
      sheet.addRow([]); rowIdx++;
      // --- Main, BAS, SSO sections ---
      for (const group of allRows) {
        // Section title
        sheet.addRow([`${group.category}: ${group.name} — Total SIMs: ${group.rows.length}`]);
        sheet.mergeCells(`A${rowIdx + 1}:I${rowIdx + 1}`);
        const sectionTitle = sheet.getCell(`A${rowIdx + 1}`);
        sectionTitle.font = { name: 'Times New Roman', size: 14, bold: true };
        sectionTitle.alignment = { horizontal: 'center', vertical: 'middle' };
        sectionTitle.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: lightColors[rowIdx % lightColors.length] } };
        rowIdx++;
        // Header
        sheet.addRow([
          'Serial Number', 'Recipient Type', 'Transferred To', 'Top‑Up Amount', 'Usage', 'Status', 'Transferred By', 'Transferred Date', 'ID Date'
        ]);
        const headerRow = sheet.getRow(rowIdx + 1);
        headerRow.font = { name: 'Times New Roman', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
        headerRow.alignment = { horizontal: 'center', vertical: 'middle' };
        headerRow.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF00FF00' } };
        headerRow.eachCell(cell => {
          cell.border = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };
        });
        sheet.autoFilter = {
          from: { row: rowIdx + 1, column: 1 },
          to:   { row: rowIdx + 1, column: 9 }
        };
        rowIdx++;
        // Data rows
        group.rows.forEach((sim, idx2) => {
          let excelDate = '';
          if (sim.transferredAt) {
            let d = sim.transferredAt;
            if (typeof d === 'string' || typeof d === 'number') {
              d = new Date(d);
            } else if (d && d.toDate) {
              d = d.toDate();
            }
            if (!isNaN(d)) {
              excelDate = d;
            }
          }
          const dataRow = sheet.addRow([
            sim['Sim Serial Number'],
            sim.recipientType,
            sim.recipientName,
            sim['Top Up Amount'],
            sim['Cumulative Usage'],
            getStatus(sim),
            sim.from,
            excelDate || '',
            sim['ID Date']
          ]);
          dataRow.font = { name: 'Times New Roman', size: 10 };
          dataRow.eachCell((cell, colIdx) => {
            cell.border = {
              top:    { style: 'hair' },
              left:   { style: 'hair' },
              bottom: { style: 'hair' },
              right:  { style: 'hair' }
            };
            if (colIdx === 8 && excelDate) {
              cell.numFmt = 'yyyy-mm-dd hh:mm';
              cell.alignment = { horizontal: 'left', vertical: 'middle' };
            }
          });
          if (idx2 % 2 === 0) {
            dataRow.fill = {
              type: 'pattern',
              pattern: 'solid',
              fgColor: { argb: 'FFF9F9F9' }
            };
          }
          rowIdx++;
        });
        sheet.addRow([]); rowIdx++;
      }
      // Adjust column widths
      sheet.columns.forEach((col, idx) => {
        col.width = [22, 18, 20, 15, 12, 14, 18, 20, 15][idx] || 15;
      });
    }
    // Grand total row
    const grandTotalRow = summarySheet.addRow([
      'Grand Total', '', '', grandTotals.transferred, grandTotals.activated, grandTotals.quality, grandTotals.notQuality, grandTotals.inactive
    ]);
    grandTotalRow.font = { name: 'Times New Roman', size: 12, bold: true };
    grandTotalRow.alignment = { horizontal: 'left', vertical: 'middle' };
    grandTotalRow.eachCell(cell => {
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF9C4' } };
      cell.border = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };
    });
    summarySheet.addRow([]); // Blank row
    // Footer
    const footerRowNum = summarySheet.lastRow.number + 1;
    summarySheet.mergeCells(`A${footerRowNum}:H${footerRowNum}`);
    const footerCell = summarySheet.getCell(`A${footerRowNum}`);
    footerCell.value = `Generated at: ${new Date().toLocaleString()} | OSEO Communication Limited`;
    footerCell.font = { name: 'Times New Roman', size: 10, italic: true, color: { argb: 'FF666666' } };
    footerCell.alignment = { horizontal: 'left', vertical: 'middle' };
    footerCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8F9FA' } };
    summarySheet.columns.forEach((col, idx) => {
      col.width = [22, 18, 20, 15, 12, 14, 18, 20][idx] || 15;
    });
    // Save file
    const pad = n => n.toString().padStart(2, '0');
    const now = new Date();
    const ts = [
      now.getFullYear(),
      pad(now.getMonth() + 1),
      pad(now.getDate())
    ].join('') + '_' + [
      pad(now.getHours()),
      pad(now.getMinutes()),
      pad(now.getSeconds())
    ].join('');
    const filename = `${filterName ? filterName + '_' : 'lineactivation_'}${ts}${dateRange}.xlsx`;
    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    saveAs(blob, filename);
  };

  return (
    <div className="p-8 max-w-7xl mx-auto">
      <div className="flex flex-col md:flex-row md:items-center md:justify-between mb-6 gap-4">
        <h2 className="text-3xl font-bold">Details for {fileName}</h2>
        <div className="flex gap-2 flex-wrap">
          <button
            onClick={handleValidate}
            className={`bg-green-600 hover:bg-green-700 text-white font-semibold py-2 px-6 rounded shadow flex items-center gap-2 ${validating || loading ? 'opacity-60 cursor-not-allowed' : ''}`}
            disabled={validating || loading}
          >
            {validating ? <span className="w-4 h-4 border-2 border-white border-t-transparent rounded-full animate-spin"></span> : null}
            Validate
          </button>
          <button
            className={`bg-blue-600 hover:bg-blue-700 text-white font-semibold py-2 px-4 rounded shadow flex items-center gap-2 ${loading ? 'opacity-60 cursor-not-allowed' : ''}`}
            onClick={handleExportExcel}
            disabled={loading}
          >
            <svg className="w-4 h-4" fill="none" stroke="currentColor" strokeWidth="2" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" d="M12 4v16m8-8H4" /></svg>
            Export Excel
          </button>
          <button
            className={`bg-red-600 hover:bg-red-700 text-white font-semibold py-2 px-4 rounded shadow flex items-center gap-2 ${loading ? 'opacity-60 cursor-not-allowed' : ''}`}
            onClick={handleExportPDF}
            disabled={loading}
          >
            <svg className="w-4 h-4" fill="none" stroke="currentColor" strokeWidth="2" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" d="M12 4v16m8-8H4" /></svg>
            Export PDF
          </button>
          <button
            className={`bg-purple-600 hover:bg-purple-700 text-white font-semibold py-2 px-4 rounded shadow flex items-center gap-2 ${savingReport || loading ? 'opacity-60 cursor-not-allowed' : ''}`}
            onClick={handleSaveReport}
            disabled={savingReport || loading}
          >
            {savingReport ? <span className="w-4 h-4 border-2 border-white border-t-transparent rounded-full animate-spin"></span> : null}
            Save Report
          </button>
          <button
            className="bg-green-600 hover:bg-green-700 text-white font-semibold py-2 px-4 rounded shadow"
            onClick={handleExportExcelAdvanced}
          >
            Export to Excel
          </button>
        </div>
      </div>
      <button
        onClick={onBack}
        className={`text-orange-600 hover:underline mb-6 ${loading ? 'opacity-60 cursor-not-allowed' : ''}`}
        disabled={loading}
      >
        &larr; Back to Files
      </button>
      <div className="mb-4 flex flex-wrap items-center gap-4">
        <input
          type="text"
          placeholder="Search..."
          value={searchTerm}
          onChange={handleSearch}
          className="px-4 py-2 border rounded-lg w-64"
        />
        <div className="text-gray-600">
          <FaSearch />
        </div>
        <select value={statusFilter} onChange={e => setStatusFilter(e.target.value)} className="border rounded-lg px-3 py-2">
          <option value="">All Status</option>
          <option value="quality">Quality</option>
          <option value="not_quality">Not Quality</option>
        </select>
        {/* Type filter */}
        <select value={typeFilter} onChange={e => { setTypeFilter(e.target.value); setEntityFilter(''); }} className="border rounded-lg px-3 py-2">
          <option value="">All Types</option>
          <option value="van">Van</option>
          <option value="ba">BA</option>
          <option value="sso">SSO</option>
          <option value="no_match">No Match</option>
        </select>
        {/* Entity filter, shown only if typeFilter is selected */}
        {typeFilter === 'van' && (
          <select value={entityFilter} onChange={e => setEntityFilter(e.target.value)} className="border rounded-lg px-3 py-2">
            <option value="">All Vans</option>
            {(vans || []).map(van => (
              <option key={van.id} value={van.id}>{van.plate || van.id}</option>
            ))}
          </select>
        )}
        {typeFilter === 'ba' && (
          <select value={entityFilter} onChange={e => setEntityFilter(e.target.value)} className="border rounded-lg px-3 py-2">
            <option value="">All BAs</option>
            {(users || []).filter(u => u.role === 'bas').map(ba => (
              <option key={ba.id} value={ba.id}>{ba.name || ba.id}</option>
            ))}
          </select>
        )}
        {typeFilter === 'sso' && (
          <select value={entityFilter} onChange={e => setEntityFilter(e.target.value)} className="border rounded-lg px-3 py-2">
            <option value="">All SSOs</option>
            {(users || []).filter(u => u.role === 'sso').map(sso => (
              <option key={sso.id} value={sso.id}>{sso.name || sso.id}</option>
            ))}
          </select>
        )}
        <div className="flex items-center gap-2">
          <span>Activation Date:</span>
          <DatePicker
            selected={startDate}
            onChange={date => setStartDate(date)}
            selectsStart
            startDate={startDate}
            endDate={endDate}
            placeholderText="Start Date"
            className="border rounded px-2 py-1"
          />
          <span>-</span>
          <DatePicker
            selected={endDate}
            onChange={date => setEndDate(date)}
            selectsEnd
            startDate={startDate}
            endDate={endDate}
            minDate={startDate}
            placeholderText="End Date"
            className="border rounded px-2 py-1"
          />
        </div>
      </div>
      <div className="flex gap-6 mb-4">
        <div className="bg-green-100 text-green-800 px-4 py-2 rounded shadow">
          Quality: {filteredMergedRows.filter(row => getStatus(row) === 'quality').length}
        </div>
        <div className="bg-red-100 text-red-800 px-4 py-2 rounded shadow">
          Not Quality: {filteredMergedRows.filter(row => getStatus(row) === 'not_quality').length}
        </div>
        <div className="bg-gray-100 text-gray-800 px-4 py-2 rounded shadow">
          No Match: {noMatchSerials.length}
        </div>
      </div>
      {loading ? (
        <div className="flex justify-center py-20">
          <div className="w-12 h-12 border-4 border-green-600 border-dashed rounded-full animate-spin"></div>
        </div>
      ) : (
        <div className="bg-white shadow rounded-lg overflow-hidden">
          <div className="overflow-x-auto">
            <table className="min-w-full text-sm">
              <thead className="bg-gray-50 sticky top-0 z-10">
                <tr>
                  <th onClick={() => handleSort('ID Date')} className="px-6 py-3 text-left font-bold text-gray-700 uppercase tracking-wider cursor-pointer sticky left-0 bg-gray-50">ID Date <FaSort/></th>
                  <th onClick={() => handleSort('Sim Serial Number')} className="px-6 py-3 text-left font-bold text-gray-700 uppercase tracking-wider cursor-pointer">Sim Serial Number</th>
                  <th onClick={() => handleSort('Top Up Amount')} className="px-6 py-3 text-left font-bold text-gray-700 uppercase tracking-wider cursor-pointer">Top Up Amount</th>
                  <th onClick={() => handleSort('Top Up Date')} className="px-6 py-3 text-left font-bold text-gray-700 uppercase tracking-wider cursor-pointer">Top Up Date</th>
                  <th onClick={() => handleSort('Cumulative Usage')} className="px-6 py-3 text-left font-bold text-gray-700 uppercase tracking-wider cursor-pointer">Cumulative Usage</th>
                  <th className="px-6 py-3 text-left font-bold text-gray-700 uppercase tracking-wider">Status</th>
                  <th className="px-6 py-3 text-left font-bold text-gray-700 uppercase tracking-wider">Recipient</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-gray-200">
                {paginatedRows.map((row, i) => {
                  const status = getStatus(row);
                  return (
                 <tr key={i} className="hover:bg-gray-50">
                      <td className="px-6 py-4 font-mono">{row['ID Date']}</td>
                 <td className="px-6 py-4">{row['Sim Serial Number']}</td>
                 <td className="px-6 py-4">{row['Top Up Amount']}</td>
                 <td className="px-6 py-4">{row['Top Up Date']}</td>
                 <td className="px-6 py-4">{row['Cumulative Usage']}</td>
                      <td className="px-6 py-4">
                        <span className={`inline-block px-2 py-1 rounded text-xs font-semibold ${status === 'quality' ? 'bg-green-100 text-green-700' : 'bg-red-100 text-red-700'}`}>{status === 'quality' ? 'Quality' : 'Not Quality'}</span>
                      </td>
                      <td className="px-6 py-4">{row.recipientName}</td>
               </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
          <div className="flex items-center justify-between p-4 bg-gray-50 gap-4 flex-wrap">
            <div className="flex items-center gap-2">
              <button
                onClick={() => setPage(page - 1)}
                disabled={page === 0}
                className="text-green-600 hover:underline disabled:opacity-50"
              >
                Previous
              </button>
              <span>Page </span>
              <input
                type="number"
                min={1}
                max={Math.max(1, Math.ceil(filteredMergedRows.length / rowsPerPage))}
                value={page + 1}
                onChange={e => {
                  let val = Number(e.target.value);
                  if (isNaN(val) || val < 1) val = 1;
                  if (val > Math.ceil(filteredMergedRows.length / rowsPerPage)) val = Math.ceil(filteredMergedRows.length / rowsPerPage);
                  setPage(val - 1);
                }}
                className="w-16 border rounded px-2 py-1 text-center"
              />
              <span>of {Math.max(1, Math.ceil(filteredMergedRows.length / rowsPerPage))}</span>
              <button
                onClick={() => setPage(page + 1)}
                disabled={(page + 1) * rowsPerPage >= filteredMergedRows.length}
                className="text-green-600 hover:underline disabled:opacity-50"
              >
                Next
              </button>
            </div>
            <div className="flex items-center gap-2">
              <span>Rows per page:</span>
              <select
                value={rowsPerPage}
                onChange={e => setRowsPerPage(Number(e.target.value))}
                className="border rounded px-2 py-1"
              >
                {[5, 10, 20, 50, 100].map(opt => (
                  <option key={opt} value={opt}>{opt}</option>
                ))}
              </select>
            </div>
          </div>
        </div>
      )}
        <Dialog open={validating} maxWidth="xs" fullWidth>
  <DialogTitle>Updating SIM Classifications</DialogTitle>
  <DialogContent>
    <Box display="flex" flexDirection="column" alignItems="center" py={2}>
      <LinearProgress
        variant={progress.total > 0 ? "determinate" : "indeterminate"}
        value={progress.total > 0 ? (progress.done / progress.total) * 100 : 0}
        sx={{ width: '100%', mb: 2 }}
      />
      <Typography variant="body1" align="center" gutterBottom>
        {progress.total > 0
          ? `Progress: ${progress.done} / ${progress.total}`
          : "Preparing updates..."}
      </Typography>
      <Typography variant="body2" color="textSecondary">
        Please do not close this window until the process is complete.
      </Typography>
    </Box>
  </DialogContent>
</Dialog>
    </div>
  );
};





const gradients = [
  'from-emerald-200 to-white',
  'from-sky-200 to-white',
  'from-pink-200 to-white',
  'from-yellow-200 to-white',
  'from-purple-200 to-white',
  'from-orange-200 to-white',
];

const getFileIcon = (ext) => {
  switch (ext) {
    case 'csv':
      return <FaFileCsv className="text-4xl text-green-600" />;
    case 'xlsx':
    case 'xls':
      return <FaFileExcel className="text-4xl text-green-500" />;
    case 'pdf':
      return <FaFilePdf className="text-4xl text-red-500" />;
    case 'txt':
      return <FaFileAlt className="text-4xl text-gray-500" />;
    default:
      return <FaFile className="text-4xl text-green-500" />;
  }
};

const formatFileSize = (sizeInBytes) => {
  if (sizeInBytes >= 1e12) return (sizeInBytes / 1e12).toFixed(2) + ' TB';
  if (sizeInBytes >= 1e9) return (sizeInBytes / 1e9).toFixed(2) + ' GB';
  if (sizeInBytes >= 1e6) return (sizeInBytes / 1e6).toFixed(2) + ' MB';
  if (sizeInBytes >= 1e3) return (sizeInBytes / 1e3).toFixed(2) + ' KB';
  return sizeInBytes + ' B';
};

const getFilePathFromUrl = (url) => {
  try {
    const decodedUrl = decodeURIComponent(url);
    const match = decodedUrl.match(/\/o\/(.+?)\?/);
    if (match && match[1]) {
      return match[1]; // This is the file path inside Storage
    }
    return null;
  } catch (error) {
    console.error('Error extracting file path:', error);
    return null;
  }
};



const SafaricomDataViewer = () => {
  const [files, setFiles] = useState([]);
  const [loading, setLoading] = useState(true);
  const [selectedFile, setSelectedFile] = useState(null);
  const [selectedFileName, setSelectedFileName] = useState('');
  const [showDetails, setShowDetails] = useState(false);
  const [showAddFile, setShowAddFile] = useState(false);

  // For popover menu
  const [anchorEl, setAnchorEl] = useState(null);
  const [menuFile, setMenuFile] = useState(null);

  useEffect(() => {
    fetchFiles();
  }, []);


  const fetchFiles = () => {
    setLoading(true); // Set loading to true when starting the listener
    const unsubscribe = onSnapshot(
      collection(db, 'safdata_files'), // Listen to real-time updates for the 'safdata_files' collection
      (snapshot) => {
        const docs = snapshot.docs.map(doc => ({
          id: doc.id, // Each document will include the doc ID
          ...doc.data(), // Spread the document data into the object
        }));
  
        setFiles(docs); // Update the state with the new data from the snapshot
        setLoading(false); // Set loading to false after data has been loaded
      },
      (error) => {
        console.error('Error fetching files:', error.message); // Handle any errors
        setLoading(false); // Make sure to set loading to false even if there's an error
      }
    );
  
    // Cleanup the listener when the component is unmounted
    return unsubscribe;
  };
  

  const handleViewDetails = (file) => {
    setSelectedFile(file);
    setSelectedFileName(file.name);
    setShowDetails(true);
  };

  const handleBack = () => {
    setShowDetails(false);
    setSelectedFile(null);
    setSelectedFileName('');
  };

  const handleMenuClick = (event, file) => {
    setAnchorEl(event.currentTarget);
    setMenuFile(file);
  };

  const handleMenuClose = () => {
    setAnchorEl(null);
    setMenuFile(null);
  };

  const handleDeleteFile = async () => {
    if (!menuFile) return;

    const confirmDelete = window.confirm(`Are you sure you want to delete ${menuFile.name}?`);
    if (!confirmDelete) return;

    try {
      // Delete from Firestore
      await deleteDoc(doc(db, 'safdata_files', menuFile.id));

      // Delete from Storage
      const filePath = getFilePathFromUrl(menuFile.url);
      // filePath will be: "safdata_files/example.csv"

      const fileRef = ref(storage, filePath); // You should store storagePath when uploading!
      await deleteObject(fileRef);

      // Update UI
      setFiles(prev => prev.filter(f => f.id !== menuFile.id));
    } catch (error) {
      console.error('Error deleting file:', error);
      alert('Failed to delete file.');
    } finally {
      handleMenuClose();
    }
  };

  if (showDetails && selectedFile) {
    return <FileTable fileUrl={selectedFile.url} fileName={selectedFileName} onBack={handleBack} />;
  }

  if (showAddFile) {
    return <SafaricomUpload onBack={() => setShowAddFile(false)} />;
  }

  return (
    <div className="p-6 max-w-7xl mx-auto">
      <h1 className="text-2xl font-bold mb-6 text-gray-800">Uploaded Safaricom Files</h1>

      <div className="mb-6">
        <button
          className="px-4 py-2 bg-green-600 text-white rounded-lg shadow hover:bg-green-700 transition"
          onClick={() => setShowAddFile(true)}
        >
          Add New File
        </button>
      </div>

      {loading ? (
        <div className="flex justify-center py-20">
          <div className="w-10 h-10 border-4 border-green-600 border-dashed rounded-full animate-spin"></div>
        </div>
      ) : (
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-6">
          {files.map((file, index) => {
            const gradient = gradients[index % gradients.length];
            const ext = file.name.split('.').pop().toLowerCase();

            return (
              <div
                key={file.id}
                className={`relative bg-gradient-to-br ${gradient} shadow-md rounded-2xl p-5 flex flex-col justify-between transition-transform hover:scale-105`}
              >
                {/* More options button */}
                <button
                  onClick={(e) => handleMenuClick(e, file)}
                  className="absolute top-3 right-3 text-gray-700 hover:text-gray-900"
                >
                  <FiMoreVertical size={20} />
                </button>

                <div className="flex items-center gap-3 mb-3">
                  {getFileIcon(ext)}
                  <h2 className="text-lg font-semibold text-gray-700 truncate">{file.name}</h2>
                </div>

                <div className="text-sm text-gray-600 space-y-1">
                  <p>Size: {formatFileSize(Number(file.size))}</p>
                  <p>Type: {file.filetype || ext.toUpperCase()}</p>
                  <p>Uploaded: {new Date(file.uploadDate?.seconds * 1000).toLocaleDateString()}</p>
                </div>

                <div className="mt-4 flex gap-4">
                  <a
                    href={file.url}
                    target="_blank"
                    rel="noopener noreferrer"
                    className="text-orange-700 hover:underline text-sm font-medium"
                  >
                    Download File
                  </a>
                  <button
                    className="text-orange-700 hover:underline text-sm font-medium"
                    onClick={() => handleViewDetails(file)}
                  >
                    View Details
                  </button>
                </div>
              </div>
            );
          })}
        </div>
      )}
   

      {/* Pop Menu */}
      <Menu
        anchorEl={anchorEl}
        open={Boolean(anchorEl)}
        onClose={handleMenuClose}
      >
        <MenuItem onClick={handleDeleteFile}>Delete File</MenuItem>
      </Menu>
    </div>
  );
};


export default SafaricomDataViewer;

