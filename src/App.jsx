import React, { useState } from 'react';
import { jsPDF } from 'jspdf';
import * as XLSX from 'xlsx';
import { Download, FileText, User, BookOpen, GraduationCap, IndianRupee, Calendar, FileSpreadsheet, Trash2, RefreshCw, Search, Filter, ArrowUpDown, Cloud } from 'lucide-react';

// --- Professional SVG Logo Component ---
const MathsyLogoSVG = ({ width = 400, height = 200, textColor = "black" }) => {
  return (
    <svg viewBox="0 0 1000 500" width={width} height={height} xmlns="http://www.w3.org/2000/svg">
      {/* Icons Row */}
      <g transform="translate(50, 50)">
        {/* Divide */}
        <g transform="translate(0, 0)">
          <circle cx="50" cy="50" r="40" fill="#3b82f6" fillOpacity="0.1" stroke="#3b82f6" strokeWidth="8"/>
          <line x1="25" y1="50" x2="75" y2="50" stroke="#3b82f6" strokeWidth="8" strokeLinecap="round"/>
          <circle cx="50" cy="30" r="6" fill="#3b82f6"/>
          <circle cx="50" cy="70" r="6" fill="#3b82f6"/>
        </g>
        {/* Multiply */}
        <g transform="translate(150, 0)">
          <rect x="25" y="25" width="50" height="50" rx="10" fill="#ef4444" fillOpacity="0.1" stroke="#ef4444" strokeWidth="8"/>
          <line x1="35" y1="35" x2="65" y2="65" stroke="#ef4444" strokeWidth="10" strokeLinecap="round"/>
          <line x1="65" y1="35" x2="35" y2="65" stroke="#ef4444" strokeWidth="10" strokeLinecap="round"/>
        </g>
        {/* Plus */}
        <g transform="translate(300, 0)">
          <rect x="25" y="25" width="50" height="50" rx="10" fill="#f59e0b" fillOpacity="0.1" stroke="#f59e0b" strokeWidth="8"/>
          <line x1="50" y1="35" x2="50" y2="65" stroke="#f59e0b" strokeWidth="10" strokeLinecap="round"/>
          <line x1="35" y1="50" x2="65" y2="50" stroke="#f59e0b" strokeWidth="10" strokeLinecap="round"/>
        </g>
        {/* Flask */}
        <g transform="translate(450, 0)">
          <path d="M40 20 L40 40 L25 80 Q20 85 30 85 L70 85 Q80 85 75 80 L60 40 L60 20 Z" fill="#8b5cf6" fillOpacity="0.1" stroke="#8b5cf6" strokeWidth="8" strokeLinejoin="round"/>
          <rect x="40" y="15" width="20" height="5" rx="2" fill="#8b5cf6"/>
          <path d="M30 75 Q50 65 70 75 L68 80 L32 80 Z" fill="#8b5cf6"/>
        </g>
        {/* Microscope */}
        <g transform="translate(600, 0)">
          <path d="M30 85 L70 85 M50 85 L50 75 M50 75 Q75 75 75 40 Q75 10 50 10" fill="none" stroke="#10b981" strokeWidth="8" strokeLinecap="round"/>
          <rect x="35" y="30" width="30" height="10" rx="5" transform="rotate(-45 50 35)" fill="#10b981"/>
          <circle cx="50" cy="75" r="5" fill="#10b981"/>
        </g>
        {/* DNA */}
        <g transform="translate(750, 0)">
          <path d="M30 20 Q50 50 70 80 M30 80 Q50 50 70 20" fill="none" stroke="#2563eb" strokeWidth="8" strokeLinecap="round"/>
          <circle cx="30" cy="20" r="6" fill="#2563eb"/>
          <circle cx="70" cy="20" r="6" fill="#2563eb"/>
          <circle cx="30" cy="80" r="6" fill="#2563eb"/>
          <circle cx="70" cy="80" r="6" fill="#2563eb"/>
        </g>
      </g>

      {/* MATHSY Text */}
      <text x="500" y="300" textAnchor="middle" fontSize="180" fontWeight="900" fontFamily="Arial Black, sans-serif" fill="#FFD700">MATHSY</text>
      
      {/* Subtitle */}
      <text x="500" y="420" textAnchor="middle" fontSize="60" fontWeight="700" fontFamily="Arial, sans-serif" letterSpacing="15" fill={textColor}>MATHS & SCIENCE</text>
    </svg>
  );
};

const formatDate = (dateStr) => {
  if (!dateStr) return '';
  const date = new Date(dateStr);
  if (isNaN(date)) return '';
  
  const day = date.getDate();
  const monthsList = [
    "Jan", "Feb", "Mar", "Apr", "May", "Jun", 
    "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"
  ];
  const month = monthsList[date.getMonth()];
  const year = date.getFullYear();
  
  const suffix = (d) => {
    if (d > 3 && d < 21) return 'th';
    switch (d % 10) {
      case 1:  return "st";
      case 2:  return "nd";
      case 3:  return "rd";
      default: return "th";
    }
  };
  
  return `${day}${suffix(day)} ${month} ${year}`;
};

const drawTextWithSuperscript = (doc, prefix, dateStr, x, y) => {
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(11);
  if (prefix) {
    doc.text(prefix, x, y);
  }
  
  const startX = x + (prefix ? doc.getTextWidth(prefix) + 1 : 0);
  let currentX = startX;
  
  const parts = dateStr.split(' ');
  parts.forEach((part, index) => {
    const match = part.match(/^(\d+)(st|nd|rd|th)$/i);
    if (match) {
      const numPart = match[1];
      const suffixPart = match[2];
      
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(11);
      doc.text(numPart, currentX, y);
      const numWidth = doc.getTextWidth(numPart);
      
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(7);
      doc.text(suffixPart, currentX + numWidth + 0.3, y - 2.5); // raised superscript
      doc.setFontSize(11);
      
      currentX += numWidth + doc.getTextWidth(suffixPart) + 1;
    } else {
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(11);
      doc.text(part, currentX, y);
      currentX += doc.getTextWidth(part) + 1;
    }
    
    if (index < parts.length - 1) {
      currentX += 0.8;
    }
  });
};

function App() {
  const getInitialDates = () => {
    const today = new Date();
    const fromDate = new Date(today.getFullYear(), today.getMonth(), 1);
    const toDate = new Date(today.getFullYear(), today.getMonth() + 1, 0);
    
    const formatDateISO = (d) => {
      const year = d.getFullYear();
      const month = String(d.getMonth() + 1).padStart(2, '0');
      const day = String(d.getDate()).padStart(2, '0');
      return `${year}-${month}-${day}`;
    };
    
    return {
      fromDate: formatDateISO(fromDate),
      toDate: formatDateISO(toDate)
    };
  };

  const initialDates = getInitialDates();

  const [formData, setFormData] = useState({
    studentName: '',
    board: '',
    studentClass: '',
    feesPerMonth: '',
    fromDate: initialDates.fromDate,
    toDate: initialDates.toDate,
    totalFees: '',
    paidFees: '',
  });
  const [isGenerating, setIsGenerating] = useState(false);
  const [cachedLogo, setCachedLogo] = useState(null);
  const [invoices, setInvoices] = useState(() => {
    const saved = localStorage.getItem('mathsy_invoices');
    return saved ? JSON.parse(saved) : [];
  });

  const [searchTerm, setSearchTerm] = useState('');
  const [selectedClass, setSelectedClass] = useState('All');
  const [selectedBoard, setSelectedBoard] = useState('All');
  const [sortBy, setSortBy] = useState('newest');

  // Google Sheets Sync State
  const [sheetSyncUrl, setSheetSyncUrl] = useState(() => localStorage.getItem('mathsy_sheet_sync_url') || '');
  const [syncEnabled, setSyncEnabled] = useState(() => localStorage.getItem('mathsy_sheet_sync_enabled') === 'true');
  const [isSyncing, setIsSyncing] = useState(false);
  const [showSyncSettings, setShowSyncSettings] = useState(false);
  const [isBulkSyncing, setIsBulkSyncing] = useState(false);
  const [bulkSyncStatus, setBulkSyncStatus] = useState('');
  const [sheetViewUrl, setSheetViewUrl] = useState(() => localStorage.getItem('mathsy_sheet_view_url') || '');

  // Pre-generate the high-res logo on mount for instant PDF generation later
  React.useEffect(() => {
    const preCacheLogo = async () => {
      const dataUrl = await getLogoDataURL("black");
      setCachedLogo(dataUrl);
    };
    // Give the DOM a moment to render the hidden SVG
    setTimeout(preCacheLogo, 500);
  }, []);

  const handleChange = (e) => {
    const { name, value } = e.target;
    setFormData(prev => {
      const updated = { ...prev, [name]: value };
      if (name === 'totalFees') {
        updated.paidFees = value;
      }
      return updated;
    });
  };

  const getNumMonths = () => {
    if (!formData.fromDate || !formData.toDate) return 1;
    const from = new Date(formData.fromDate);
    const to = new Date(formData.toDate);
    if (isNaN(from) || isNaN(to) || from > to) return 1;

    // Check for standard full calendar months:
    const isStartOfFromMonth = from.getDate() === 1;
    const lastDayOfToMonth = new Date(to.getFullYear(), to.getMonth() + 1, 0).getDate();
    const isEndOfToMonth = to.getDate() === lastDayOfToMonth;

    if (isStartOfFromMonth && isEndOfToMonth) {
      return (to.getFullYear() - from.getFullYear()) * 12 + (to.getMonth() - from.getMonth()) + 1;
    }

    // Pro-rate based on days
    const oneDay = 24 * 60 * 60 * 1000;
    const diffDays = Math.round((to - from) / oneDay) + 1;
    const monthsFloat = diffDays / 30;

    if (Math.abs(monthsFloat - Math.round(monthsFloat)) < 0.05) {
      return Math.round(monthsFloat);
    }
    return parseFloat(monthsFloat.toFixed(2));
  };

  const getDaysBreakdown = () => {
    if (!formData.fromDate || !formData.toDate) return '';
    const from = new Date(formData.fromDate);
    const to = new Date(formData.toDate);
    if (isNaN(from) || isNaN(to) || from > to) return '';
    
    const oneDay = 24 * 60 * 60 * 1000;
    const diffDays = Math.round((to - from) / oneDay) + 1; // inclusive
    
    if (diffDays === 1) return '1 day';
    return `${diffDays} days`;
  };

  // Auto-calculate Total Fees and Paid Fees when month rate or dates change
  React.useEffect(() => {
    const numMonths = getNumMonths();
    const calculatedTotal = (parseFloat(formData.feesPerMonth) || 0) * numMonths;
    if (calculatedTotal > 0) {
      setFormData(prev => ({
        ...prev,
        totalFees: String(Math.round(calculatedTotal)),
        paidFees: String(Math.round(calculatedTotal))
      }));
    } else {
      setFormData(prev => ({
        ...prev,
        totalFees: '',
        paidFees: ''
      }));
    }
  }, [formData.feesPerMonth, formData.fromDate, formData.toDate]);

  const totalFeesVal = parseFloat(formData.totalFees) || 0;
  const paidFeesVal = parseFloat(formData.paidFees) || 0;
  const pendingFeesVal = totalFeesVal - paidFeesVal;

  const getLogoDataURL = async (textColor = "black") => {
    return new Promise((resolve, reject) => {
      const svgContainer = document.querySelector("#logo-svg-hidden");
      const svg = svgContainer ? svgContainer.querySelector("svg") : null;
      if (!svg) {
        console.error("SVG element not found");
        return resolve(null);
      }
      
      const svgClone = svg.cloneNode(true);
      const textSub = svgClone.querySelector('text:last-child');
      if (textSub) textSub.setAttribute('fill', textColor);

      svgClone.setAttribute("width", "1000");
      svgClone.setAttribute("height", "500");

      const svgString = new XMLSerializer().serializeToString(svgClone);
      const canvas = document.createElement("canvas");
      const ctx = canvas.getContext("2d");
      canvas.width = 1000;
      canvas.height = 500;
      
      const img = new Image();
      const svgBlob = new Blob([svgString], { type: "image/svg+xml;charset=utf-8" });
      const url = URL.createObjectURL(svgBlob);
      
      img.onload = () => {
        ctx.drawImage(img, 0, 0);
        URL.revokeObjectURL(url);
        resolve(canvas.toDataURL("image/png"));
      };
      img.onerror = (err) => {
        console.error("Image load error:", err);
        URL.revokeObjectURL(url);
        resolve(null);
      };
      img.src = url;
    });
  };

  const syncToGoogleSheets = async (invoice) => {
    if (!sheetSyncUrl) return;
    setIsSyncing(true);
    try {
      await fetch(sheetSyncUrl, {
        method: 'POST',
        mode: 'no-cors',
        headers: {
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({
          invoiceNo: invoice['Invoice No'],
          date: invoice['Date'],
          studentName: invoice['Student Name'],
          board: invoice['Board'],
          studentClass: invoice['Class'],
          period: invoice['Period'],
          totalFees: invoice['Total Fees (INR)'],
          paidFees: invoice['Paid Fees (INR)'],
          pendingFees: invoice['Pending Fees (INR)'],
          generatedAt: invoice['Generated At'] || invoice.Date
        })
      });
      console.log('Sync request sent to Google Sheet');
    } catch (err) {
      console.error('Error syncing to Google Sheet:', err);
    } finally {
      setIsSyncing(false);
    }
  };

  const syncAllToGoogleSheets = async () => {
    if (!sheetSyncUrl || invoices.length === 0) return;
    setIsBulkSyncing(true);
    
    // Sync from oldest to newest so they append in correct chronological order
    const invoicesToSync = [...invoices].reverse();
    
    for (let i = 0; i < invoicesToSync.length; i++) {
      const invoice = invoicesToSync[i];
      setBulkSyncStatus(`Syncing ${i + 1}/${invoicesToSync.length}...`);
      
      try {
        await fetch(sheetSyncUrl, {
          method: 'POST',
          mode: 'no-cors',
          headers: {
            'Content-Type': 'application/json',
          },
          body: JSON.stringify({
            invoiceNo: invoice['Invoice No'],
            date: invoice['Date'],
            studentName: invoice['Student Name'],
            board: invoice['Board'],
            studentClass: invoice['Class'],
            period: invoice['Period'],
            totalFees: invoice['Total Fees (INR)'],
            paidFees: invoice['Paid Fees (INR)'],
            pendingFees: invoice['Pending Fees (INR)'],
            generatedAt: invoice['Generated At'] || invoice.Date
          })
        });
        // Introduce a tiny delay between requests to prevent hitting rate limits
        await new Promise(resolve => setTimeout(resolve, 300));
      } catch (err) {
        console.error('Error syncing invoice:', invoice['Invoice No'], err);
      }
    }
    
    setBulkSyncStatus('All synced successfully!');
    setTimeout(() => {
      setIsBulkSyncing(false);
      setBulkSyncStatus('');
    }, 3000);
  };

  const generatePDF = async (customData = null) => {
    const dataToUse = customData || formData;
    if (!dataToUse.studentName || !dataToUse.feesPerMonth) {
      alert('Please fill in the required fields (Student Name and Fees)');
      return;
    }

    setIsGenerating(true);
    try {
      const doc = new jsPDF({
        orientation: 'p',
        unit: 'mm',
        format: 'a4',
      });

      const logoDataURL = cachedLogo || await getLogoDataURL("black");
      if (!logoDataURL) throw new Error("Could not process logo");

      const pageWidth = doc.internal.pageSize.getWidth();
      const pageHeight = doc.internal.pageSize.getHeight();

      // 1. Watermark
      doc.saveGraphicsState();
      const gState = new doc.GState({ opacity: 0.15 });
      doc.setGState(gState); 
      const watermarkWidth = 140; 
      const watermarkHeight = 70;
      const angle = (40 * Math.PI) / 180;
      const pivotX = (watermarkWidth / 2) * Math.cos(angle) - (watermarkHeight / 2) * Math.sin(angle);
      const pivotY = (watermarkWidth / 2) * Math.sin(angle) + (watermarkHeight / 2) * Math.cos(angle);
      
      doc.addImage(logoDataURL, 'PNG', (pageWidth / 2) - pivotX, (pageHeight / 2) - pivotY, watermarkWidth, watermarkHeight, undefined, 'FAST', 40);
      doc.restoreGraphicsState();

      // 2. Logo
      const logoWidth = 45;
      const logoHeight = 22.5;
      doc.addImage(logoDataURL, 'PNG', pageWidth - logoWidth - 15, 12, logoWidth, logoHeight);

      // 3. Header
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(24);
      doc.setTextColor(245, 158, 11);
      doc.text('INVOICE', 20, 30);

      doc.setFontSize(10);
      doc.setTextColor(100);
      doc.setFont('helvetica', 'normal');
      doc.text('Mathsy-IITian Institute', 20, 38);
      
      const invoiceDate = customData && customData.Date ? customData.Date : new Date().toLocaleDateString();
      const invoiceNo = customData && customData['Invoice No'] ? customData['Invoice No'] : 'MATH-' + Math.floor(1000 + Math.random() * 9000);
      
      doc.text('Date: ' + invoiceDate, 20, 43);
      doc.text('Invoice No: ' + invoiceNo, 20, 48);

      doc.setDrawColor(245, 158, 11);
      doc.setLineWidth(0.5);
      doc.line(20, 60, pageWidth - 20, 60);

      // 4. Details
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(12);
      doc.setTextColor(0);
      doc.text('Student Details', 20, 75);

      doc.setFont('helvetica', 'normal');
      doc.setFontSize(11);
      doc.text('Name:', 20, 85);
      doc.text(dataToUse.studentName, 60, 85);
      
      doc.text('Board:', 20, 95);
      doc.text(dataToUse.board || 'N/A', 60, 95);

      doc.text('Class:', 20, 105);
      const classStr = (dataToUse.studentClass || 'N/A').trim();
      const match = classStr.match(/^(\d+)(st|nd|rd|th)$/i);
      if (match) {
        const numPart = match[1];
        const suffixPart = match[2];
        const numWidth = doc.getTextWidth(numPart);
        
        doc.text(numPart, 60, 105);
        doc.setFontSize(7);
        doc.text(suffixPart, 60 + numWidth + 0.5, 103);
        doc.setFontSize(11);
      } else {
        doc.text(classStr, 60, 105);
      }

      doc.text('Payment for:', 20, 115);
      const formattedFrom = formatDate(dataToUse.fromDate);
      const formattedTo = formatDate(dataToUse.toDate);
      const dateRangeStr = formattedFrom === formattedTo ? formattedFrom : `${formattedFrom} to ${formattedTo}`;
      drawTextWithSuperscript(doc, '', dateRangeStr, 60, 115);
      doc.setFont('helvetica', 'normal');

      // 5. Amount Table
      doc.setFillColor(245, 158, 11);
      doc.rect(20, 125, pageWidth - 40, 10, 'F');
      doc.setTextColor(0);
      doc.setFont('helvetica', 'bold');
      doc.text('Description', 25, 131.5);
      doc.text('Amount (INR)', pageWidth - 25, 131.5, { align: 'right' });

      doc.setFont('helvetica', 'normal');
      doc.setTextColor(0);
      
      const getMonthsForDates = (fromStr, toStr) => {
        if (!fromStr || !toStr) return 1;
        const from = new Date(fromStr);
        const to = new Date(toStr);
        if (isNaN(from) || isNaN(to) || from > to) return 1;

        const isStartOfFromMonth = from.getDate() === 1;
        const lastDayOfToMonth = new Date(to.getFullYear(), to.getMonth() + 1, 0).getDate();
        const isEndOfToMonth = to.getDate() === lastDayOfToMonth;

        if (isStartOfFromMonth && isEndOfToMonth) {
          return (to.getFullYear() - from.getFullYear()) * 12 + (to.getMonth() - from.getMonth()) + 1;
        }

        const oneDay = 24 * 60 * 60 * 1000;
        const diffDays = Math.round((to - from) / oneDay) + 1;
        const monthsFloat = diffDays / 30;

        if (Math.abs(monthsFloat - Math.round(monthsFloat)) < 0.05) {
          return Math.round(monthsFloat);
        }
        return parseFloat(monthsFloat.toFixed(2));
      };

      const numMonths = getMonthsForDates(dataToUse.fromDate, dataToUse.toDate);
      const amountForData = (parseFloat(dataToUse.feesPerMonth) || 0) * numMonths;

      const parsedTotal = parseFloat(dataToUse.totalFees);
      const totalFeesVal = !isNaN(parsedTotal) ? parsedTotal : (amountForData || 0);

      const parsedPaid = parseFloat(dataToUse.paidFees);
      const paidFeesVal = !isNaN(parsedPaid) ? parsedPaid : totalFeesVal;

      const pendingFeesVal = totalFeesVal - paidFeesVal;

      const description = numMonths === 1 
        ? `Tuition Fees for ${dateRangeStr}` 
        : `Tuition Fees for ${numMonths} months (${dateRangeStr}) @ Rs. ${dataToUse.feesPerMonth}/mo`;
      
      doc.text(description, 25, 145);
      doc.text('Rs. ' + totalFeesVal.toFixed(2), pageWidth - 25, 145, { align: 'right' });

      doc.line(20, 150, pageWidth - 20, 150);

      doc.setFont('helvetica', 'normal');
      doc.setFontSize(10);
      doc.text('Total Period Fees:', pageWidth - 90, 158);
      doc.text('Rs. ' + totalFeesVal.toFixed(2), pageWidth - 25, 158, { align: 'right' });

      doc.text('Amount Paid:', pageWidth - 90, 165);
      doc.text('Rs. ' + paidFeesVal.toFixed(2), pageWidth - 25, 165, { align: 'right' });

      doc.setDrawColor(200);
      doc.setLineWidth(0.2);
      doc.line(pageWidth - 90, 170, pageWidth - 20, 170);

      doc.setFont('helvetica', 'bold');
      doc.setFontSize(11);
      if (pendingFeesVal > 0) {
        doc.setTextColor(220, 38, 38); // Red
      } else {
        doc.setTextColor(16, 185, 129); // Green
      }
      doc.text('Pending Balance:', pageWidth - 90, 176);
      doc.text('Rs. ' + pendingFeesVal.toFixed(2), pageWidth - 25, 176, { align: 'right' });

      doc.setTextColor(0); // Reset text color

      // 6. Signature
      const sigY = pageHeight - 55;
      const sigWidth = 60;
      const sigHeight = 25;
      const sigX = pageWidth - sigWidth - 20;

      doc.setDrawColor(245, 158, 11); 
      doc.setLineWidth(0.8);
      doc.rect(sigX, sigY, sigWidth, sigHeight);
      doc.setFontSize(8);
      doc.setFont('helvetica', 'bold');
      doc.setTextColor(245, 158, 11);
      doc.text('OFFICIAL RECEIPT', sigX + (sigWidth / 2), sigY + 5, { align: 'center' });
      doc.setDrawColor(200);
      doc.setLineWidth(0.1);
      doc.line(sigX + 10, sigY + 15, sigX + sigWidth - 10, sigY + 15);
      doc.setTextColor(0);
      doc.setFontSize(9);
      doc.text('Authorized by Mathsy', sigX + (sigWidth / 2), sigY + 20, { align: 'center' });
      doc.setFontSize(7);
      doc.text('Mathsy-IITian Institute', sigX + (sigWidth / 2), sigY + 10, { align: 'center' });

      // 7. Footer
      doc.setFontSize(10);
      doc.setTextColor(150);
      doc.setFont('helvetica', 'italic');
      const footerText = 'Thank you for choosing Mathsy-IITian Institute!';
      doc.text(footerText, (pageWidth - doc.getTextWidth(footerText)) / 2, pageHeight - 20);

      doc.save(`Invoice_${dataToUse.studentName.replace(/\s+/g, '_')}_${dataToUse.fromDate}.pdf`);

      if (!customData) {
        const newInvoice = {
          'Invoice No': invoiceNo,
          'Date': invoiceDate,
          'Student Name': dataToUse.studentName,
          'Board': dataToUse.board || 'N/A',
          'Class': dataToUse.studentClass || 'N/A',
          'Period': dataToUse.fromDate === dataToUse.toDate ? formatDate(dataToUse.fromDate) : `${formatDate(dataToUse.fromDate)} - ${formatDate(dataToUse.toDate)}`,
          'Total Fees (INR)': totalFeesVal,
          'Paid Fees (INR)': paidFeesVal,
          'Pending Fees (INR)': pendingFeesVal,
          'Amount (INR)': paidFeesVal,
          'Generated At': new Date().toLocaleString(),
          'rawFormData': {
            studentName: dataToUse.studentName,
            board: dataToUse.board,
            studentClass: dataToUse.studentClass,
            feesPerMonth: dataToUse.feesPerMonth,
            fromDate: dataToUse.fromDate,
            toDate: dataToUse.toDate,
            totalFees: String(totalFeesVal),
            paidFees: String(paidFeesVal)
          }
        };
        
        const updatedInvoices = [newInvoice, ...invoices];
        setInvoices(updatedInvoices);
        localStorage.setItem('mathsy_invoices', JSON.stringify(updatedInvoices));

        // Auto-sync if enabled
        if (syncEnabled && sheetSyncUrl) {
          syncToGoogleSheets(newInvoice);
        }
      }

    } catch (error) {
      console.error('Error:', error);
      alert('Failed to generate PDF.');
    } finally {
      setIsGenerating(false);
    }
  };

  const downloadExcel = () => {
    if (invoices.length === 0) {
      alert("No invoices found to export.");
      return;
    }
    const ws = XLSX.utils.json_to_sheet(invoices);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Invoices Ledger");
    XLSX.writeFile(wb, `Mathsy_Invoices_Ledger_${new Date().toISOString().split('T')[0]}.xlsx`);
  };

  const clearLedger = () => {
    if (window.confirm("Are you sure you want to clear the entire invoice history? This cannot be undone.")) {
      setInvoices([]);
      localStorage.removeItem('mathsy_invoices');
    }
  };

  const deleteInvoice = (indexToDelete) => {
    if (window.confirm("Are you sure you want to delete this receipt record?")) {
      const updated = invoices.filter((_, idx) => idx !== indexToDelete);
      setInvoices(updated);
      localStorage.setItem('mathsy_invoices', JSON.stringify(updated));
    }
  };

  const uniqueClasses = Array.from(new Set(invoices.map(inv => inv.Class).filter(c => c && c !== 'N/A')));
  const uniqueBoards = Array.from(new Set(invoices.map(inv => inv.Board).filter(b => b && b !== 'N/A')));

  const filteredAndSortedInvoices = invoices
    .filter(inv => {
      const name = inv['Student Name'] || '';
      const invoiceNo = inv['Invoice No'] || '';
      const matchesSearch = name.toLowerCase().includes(searchTerm.toLowerCase()) ||
                            invoiceNo.toLowerCase().includes(searchTerm.toLowerCase());
      
      const matchesClass = selectedClass === 'All' || inv.Class === selectedClass;
      const matchesBoard = selectedBoard === 'All' || inv.Board === selectedBoard;
      
      return matchesSearch && matchesClass && matchesBoard;
    })
    .sort((a, b) => {
      if (sortBy === 'newest') {
        const timeA = new Date(a['Generated At'] || a.Date).getTime();
        const timeB = new Date(b['Generated At'] || b.Date).getTime();
        return timeB - timeA;
      }
      if (sortBy === 'oldest') {
        const timeA = new Date(a['Generated At'] || a.Date).getTime();
        const timeB = new Date(b['Generated At'] || b.Date).getTime();
        return timeA - timeB;
      }
      if (sortBy === 'amount-high') {
        return (b['Amount (INR)'] || 0) - (a['Amount (INR)'] || 0);
      }
      if (sortBy === 'amount-low') {
        return (a['Amount (INR)'] || 0) - (b['Amount (INR)'] || 0);
      }
      if (sortBy === 'name-asc') {
        return (a['Student Name'] || '').localeCompare(b['Student Name'] || '');
      }
      return 0;
    });

  return (
    <div className="container">
      <div style={{ position: 'absolute', top: '-2000px', left: '-2000px' }}>
        <div id="logo-svg-hidden"><MathsyLogoSVG /></div>
      </div>

      <div className="main-layout">
        {/* Left Column: Form Card */}
        <div className="card form-card">
          <div className="header">
            <div style={{ display: 'flex', justifyContent: 'center', marginBottom: '1rem' }}>
              <MathsyLogoSVG width={180} height={90} />
            </div>
            <h1>Invoice Generator</h1>
            <p>Create professional invoices for students instantly.</p>
          </div>

          <form onSubmit={(e) => { e.preventDefault(); generatePDF(); }}>
            <div className="form-group">
              <label><User size={12} style={{marginRight: 4}} /> Student Name</label>
              <input type="text" name="studentName" placeholder="Enter student's full name" value={formData.studentName} onChange={handleChange} required />
            </div>

            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '1rem' }}>
              <div className="form-group">
                <label><BookOpen size={12} style={{marginRight: 4}} /> Board</label>
                <input type="text" name="board" placeholder="e.g. CBSE, ICSE" value={formData.board} onChange={handleChange} />
              </div>
              <div className="form-group">
                <label><GraduationCap size={12} style={{marginRight: 4}} /> Class</label>
                <input type="text" name="studentClass" placeholder="e.g. 10th" value={formData.studentClass} onChange={handleChange} />
              </div>
            </div>

            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '1rem' }}>
              <div className="form-group">
                <label><Calendar size={12} style={{marginRight: 4}} /> From Date</label>
                <input 
                  type="date" 
                  name="fromDate" 
                  value={formData.fromDate} 
                  onChange={handleChange} 
                  required 
                />
              </div>
              <div className="form-group">
                <label><Calendar size={12} style={{marginRight: 4}} /> To Date</label>
                <input 
                  type="date" 
                  name="toDate" 
                  value={formData.toDate} 
                  onChange={handleChange} 
                  required 
                />
              </div>
            </div>

            <div className="form-group">
              <label><IndianRupee size={12} style={{marginRight: 4}} /> Fees for one month</label>
              <input type="number" name="feesPerMonth" placeholder="e.g. 2000" value={formData.feesPerMonth} onChange={handleChange} required />
            </div>

            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '1rem', marginBottom: '1.25rem' }}>
              <div className="form-group" style={{ marginBottom: 0 }}>
                <label><IndianRupee size={12} style={{marginRight: 4}} /> Total Fees</label>
                <input 
                  type="number" 
                  name="totalFees" 
                  placeholder="Total amount due" 
                  value={formData.totalFees} 
                  onChange={handleChange} 
                  required 
                />
              </div>
              <div className="form-group" style={{ marginBottom: 0 }}>
                <label><IndianRupee size={12} style={{marginRight: 4}} /> Paid Fees</label>
                <input 
                  type="number" 
                  name="paidFees" 
                  placeholder="Amount paid" 
                  value={formData.paidFees} 
                  onChange={handleChange} 
                  required 
                />
              </div>
            </div>

            {totalFeesVal > 0 && (
              <div style={{ 
                marginBottom: '1.5rem', 
                padding: '1.25rem', 
                background: 'rgba(255, 255, 255, 0.03)', 
                border: '1px solid var(--glass-border)', 
                borderRadius: '16px',
                display: 'flex',
                flexDirection: 'column',
                gap: '0.65rem'
              }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                  <span style={{ fontSize: '0.85rem', color: 'var(--text-muted)' }}>
                    Total for <strong>{getNumMonths()} {getNumMonths() === 1 ? 'month' : 'months'}</strong> ({getDaysBreakdown()}):
                  </span>
                  <span style={{ fontSize: '1rem', fontWeight: '700', color: 'var(--text)' }}>Rs. {totalFeesVal}</span>
                </div>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                  <span style={{ fontSize: '0.85rem', color: 'var(--text-muted)' }}>Amount Paid:</span>
                  <span style={{ fontSize: '1rem', fontWeight: '700', color: '#10b981' }}>Rs. {paidFeesVal}</span>
                </div>
                <div style={{ height: '1px', background: 'var(--glass-border)', margin: '0.15rem 0' }}></div>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                  <span style={{ fontSize: '0.9rem', fontWeight: '600', color: 'var(--text)' }}>Pending Balance:</span>
                  <span style={{ 
                    fontSize: '1.25rem', 
                    fontWeight: '800', 
                    color: pendingFeesVal > 0 ? '#ef4444' : '#10b981'
                  }}>
                    Rs. {pendingFeesVal}
                  </span>
                </div>
              </div>
            )}

            <button type="submit" className="btn" disabled={isGenerating}>
              {isGenerating ? 'Generating...' : <><Download size={20} /> Generate & Download PDF</>}
            </button>
          </form>
        </div>

        {/* Right Column: Scrollable Ledger Card */}
        <div className="card ledger-card">
          <div className="ledger-header">
            <div>
              <h2 style={{ fontSize: '1.3rem', margin: 0, color: 'var(--primary)', fontWeight: '700' }}>Invoice Ledger</h2>
              <p style={{ margin: '0.2rem 0 0 0', fontSize: '0.75rem', color: 'var(--text-muted)' }}>
                {invoices.length} receipt{invoices.length !== 1 ? 's' : ''} generated
              </p>
            </div>
            <div style={{ display: 'flex', gap: '0.4rem', alignItems: 'center' }}>
              <button 
                type="button"
                onClick={() => setShowSyncSettings(!showSyncSettings)} 
                className="btn-ledger-action" 
                style={{ 
                  background: syncEnabled && sheetSyncUrl ? 'rgba(16, 185, 129, 0.2)' : 'rgba(255,255,255,0.05)',
                  border: syncEnabled && sheetSyncUrl ? '1px solid #10b981' : '1px solid var(--glass-border)',
                  color: syncEnabled && sheetSyncUrl ? '#10b981' : 'var(--text)'
                }}
                title="Google Sheets Sync Settings"
              >
                <Cloud size={15} /> <span className="btn-text">Sync</span>
              </button>
              {invoices.length > 0 && (
                <>
                  <button onClick={downloadExcel} className="btn-ledger-action" style={{ background: '#10b981' }} title="Export to Excel">
                    <FileSpreadsheet size={15} /> <span className="btn-text">Export</span>
                  </button>
                  <button onClick={clearLedger} className="btn-ledger-action" style={{ background: '#ef4444' }} title="Clear All History">
                    <Trash2 size={15} /> <span className="btn-text">Clear</span>
                  </button>
                </>
              )}
            </div>
          </div>

          {/* Google Sheets Sync Settings Panel */}
          {showSyncSettings && (
            <div style={{
              background: 'rgba(255,255,255,0.02)',
              border: '1px solid var(--glass-border)',
              borderRadius: '16px',
              padding: '1.25rem',
              marginBottom: '1rem',
              animation: 'fadeIn 0.3s ease-out',
              display: 'flex',
              flexDirection: 'column',
              gap: '1rem'
            }}>
              <div>
                <h3 style={{ fontSize: '0.9rem', fontWeight: '700', color: 'var(--primary)', marginBottom: '0.25rem', display: 'flex', alignItems: 'center', gap: '0.35rem' }}>
                  <Cloud size={16} /> Google Sheets Integration
                </h3>
                <p style={{ fontSize: '0.75rem', color: 'var(--text-muted)', lineHeight: '1.4' }}>
                  Configure your Google Sheets settings and bulk sync history here.
                </p>
              </div>

              {/* API URL Input */}
              <div className="form-group" style={{ marginBottom: 0 }}>
                <label style={{ fontSize: '0.7rem', marginBottom: '0.25rem', display: 'block', fontWeight: '600', color: 'var(--text-muted)' }}>Apps Script Web App URL</label>
                <input 
                  type="text" 
                  placeholder="https://script.google.com/macros/s/.../exec" 
                  value={sheetSyncUrl} 
                  onChange={(e) => {
                    setSheetSyncUrl(e.target.value);
                    localStorage.setItem('mathsy_sheet_sync_url', e.target.value);
                  }}
                  style={{ fontSize: '0.8rem', padding: '0.5rem 0.75rem' }}
                />
              </div>

              {/* View Sheet URL Input */}
              <div className="form-group" style={{ marginBottom: 0 }}>
                <label style={{ fontSize: '0.7rem', marginBottom: '0.25rem', display: 'block', fontWeight: '600', color: 'var(--text-muted)' }}>Google Sheet View URL</label>
                <div style={{ display: 'flex', gap: '0.5rem' }}>
                  <input 
                    type="text" 
                    placeholder="https://docs.google.com/spreadsheets/d/.../edit" 
                    value={sheetViewUrl} 
                    onChange={(e) => {
                      setSheetViewUrl(e.target.value);
                      localStorage.setItem('mathsy_sheet_view_url', e.target.value);
                    }}
                    style={{ fontSize: '0.8rem', padding: '0.5rem 0.75rem', flex: 1 }}
                  />
                  {sheetViewUrl && (
                    <a 
                      href={sheetViewUrl} 
                      target="_blank" 
                      rel="noopener noreferrer"
                      className="btn-ledger-action" 
                      style={{ background: '#2563eb', padding: '0.5rem 0.75rem', display: 'inline-flex', alignItems: 'center', justifyContent: 'center' }}
                      title="Open Google Sheet"
                    >
                      Open Sheet
                    </a>
                  )}
                </div>
              </div>

              {/* Sync Actions & Controls */}
              <div style={{ display: 'flex', flexDirection: 'column', gap: '0.75rem', paddingTop: '0.5rem', borderTop: '1px solid rgba(255,255,255,0.05)' }}>
                {/* Auto Sync Toggle */}
                <div style={{ display: 'flex', alignItems: 'center', gap: '0.5rem' }}>
                  <input 
                    type="checkbox" 
                    id="sync-enabled-check"
                    checked={syncEnabled} 
                    onChange={(e) => {
                      setSyncEnabled(e.target.checked);
                      localStorage.setItem('mathsy_sheet_sync_enabled', e.target.checked ? 'true' : 'false');
                    }}
                    style={{ width: 'auto', cursor: 'pointer' }}
                  />
                  <label htmlFor="sync-enabled-check" style={{ fontSize: '0.8rem', color: 'var(--text)', cursor: 'pointer', margin: 0, textTransform: 'none', fontWeight: '500' }}>
                    Enable Auto-Sync (on PDF Generation)
                  </label>
                </div>

                {/* Bulk Sync Button */}
                {invoices.length > 0 && sheetSyncUrl && (
                  <div>
                    <button
                      type="button"
                      onClick={syncAllToGoogleSheets}
                      className="btn-ledger-action"
                      style={{ 
                        background: isBulkSyncing ? 'var(--primary-dark)' : 'var(--primary)', 
                        color: '#000',
                        width: '100%',
                        justifyContent: 'center',
                        fontSize: '0.8rem',
                        padding: '0.6rem'
                      }}
                      disabled={isBulkSyncing}
                    >
                      {isBulkSyncing ? bulkSyncStatus : `Sync All ${invoices.length} Invoices to Sheet`}
                    </button>
                  </div>
                )}
              </div>
            </div>
          )}

          {invoices.length > 0 && (
            <div className="ledger-controls">
              <div className="search-input-wrapper">
                <Search size={14} className="search-icon" />
                <input 
                  type="text" 
                  placeholder="Search student or invoice number..." 
                  value={searchTerm} 
                  onChange={(e) => setSearchTerm(e.target.value)} 
                />
              </div>

              <div className="filter-row">
                <div className="filter-select-wrapper">
                  <GraduationCap size={12} className="filter-select-icon" />
                  <select 
                    value={selectedClass} 
                    onChange={(e) => setSelectedClass(e.target.value)}
                  >
                    <option value="All">All Classes</option>
                    {uniqueClasses.map((cls, i) => (
                      <option key={i} value={cls}>Class {cls}</option>
                    ))}
                  </select>
                </div>

                <div className="filter-select-wrapper">
                  <BookOpen size={12} className="filter-select-icon" />
                  <select 
                    value={selectedBoard} 
                    onChange={(e) => setSelectedBoard(e.target.value)}
                  >
                    <option value="All">All Boards</option>
                    {uniqueBoards.map((brd, i) => (
                      <option key={i} value={brd}>{brd}</option>
                    ))}
                  </select>
                </div>

                <div className="filter-select-wrapper">
                  <ArrowUpDown size={12} className="filter-select-icon" />
                  <select 
                    value={sortBy} 
                    onChange={(e) => setSortBy(e.target.value)}
                  >
                    <option value="newest">Newest First</option>
                    <option value="oldest">Oldest First</option>
                    <option value="amount-high">Amount: High-Low</option>
                    <option value="amount-low">Amount: Low-High</option>
                    <option value="name-asc">Name: A-Z</option>
                  </select>
                </div>
              </div>
            </div>
          )}

          <div className="ledger-list-container">
            {invoices.length === 0 ? (
              <div className="ledger-empty-state">
                <FileText size={48} style={{ color: 'var(--text-muted)', opacity: 0.3, marginBottom: '1rem' }} />
                <p style={{ margin: 0, fontSize: '0.9rem', fontWeight: '600' }}>No Receipts Yet</p>
                <p style={{ margin: '0.25rem 0 0 0', fontSize: '0.75rem', color: 'var(--text-muted)', textAlign: 'center' }}>
                  Generate an invoice using the form to see it listed here.
                </p>
              </div>
            ) : filteredAndSortedInvoices.length === 0 ? (
              <div className="ledger-empty-state">
                <Search size={40} style={{ color: 'var(--text-muted)', opacity: 0.3, marginBottom: '1rem' }} />
                <p style={{ margin: 0, fontSize: '0.9rem', fontWeight: '600' }}>No Match Found</p>
                <p style={{ margin: '0.25rem 0 0 0', fontSize: '0.75rem', color: 'var(--text-muted)', textAlign: 'center' }}>
                  No receipts match your search or filter criteria.
                </p>
              </div>
            ) : (
              filteredAndSortedInvoices.map((inv, idx) => {
                const originalIndex = invoices.indexOf(inv);
                return (
                  <div key={idx} className="ledger-item">
                    <div className="ledger-item-header">
                      <div className="ledger-item-student-details">
                        <div className="ledger-item-student">{inv['Student Name']}</div>
                        <div className="ledger-item-class">
                          {inv.Class !== 'N/A' && `Class ${inv.Class}`}
                          {inv.Class !== 'N/A' && inv.Board !== 'N/A' && ' | '}
                          {inv.Board !== 'N/A' && inv.Board}
                          {inv.Class === 'N/A' && inv.Board === 'N/A' && 'No board/class details'}
                        </div>
                      </div>
                      <div className="ledger-item-amount">₹{inv['Amount (INR)']}</div>
                    </div>

                    <div className="ledger-item-details">
                      <div><span className="label">Invoice No:</span> {inv['Invoice No']}</div>
                      <div><span className="label">Period:</span> {inv.Period}</div>
                      {inv['Total Fees (INR)'] !== undefined ? (
                        <>
                          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '0.5rem', marginTop: '0.25rem', padding: '0.25rem 0 0 0', borderTop: '1px dashed rgba(255,255,255,0.05)' }}>
                            <div><span className="label">Total:</span> ₹{inv['Total Fees (INR)']}</div>
                            <div><span className="label">Paid:</span> ₹{inv['Paid Fees (INR)']}</div>
                          </div>
                          <div>
                            <span className="label">Pending:</span>{' '}
                            <span style={{ 
                              color: inv['Pending Fees (INR)'] > 0 ? '#f87171' : '#34d399', 
                              fontWeight: '700' 
                            }}>
                              ₹{inv['Pending Fees (INR)']}
                            </span>
                          </div>
                        </>
                      ) : (
                        <>
                          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '0.5rem', marginTop: '0.25rem', padding: '0.25rem 0 0 0', borderTop: '1px dashed rgba(255,255,255,0.05)' }}>
                            <div><span className="label">Total:</span> ₹{inv['Amount (INR)']}</div>
                            <div><span className="label">Paid:</span> ₹{inv['Amount (INR)']}</div>
                          </div>
                          <div>
                            <span className="label">Pending:</span>{' '}
                            <span style={{ color: '#34d399', fontWeight: '700' }}>₹0</span>
                          </div>
                        </>
                      )}
                      <div style={{ fontSize: '0.72rem', opacity: 0.7, marginTop: '0.25rem', borderTop: '1px solid rgba(255,255,255,0.03)', paddingTop: '0.25rem' }}>
                        <span className="label">Generated:</span> {inv['Generated At'] || inv.Date}
                      </div>
                    </div>

                    <div className="ledger-item-actions">
                      <button 
                        onClick={() => {
                          const rawData = inv.rawFormData || {
                            studentName: inv['Student Name'],
                            board: inv.Board === 'N/A' ? '' : inv.Board,
                            studentClass: inv.Class === 'N/A' ? '' : inv.Class,
                            feesPerMonth: '', 
                            fromDate: formData.fromDate,
                            toDate: formData.toDate,
                            totalFees: '',
                            paidFees: ''
                          };
                          setFormData(prev => ({
                            ...prev,
                            ...rawData
                          }));
                        }} 
                        className="ledger-action-btn refill"
                        title="Refill form with these student details"
                      >
                        <RefreshCw size={12} /> Reuse Details
                      </button>
                      
                      {sheetSyncUrl && (
                        <button 
                          onClick={() => syncToGoogleSheets(inv)}
                          className="ledger-action-btn refill"
                          style={{
                            background: 'rgba(16, 185, 129, 0.15)',
                            color: '#34d399',
                            borderColor: 'rgba(16, 185, 129, 0.25)'
                          }}
                          title="Sync this invoice to Google Sheets"
                          disabled={isSyncing}
                        >
                          <Cloud size={12} /> Sync Sheet
                        </button>
                      )}
                      
                      <button 
                        onClick={() => {
                          const rawData = inv.rawFormData || {
                            studentName: inv['Student Name'],
                            board: inv.Board === 'N/A' ? '' : inv.Board,
                            studentClass: inv.Class === 'N/A' ? '' : inv.Class,
                            feesPerMonth: (parseFloat(inv['Amount (INR)']) || 0).toString(), 
                            fromDate: formData.fromDate, 
                            toDate: formData.toDate,
                            totalFees: inv['Total Fees (INR)'] ? inv['Total Fees (INR)'].toString() : (parseFloat(inv['Amount (INR)']) || 0).toString(),
                            paidFees: inv['Paid Fees (INR)'] ? inv['Paid Fees (INR)'].toString() : (parseFloat(inv['Amount (INR)']) || 0).toString()
                          };
                          generatePDF(rawData);
                        }} 
                        className="ledger-action-btn download"
                        title="Download PDF again"
                      >
                        <Download size={12} /> Redownload
                      </button>
                      <button 
                        onClick={() => deleteInvoice(originalIndex)} 
                        className="ledger-action-btn delete"
                        title="Delete record"
                      >
                        <Trash2 size={12} />
                      </button>
                    </div>
                  </div>
                );
              })
            )}
          </div>
        </div>
      </div>
      <footer>&copy; {new Date().getFullYear()} Mathsy-IITian Institute. All rights reserved.</footer>
    </div>
  );
}

export default App;
