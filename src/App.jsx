import React, { useState, useRef, useCallback } from 'react';
import html2canvas from 'html2canvas';
import { jsPDF } from 'jspdf';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import './App.css';

function App() {
  const [setupComplete, setSetupComplete] = useState(false);
  const [rows, setRows] = useState(5);
  const [cols, setCols] = useState(5);
  const [seats, setSeats] = useState([]);
  const [pendingStudents, setPendingStudents] = useState([]);
  const [folderStatus, setFolderStatus] = useState("");
  const [excludedStudentIds, setExcludedStudentIds] = useState([]);
  const [theme, setTheme] = useState('dark');
  const [photoRatio, setPhotoRatio] = useState('3:4');
  const [viewMode, setViewMode] = useState('teacher'); // 'teacher' | 'student'
  
  // Layout states
  const [sidebarWidth, setSidebarWidth] = useState(320);
  const [isResizing, setIsResizing] = useState(false);
  
  // Zoom state
  const [mapScale, setMapScale] = useState(1);
  const seatMapRef = React.useRef(null);
  const [showExcelModal, setShowExcelModal] = useState(false);

  // Feature: Add students via file input
  const fileInputRef = useRef(null);
  const excelInputRef = useRef(null);
  const nextIdRef = useRef(0);

  // Feature: Shuffle animation
  const [isShuffling, setIsShuffling] = useState(false);
  const [landedSeatIds, setLandedSeatIds] = useState([]);

  // Feature: Re-shuffle (pre-state snapshot)
  const [preShuffleState, setPreShuffleState] = useState(null);

  // Strip only the extension from the filename
  const parseName = (filename) => {
    return filename.split('.').slice(0, -1).join('.');
  };

  const getPhotoStyle = (baseWidth) => {
    const w = baseWidth;
    const h = Math.round(w * 4 / 3);
    if (photoRatio === '3:4') {
      return { width: `${w}px`, height: `${h}px`, objectFit: 'fill', backgroundColor: 'var(--panel)' };
    } else {
      return { maxWidth: `${w}px`, maxHeight: `${h}px`, objectFit: 'contain', background: 'transparent' };
    }
  };

  const getImageOriginalDimensions = (url) => {
    return new Promise((resolve) => {
      const img = new Image();
      img.onload = () => resolve({ width: img.naturalWidth, height: img.naturalHeight });
      img.onerror = () => resolve({ width: 0, height: 0 });
      img.src = url;
    });
  };

  const toggleTheme = () => {
    setTheme(prev => prev === 'dark' ? 'light' : 'dark');
  };

  React.useEffect(() => {
    if (!isResizing) return;
    const handleMouseMove = (e) => {
      let newWidth = e.clientX;
      if (newWidth < 200) newWidth = 200;
      if (newWidth > 800) newWidth = 800;
      setSidebarWidth(newWidth);
    };
    const handleMouseUp = () => setIsResizing(false);
    document.addEventListener('mousemove', handleMouseMove);
    document.addEventListener('mouseup', handleMouseUp);
    return () => {
      document.removeEventListener('mousemove', handleMouseMove);
      document.removeEventListener('mouseup', handleMouseUp);
    };
  }, [isResizing]);

  React.useEffect(() => {
    const el = seatMapRef.current;
    if (!el) return;
    const handleWheel = (e) => {
      if (e.ctrlKey || e.metaKey) {
        e.preventDefault();
        setMapScale(prev => {
          let next = prev - e.deltaY * 0.002;
          if (next < 0.3) next = 0.3;
          if (next > 4) next = 4;
          return next;
        });
      }
    };
    el.addEventListener('wheel', handleWheel, { passive: false });
    return () => el.removeEventListener('wheel', handleWheel);
  }, [setupComplete]);

  const handleFolderSelection = (e) => {
    const files = Array.from(e.target.files);
    if (files.length === 0) {
      setFolderStatus("");
      return;
    }
    
    // Filter out non-images (fallback to extension if file.type is empty)
    const imageFiles = files.filter(f => 
      f.type.startsWith('image/') || 
      f.name.match(/\.(png|jpe?g|gif|webp)$/i)
    );
    
    // Get folder name
    const folderPath = files[0].webkitRelativePath;
    const extractedFolderName = folderPath ? folderPath.split('/')[0] : `폴더`;
    setFolderStatus(`${extractedFolderName} (사진 ${imageFiles.length}장 가져옴)`);
    
    const loadedStudents = imageFiles.map((file) => {
      const filename = file.name;
      const name = parseName(filename);
      const id = nextIdRef.current++;
      return {
        id,
        filename,
        name,
        url: URL.createObjectURL(file)
      };
    });
    
    setPendingStudents(loadedStudents);
  };

  // Feature 1: Add individual student images from main screen
  const handleAddStudentFiles = (e) => {
    const files = Array.from(e.target.files);
    if (files.length === 0) return;
    
    const imageFiles = files.filter(f =>
      f.type.startsWith('image/') ||
      f.name.match(/\.(png|jpe?g|gif|webp)$/i)
    );
    if (imageFiles.length === 0) return;
    
    const newStudents = imageFiles.map((file) => {
      const id = nextIdRef.current++;
      return {
        id,
        filename: file.name,
        name: parseName(file.name),
        url: URL.createObjectURL(file)
      };
    });
    
    setPendingStudents(prev => [...prev, ...newStudents]);
    // Reset input so selecting the same files again triggers onChange
    if (fileInputRef.current) fileInputRef.current.value = '';
  };

  const handleExcelUpload = async (e) => {
    const file = e.target.files[0];
    if (!file) return;

    try {
      let buffer = await file.arrayBuffer();

      // JSZip Pre-processing to avoid "Cannot merge already merged cells" crash in ExcelJS
      try {
        const zip = await JSZip.loadAsync(buffer);
        const worksheetFiles = Object.keys(zip.files).filter(name => name.startsWith('xl/worksheets/sheet'));
        
        for (const sheetPath of worksheetFiles) {
          let content = await zip.file(sheetPath).async("string");
          if (content.includes('<mergeCells')) {
            const cleanedContent = content.replace(/<mergeCells[^>]*>[\s\S]*?<\/mergeCells>/g, '<mergeCells count="0"/>');
            zip.file(sheetPath, cleanedContent);
          }
        }
        buffer = await zip.generateAsync({ type: "arraybuffer" });
      } catch (zipErr) {
        console.warn("JSZip pre-processing failed:", zipErr);
      }

      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(buffer);
      const worksheet = workbook.getWorksheet(1);
      if (!worksheet) throw new Error("첫 번째 시트를 찾을 수 없습니다.");

      const images = worksheet.getImages() || [];

      const studentsFound = [];
      const imagesFound = [];

      // 1. Collect all students with their positions
      worksheet.eachRow((row, rowNumber) => {
        row.eachCell((cell, colNumber) => {
          const val = cell.value;
          if (val && typeof val === 'string') {
            const match = val.match(/(\d+)\s*학년\s*(\d+)\s*반\s*(\d+)\s*번\s*(.+)/);
            if (match) {
              studentsFound.push({
                match,
                row: rowNumber,
                col: colNumber
              });
            }
          }
        });
      });

      // 2. Collect all images with their positions
      images.forEach(m => {
        const tl = m.range.tl;
        const row = (tl.row !== undefined ? tl.row : tl.nativeRow) + 1;
        const col = (tl.col !== undefined ? tl.col : tl.nativeCol) + 1;
        imagesFound.push({
          imageId: m.imageId,
          row,
          col
        });
      });

      // 3. Sort both lists: Top to Bottom, then Left to Right (Row-major order)
      const posSort = (a, b) => {
        if (a.row !== b.row) return a.row - b.row;
        return a.col - b.col;
      };
      
      studentsFound.sort(posSort);
      imagesFound.sort(posSort);

      const newStudents = [];
      const idSet = new Set();
      
      // 4. Pair them up sequentially
      // Since photos are usually placed right before/above the name in the same sequence
      studentsFound.forEach((s, idx) => {
        // Find the image that most likely belongs to this student (same sequence index)
        const imgMsg = imagesFound[idx];
        if (!imgMsg) return;

        const match = s.match;
        const grade = match[1];
        const ban = match[2].padStart(2, '0');
        const bun = match[3].padStart(2, '0');
        const studentName = match[4].trim();
        const studentId = `${grade}${ban}${bun}`;
        const fullName = `${studentId} ${studentName}`;

        if (idSet.has(fullName)) return;
        idSet.add(fullName);

        const img = workbook.getImage(imgMsg.imageId);
        let blobUrl = '';
        if (img.buffer) {
          const blob = new Blob([img.buffer], { type: `image/${img.extension}` });
          blobUrl = URL.createObjectURL(blob);
        }

        newStudents.push({
          id: nextIdRef.current++,
          name: fullName,
          url: blobUrl,
          filename: `excel_${studentId}.${img.extension}`
        });
      });

      if (newStudents.length > 0) {
        setPendingStudents(prev => [...prev, ...newStudents]);
        setFolderStatus(`사진 명렬표 (${newStudents.length}명 가져옴)`);
      } else {
        alert("엑셀 파일에서 학생 정보를 찾을 수 없습니다. 형식을 확인해주세요.\n(예: 사진 아래 셀에 '3학년 11반 2번 김경대')");
      }
    } catch (err) {
      alert(`엑셀 파일을 읽는 중 오류가 발생했습니다: ${err.message || err.toString()}`);
    } finally {
      if (excelInputRef.current) excelInputRef.current.value = '';
    }
  };

  const handleSetup = () => {
    // Collect students already in seats to avoid losing them when resizing
    const studentsInSeats = seats.filter(s => s.student).map(s => s.student);
    if (studentsInSeats.length > 0) {
      setPendingStudents(prev => [...prev, ...studentsInSeats]);
    }

    const initialSeats = Array.from({ length: rows * cols }).map((_, i) => ({
      id: i,
      excluded: false,
      student: null
    }));
    setSeats(initialSeats);
    setSetupComplete(true);
  };

  const toggleExclude = (seatId) => {
    setSeats(seats.map(seat => {
      if (seat.id === seatId && !seat.student) {
        return { ...seat, excluded: !seat.excluded };
      }
      return seat;
    }));
  };

  const handleDragStart = (e, student, fromSeatId = null) => {
    e.dataTransfer.setData('studentId', student.id.toString());
    if (fromSeatId !== null) {
      e.dataTransfer.setData('fromSeatId', fromSeatId.toString());
    }
  };

  const handleDragOver = (e) => {
    e.preventDefault();
  };

  const handleDrop = (e, targetSeatId) => {
    e.preventDefault();
    if (isShuffling) return;
    const targetSeat = seats.find(s => s.id === targetSeatId);
    if (!targetSeat || targetSeat.excluded) return;

    const studentIdStr = e.dataTransfer.getData('studentId');
    if (!studentIdStr) return;
    const studentId = parseInt(studentIdStr, 10);
    const fromSeatIdStr = e.dataTransfer.getData('fromSeatId');

    // Manual drag clears pre-shuffle state
    setPreShuffleState(null);

    let studentToMove = null;
    
    // Find the student
    if (fromSeatIdStr) {
      const fromSeatId = parseInt(fromSeatIdStr, 10);
      const fromSeat = seats.find(s => s.id === fromSeatId);
      studentToMove = fromSeat.student;
      
      // Remove from old seat
      if (studentToMove && targetSeatId !== fromSeatId) {
        setSeats(prev => prev.map(s => {
          if (s.id === fromSeatId) return { ...s, student: null };
          if (s.id === targetSeatId) {
            // Swap if target already has a student
            if (s.student) {
              setSeats(curr => curr.map(cs => cs.id === fromSeatId ? { ...cs, student: s.student } : cs));
            }
            return { ...s, student: studentToMove };
          }
          return s;
        }));
      }
    } else {
      studentToMove = pendingStudents.find(s => s.id === studentId);
      if (studentToMove) {
        setPendingStudents(prev => prev.filter(s => s.id !== studentId));
        
        setSeats(prev => prev.map(s => {
          if (s.id === targetSeatId) {
            if (s.student) {
              setPendingStudents(curr => [...curr, s.student]);
            }
            return { ...s, student: studentToMove };
          }
          return s;
        }));
      }
    }
  };

  const handleReturnToPending = (e) => {
    e.preventDefault();
    if (isShuffling) return;
    const fromSeatIdStr = e.dataTransfer.getData('fromSeatId');
    if (!fromSeatIdStr) return; // Not coming from a seat
    const fromSeatId = parseInt(fromSeatIdStr, 10);
    
    // Manual drag clears pre-shuffle state
    setPreShuffleState(null);
    
    const fromSeat = seats.find(s => s.id === fromSeatId);
    if (fromSeat && fromSeat.student) {
      setPendingStudents(prev => [...prev, fromSeat.student]);
      setSeats(prev => prev.map(s => s.id === fromSeatId ? { ...s, student: null } : s));
    }
  };

  const removeFromSeat = (e, seatId) => {
    e.stopPropagation();
    const seat = seats.find(s => s.id === seatId);
    if (seat && seat.student) {
      setPendingStudents(prev => [...prev, seat.student]);
      setSeats(prev => prev.map(s => s.id === seatId ? { ...s, student: null } : s));
    }
  };

  const deletePendingStudent = (e, studentId) => {
    e.stopPropagation();
    setPendingStudents(prev => prev.filter(s => s.id !== studentId));
    setExcludedStudentIds(prev => prev.filter(id => id !== studentId));
  };

  // Helper: compute a random assignment result without applying it
  const computeRandomAssignment = useCallback((currentSeats, currentPending) => {
    const availableSeats = currentSeats.filter(s => !s.excluded && !s.student);
    const studentsToAssign = currentPending.filter(s => !excludedStudentIds.includes(s.id));
    const studentsToKeep = currentPending.filter(s => excludedStudentIds.includes(s.id));
    
    // Shuffle students
    const shuffledStudents = [...studentsToAssign];
    for (let i = shuffledStudents.length - 1; i > 0; i--) {
      const j = Math.floor(Math.random() * (i + 1));
      [shuffledStudents[i], shuffledStudents[j]] = [shuffledStudents[j], shuffledStudents[i]];
    }

    // Shuffle available seats
    const shuffledSeats = [...availableSeats];
    for (let i = shuffledSeats.length - 1; i > 0; i--) {
      const j = Math.floor(Math.random() * (i + 1));
      [shuffledSeats[i], shuffledSeats[j]] = [shuffledSeats[j], shuffledSeats[i]];
    }

    const newSeats = currentSeats.map(s => ({ ...s }));
    const assignCount = Math.min(shuffledSeats.length, shuffledStudents.length);

    const assignedSeatIds = [];
    for (let i = 0; i < assignCount; i++) {
      const seatIndex = newSeats.findIndex(s => s.id === shuffledSeats[i].id);
      newSeats[seatIndex] = { ...newSeats[seatIndex], student: shuffledStudents[i] };
      assignedSeatIds.push(shuffledSeats[i].id);
    }

    const newPending = [...studentsToKeep, ...shuffledStudents.slice(assignCount)];
    return { seats: newSeats, pending: newPending, assignedSeatIds };
  }, [excludedStudentIds]);

  const randomAssign = useCallback(() => {
    if (isShuffling) return;
    
    // Save current state for re-shuffle
    setPreShuffleState({
      seats: seats.map(s => ({ ...s })),
      pendingStudents: [...pendingStudents]
    });

    // Compute the final result
    const finalResult = computeRandomAssignment(seats, pendingStudents);

    // Start shuffle animation
    setIsShuffling(true);
    setLandedSeatIds([]);

    const shuffleRounds = 5;
    const intervalMs = 250;
    let round = 0;

    const timer = setInterval(() => {
      round++;
      if (round < shuffleRounds) {
        // Generate a random visual preview (not the real result)
        const preview = computeRandomAssignment(seats, pendingStudents);
        setSeats(preview.seats);
        setPendingStudents(preview.pending);
      } else {
        // Final round: apply real result
        clearInterval(timer);
        setSeats(finalResult.seats);
        setPendingStudents(finalResult.pending);
        setLandedSeatIds(finalResult.assignedSeatIds);
        setIsShuffling(false);

        // Clear landed class after animation
        setTimeout(() => setLandedSeatIds([]), 600);
      }
    }, intervalMs);
  }, [isShuffling, seats, pendingStudents, computeRandomAssignment]);

  // Feature 3: Re-shuffle from saved state
  const reShuffle = useCallback(() => {
    if (isShuffling || !preShuffleState) return;

    const savedSeats = preShuffleState.seats.map(s => ({ ...s }));
    const savedPending = [...preShuffleState.pendingStudents];

    // Compute the final result from saved state
    const finalResult = computeRandomAssignment(savedSeats, savedPending);

    // Start shuffle animation
    setIsShuffling(true);
    setLandedSeatIds([]);

    const shuffleRounds = 5;
    const intervalMs = 250;
    let round = 0;

    const timer = setInterval(() => {
      round++;
      if (round < shuffleRounds) {
        const preview = computeRandomAssignment(savedSeats, savedPending);
        setSeats(preview.seats);
        setPendingStudents(preview.pending);
      } else {
        clearInterval(timer);
        setSeats(finalResult.seats);
        setPendingStudents(finalResult.pending);
        setLandedSeatIds(finalResult.assignedSeatIds);
        setIsShuffling(false);

        setTimeout(() => setLandedSeatIds([]), 600);
      }
    }, intervalMs);
  }, [isShuffling, preShuffleState, computeRandomAssignment]);

  const toggleStudentExclude = (id, e) => {
    if (e) e.stopPropagation();
    setExcludedStudentIds(prev => prev.includes(id) ? prev.filter(x => x !== id) : [...prev, id]);
  };

  const toggleAllExclude = () => {
    const pendingIds = pendingStudents.map(s => s.id);
    if (pendingIds.length === 0) return;
    
    const allExcluded = pendingIds.every(id => excludedStudentIds.includes(id));
    
    if (allExcluded) {
      setExcludedStudentIds(prev => prev.filter(id => !pendingIds.includes(id)));
    } else {
      setExcludedStudentIds(prev => {
        const newSet = new Set([...prev, ...pendingIds]);
        return Array.from(newSet);
      });
    }
  };

  const resetSeats = () => {
    const studentsInSeats = seats.filter(s => s.student).map(s => s.student);
    setPendingStudents(prev => [...prev, ...studentsInSeats]);
    setSeats(prev => prev.map(s => ({ ...s, student: null })));
    setPreShuffleState(null);
  };

  const exportPDF = async () => {
    const gridWrapper = document.getElementById('grid-wrapper-capture');
    if (!gridWrapper) return;
    
    // Reset zoom for clean capture
    const originalScale = mapScale;
    setMapScale(1);
    
    setTimeout(async () => {
      const canvas = await html2canvas(gridWrapper, {
        scale: 2,
        backgroundColor: theme === 'dark' ? '#151520' : '#ffffff'
      });
      
      const imgData = canvas.toDataURL('image/png');
      
      // A4 dimensions in mm
      const a4W = 210;
      const a4H = 297;
      
      // Determine orientation based on content aspect ratio
      const contentRatio = canvas.width / canvas.height;
      const isLandscape = contentRatio > 1;
      const orientation = isLandscape ? 'landscape' : 'portrait';
      const pageW = isLandscape ? a4H : a4W;
      const pageH = isLandscape ? a4W : a4H;
      
      const pdf = new jsPDF({ orientation, unit: 'mm', format: 'a4' });
      
      // Fill entire page with background color
      const bgColor = theme === 'dark' ? '#151520' : '#ffffff';
      pdf.setFillColor(bgColor);
      pdf.rect(0, 0, pageW, pageH, 'F');
      
      // Fit content to page with margin
      const margin = 15;
      const availW = pageW - margin * 2;
      const availH = pageH - margin * 2;
      
      const scale = Math.min(availW / canvas.width, availH / canvas.height);
      const imgW = canvas.width * scale;
      const imgH = canvas.height * scale;
      
      // Center on page
      const x = (pageW - imgW) / 2;
      const y = (pageH - imgH) / 2;
      
      pdf.addImage(imgData, 'PNG', x, y, imgW, imgH);
      pdf.save("자리배치표.pdf");
      setMapScale(originalScale);
    }, 100);
  };

  const handlePrint = () => {
    const gridWrapper = document.getElementById('grid-wrapper-capture');
    if (!gridWrapper) { window.print(); return; }

    // Save original inline zoom (the interactive mapScale)
    const originalZoom = gridWrapper.style.zoom;

    // Temporarily set zoom to 1 to measure natural content size
    gridWrapper.style.zoom = '1';

    // Force layout recalculation
    const rect = gridWrapper.getBoundingClientRect();

    // A4 printable area with 10mm margins: 190mm × 277mm
    // Convert to px at 96 DPI: 1mm = 96/25.4 px
    const pxPerMm = 96 / 25.4;
    const pageW = 190 * pxPerMm;  // ~718px
    const pageH = 277 * pxPerMm;  // ~1047px

    const scaleX = pageW / rect.width;
    const scaleY = pageH / rect.height;
    const printZoom = Math.min(scaleX, scaleY, 2.5); // fit to page, cap at 2.5x

    // Apply print zoom as inline style
    gridWrapper.style.zoom = printZoom;

    // Use setTimeout to let the browser apply the zoom before printing
    setTimeout(() => {
      window.print();
      // Restore original zoom after print dialog closes
      gridWrapper.style.zoom = originalZoom;
    }, 100);
  };

  const exportExcel = async (withPhotos) => {
    setShowExcelModal(false);
    
    const exportSeats = viewMode === 'student' ? [...seats].reverse() : seats;

    if (!withPhotos) {
      // 사진 미포함: 기존 CSV 방식
      const csvRows = [];
      const deskColIdx = Math.floor((cols * 2 - 1) / 2);
      
      if (viewMode === 'student') {
        const deskRowData = Array((cols * 2) - 1).fill("");
        deskRowData[deskColIdx] = "교 탁";
        csvRows.push(deskRowData.join(","));
        csvRows.push(Array((cols * 2) - 1).fill("").join(","));
      }

      for (let r = 0; r < rows; r++) {
        const rowData = [];
        for (let c = 0; c < cols; c++) {
          const seatIndex = r * cols + c;
          const seat = exportSeats[seatIndex];
          if (seat.excluded) rowData.push("제외");
          else if (seat.student) rowData.push(seat.student.name);
          else rowData.push("빈자리");
          if (c < cols - 1) rowData.push("");
        }
        csvRows.push(rowData.join(","));
        if (r < rows - 1) {
          csvRows.push(Array((cols * 2) - 1).fill("").join(","));
        }
      }
      
      if (viewMode === 'teacher') {
        csvRows.push(Array((cols * 2) - 1).fill("").join(","));
        const deskRowData = Array((cols * 2) - 1).fill("");
        deskRowData[deskColIdx] = "교 탁";
        csvRows.push(deskRowData.join(","));
      }
      const csvContent = "\uFEFF" + csvRows.join("\n");
      const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url; a.download = '자리배치표.csv';
      document.body.appendChild(a); a.click();
      document.body.removeChild(a); URL.revokeObjectURL(url);
      return;
    }
    
    // 사진 포함: ExcelJS xlsx 생성
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('자리배치표');
    
    const colWidthChars = 11.5; // ExcelJS→Excel 변환 차이 보정
    const imgWidthPx = 90;
    
    // 3:4 비율일 경우 셀 높이를 늘려서 90x120(3:4) 크기를 만듦
    const isFixed34 = photoRatio === '3:4';
    const imgHeightPt = isFixed34 ? 95 : 85; 
    const imgHeightPx = isFixed34 ? 120 : Math.round(imgHeightPt * 1.33 - 6);
    
    const nameRowH = 22;
    
    // 인쇄: 한 페이지에 맞춤 + 가운데 정렬
    ws.pageSetup = {
      paperSize: 9, // A4
      orientation: 'portrait',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 1,
      horizontalCentered: true,
      verticalCentered: true,
    };
    
    const thickBorder = { style: 'thin', color: { argb: 'FF000000' } };
    const thinBorder = { style: 'thin', color: { argb: 'FF999999' } };
    
    // 학생 뷰일 때 교탁이 1행이므로 학생들은 3행부터 시작하여 빈 행(2행)을 둡니다.
    const startExcelRow = viewMode === 'student' ? 3 : 1;

    for (let r = 0; r < rows; r++) {
      const excelImgRow = startExcelRow + r * 3;
      const excelNameRow = startExcelRow + r * 3 + 1;
      const excelSepRow = startExcelRow + r * 3 + 2;
      ws.getRow(excelImgRow).height = imgHeightPt;
      ws.getRow(excelNameRow).height = nameRowH;
      if (r < rows - 1) ws.getRow(excelSepRow).height = 16;
      
      for (let c = 0; c < cols; c++) {
        const seatIndex = r * cols + c;
        const seat = exportSeats[seatIndex];
        const excelCol = c * 2 + 1;
        const excelSepCol = c * 2 + 2;
        
        if (r === 0) {
          ws.getColumn(excelCol).width = colWidthChars;
          if (c < cols - 1) ws.getColumn(excelSepCol).width = 3.0;
        }
        
        // 사진 셀 테두리 (위쪽 두꺼움, 좌우 두꺼움, 아래 얇음)
        const imgCell = ws.getCell(excelImgRow, excelCol);
        imgCell.alignment = { horizontal: 'center', vertical: 'middle' };
        imgCell.border = {
          top: thickBorder,
          left: thickBorder,
          right: thickBorder,
          bottom: thinBorder,
        };
        
        // 이름 셀 테두리 (위 얇음, 좌우 두꺼움, 아래 두꺼움)
        const nameCell = ws.getCell(excelNameRow, excelCol);
        nameCell.alignment = { horizontal: 'center', vertical: 'middle', shrinkToFit: true };
        nameCell.border = {
          top: thinBorder,
          left: thickBorder,
          right: thickBorder,
          bottom: thickBorder,
        };
        
        if (seat.excluded) {
          nameCell.value = '제외';
          nameCell.font = { color: { argb: 'FFFF0000' } };
        } else if (seat.student) {
          nameCell.value = seat.student.name;
          
          try {
            const imgUrl = getImageUrl(seat.student);
            const response = await fetch(imgUrl);
            const arrayBuf = await response.arrayBuffer();
            const ext = seat.student.filename.split('.').pop().toLowerCase();
            const imgType = (ext === 'png') ? 'png' : 'jpeg';
            
            let finalWidth = imgWidthPx;
            let finalHeight = imgHeightPx;
            let targetRatio = 0;
            let boundingW = 0;
            let boundingH = 0;
            
            const dimensions = await getImageOriginalDimensions(imgUrl);
            const validImage = dimensions.width > 0 && dimensions.height > 0;
            const imgRatio = validImage ? dimensions.height / dimensions.width : 1.33;
            
            if (photoRatio === 'original') {
              boundingW = imgWidthPx;
              boundingH = imgHeightPx;
              
              if (validImage) {
                finalHeight = boundingW * imgRatio;
                finalWidth = boundingW;
                if (finalHeight > boundingH) {
                   finalHeight = boundingH;
                   finalWidth = finalHeight / imgRatio;
                }
              } else {
                finalWidth = boundingW;
                finalHeight = boundingW * 1.33;
              }
            } else {
              // Fixed 3:4 stretches to fill the 3:4 cell uniformly
              finalWidth = imgWidthPx;
              finalHeight = imgHeightPx;
            }
            
            // Center the image within the bounding box
            const boxColStart = (c * 2) + 0.05;
            const boxRowStart = (r * 3) + 0.05;
            
            let offsetX = 0;
            let offsetY = 0;
            
            if (photoRatio === '3:4') {
              // We need to calculate pixel to column/row width ratio approximately,
              // but since tl and ext mix points/cols and pixels, it's safer to just let it align top-left if we can't reliably center in ExcelJS.
              // However, we can approximate centering if needed. For now, top-left is safest within the bounding box.
              // Let's at least scale correctly.
            }
            
            const imageId = wb.addImage({ buffer: arrayBuf, extension: imgType });
            ws.addImage(imageId, {
              tl: { col: (c * 2) + 0.05, row: (excelImgRow - 1) + 0.05 },
              ext: { width: finalWidth, height: finalHeight },
              editAs: 'oneCell',
            });
          } catch (e) {
            console.warn('사진 삽입 실패:', seat.student.name, e);
          }
        } else {
          nameCell.value = '빈자리';
          nameCell.font = { color: { argb: 'FF999999' } };
        }
      }
    }
    
    // 교탁 행 추가
    const deskRow = viewMode === 'student' ? 1 : startExcelRow + rows * 3;
    ws.getRow(deskRow).height = 30;
    const deskStartCol = 1;
    const deskEndCol = cols * 2 - 1;
    ws.mergeCells(deskRow, deskStartCol, deskRow, deskEndCol);
    const deskCell = ws.getCell(deskRow, deskStartCol);
    deskCell.value = '교 탁';
    deskCell.alignment = { horizontal: 'center', vertical: 'middle' };
    deskCell.font = { bold: true, size: 14 };
    deskCell.border = {
      top: thickBorder,
      left: thickBorder,
      right: thickBorder,
      bottom: thickBorder,
    };
    
    const buffer = await wb.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = '자리배치표.xlsx';
    document.body.appendChild(a); a.click();
    document.body.removeChild(a); URL.revokeObjectURL(url);
  };

  const getImageUrl = (student) => student.url ? student.url : `/자기소개 사진/${student.filename}`;

  return (
    <div className={`app-container theme-${theme}`}>
      {!setupComplete && (
        <div className="setup-overlay">
          <div className="glass-panel setup-modal">
            <h2 className="setup-title">자리 배치 설정</h2>
            
            <div className="input-group" style={{ flexDirection: 'column', alignItems: 'flex-start', gap: '0.5rem' }}>
              <label>학생 정보 가져오기</label>
              <div style={{ display: 'flex', flexWrap: 'wrap', alignItems: 'center', gap: '0.8rem' }}>
                <label htmlFor="excel-upload" className="btn-secondary excel-upload-btn" style={{ cursor: 'pointer', padding: '0.4em 1em', fontSize: '0.9rem', borderColor: '#4bc0c0', color: '#4bc0c0' }}>
                  📊 사진 명렬표 (XLS) 업로드
                </label>
                <span style={{ fontSize: '0.85rem', opacity: 0.6 }}>또는</span>
                <label htmlFor="folder-upload" className="btn-secondary" style={{ cursor: 'pointer', padding: '0.4em 1em', fontSize: '0.9rem' }}>
                  📁 사진 폴더 선택
                </label>
                <input 
                  id="excel-upload"
                  type="file" 
                  accept=".xlsx"
                  onChange={handleExcelUpload} 
                  ref={excelInputRef}
                  style={{ display: 'none' }}
                />
                <input 
                  id="folder-upload"
                  type="file" 
                  webkitdirectory="true" 
                  directory="true" 
                  multiple 
                  onChange={handleFolderSelection} 
                  style={{ display: 'none' }}
                />
              </div>
              <span style={{ fontSize: '0.85rem', opacity: 0.7, height: '1.2em' }}>
                {folderStatus ? folderStatus : ""}
              </span>
            </div>
            
            <div className="input-group">
              <label>사진 비율</label>
              <select 
                className="photo-ratio-select"
                value={photoRatio} 
                onChange={e => setPhotoRatio(e.target.value)}
                style={{
                  background: 'var(--btn-sec)',
                  color: 'var(--text)',
                  border: '1px solid var(--border)',
                  padding: '0.4rem',
                  borderRadius: '6px',
                  fontSize: '1rem',
                  outline: 'none'
                }}
              >
                <option value="3:4" style={{ background: '#333', color: '#fff' }}>3:4 고정</option>
                <option value="original" style={{ background: '#333', color: '#fff' }}>원본 비율 유지</option>
              </select>
            </div>
            
            <div className="input-group">
              <label>열 (가로 칸 수)</label>
              <input type="number" min="1" max="15" value={cols} onChange={e => setCols(parseInt(e.target.value) || 1)} />
            </div>
            <div className="input-group">
              <label>행 (세로 줄 수)</label>
              <input type="number" min="1" max="15" value={rows} onChange={e => setRows(parseInt(e.target.value) || 1)} />
            </div>
            <button className="primary-btn" onClick={handleSetup}>배치 시작</button>

          </div>
        </div>
      )}

      {setupComplete && (
        <div className="main-board">
          
          {/* Left Sidebar for pending students */}
          <div className="glass-panel left-sidebar" style={{ width: sidebarWidth, minWidth: sidebarWidth }}>
            <div className="sidebar-header">
              <span className="sidebar-title">대기 학생 ({pendingStudents.length}명)</span>
              <div style={{ display: 'flex', gap: '0.4rem' }}>
                <button
                  className="btn-secondary add-student-btn"
                  onClick={() => fileInputRef.current?.click()}
                  title="학생 이미지 추가"
                  disabled={isShuffling}
                >
                  ➕ 학생 추가
                </button>
                <button 
                  className="btn-secondary" 
                  onClick={toggleAllExclude} 
                  style={{ fontSize: '0.9rem', padding: '0.5em 1em', borderColor: '#bd93f9', color: theme === 'dark' ? '#bd93f9' : '#8e44ad' }}
                  disabled={isShuffling}
                >
                  전체 제외/해제
                </button>
              </div>
              <input
                ref={fileInputRef}
                type="file"
                multiple
                accept="image/*"
                onChange={handleAddStudentFiles}
                style={{ display: 'none' }}
              />
            </div>
            
            <div 
              className="student-list"
              onDragOver={handleDragOver}
              onDrop={handleReturnToPending}
            >
              {pendingStudents.map(student => (
                <div 
                  key={student.id} 
                  className={`glass-panel student-card ${excludedStudentIds.includes(student.id) ? 'excluded-student' : ''}`}
                  draggable={!isShuffling}
                  onDragStart={(e) => handleDragStart(e, student)}
                >
                  <img src={getImageUrl(student)} alt={student.name} className="student-photo" draggable="false" style={getPhotoStyle(50)} />
                  <span className="student-name" title={student.name}>{student.name}</span>
                  <div 
                    className="exclude-toggle" 
                    onPointerDown={e => e.stopPropagation()} 
                    onMouseDown={e => e.stopPropagation()}
                  >
                    <input 
                      type="checkbox" 
                      id={`exc-${student.id}`}
                      checked={excludedStudentIds.includes(student.id)} 
                      onChange={(e) => toggleStudentExclude(student.id, e)} 
                    />
                    <label htmlFor={`exc-${student.id}`}>랜덤제외</label>
                  </div>
                  <button 
                      className="remove-btn" 
                      onClick={(e) => deletePendingStudent(e, student.id)} 
                      onPointerDown={(e) => e.stopPropagation()}
                      onMouseDown={(e) => e.stopPropagation()}
                      title="학생 완전 삭제"
                  >
                      x
                  </button>
                </div>
              ))}
              {pendingStudents.length === 0 && <span style={{ opacity: 0.5, margin: 'auto', fontSize: '0.9rem' }}>대기 학생 없음</span>}
            </div>
          </div>
          
          <div 
            className={`sidebar-resizer ${isResizing ? 'resizing' : ''}`} 
            onMouseDown={() => setIsResizing(true)} 
          />

          {/* Right Content Area for Actions & Map */}
          <div className="right-content">
            <div className="glass-panel top-action-bar">
              <div className="segmented-control" style={{marginRight: 'auto'}}>
                <button 
                  className={`segment-btn ${theme === 'light' ? 'active' : ''}`} 
                  onClick={() => setTheme('light')} 
                  disabled={isShuffling}
                >
                  ☀️ 라이트
                </button>
                <button 
                  className={`segment-btn ${theme === 'dark' ? 'active' : ''}`} 
                  onClick={() => setTheme('dark')} 
                  disabled={isShuffling}
                >
                  🌙 다크
                </button>
              </div>
              
              <div className="segmented-control" style={{borderColor: theme === 'dark' ? 'rgba(189, 147, 249, 0.4)' : 'rgba(142, 68, 173, 0.4)'}}>
                <button 
                  className={`segment-btn ${viewMode === 'teacher' ? 'active' : ''}`} 
                  onClick={() => setViewMode('teacher')} 
                  disabled={isShuffling}
                  style={viewMode === 'teacher' ? {color: theme === 'dark' ? '#bd93f9' : '#8e44ad'} : {}}
                >
                  👨‍🏫 교사 뷰
                </button>
                <button 
                  className={`segment-btn ${viewMode === 'student' ? 'active' : ''}`} 
                  onClick={() => setViewMode('student')} 
                  disabled={isShuffling}
                  style={viewMode === 'student' ? {color: theme === 'dark' ? '#bd93f9' : '#8e44ad'} : {}}
                >
                  🧑‍🎓 학생 뷰
                </button>
              </div>

              <button className="btn-secondary" onClick={() => setSetupComplete(false)} disabled={isShuffling}>설정 다시하기</button>
              <button className="btn-secondary" onClick={resetSeats} style={{borderColor: '#ffb86c', color: '#ffb86c'}} disabled={isShuffling}>배치 초기화</button>
              <button className="btn-secondary" onClick={handlePrint} style={{borderColor: '#607d8b', color: '#607d8b'}} disabled={isShuffling}>🖨️ 인쇄</button>
              <button className="btn-secondary" onClick={() => setShowExcelModal(true)} style={{borderColor: '#4bc0c0', color: '#4bc0c0'}} disabled={isShuffling}>엑셀 내보내기</button>
              <button className="btn-secondary" onClick={exportPDF} style={{borderColor: '#ff6384', color: '#ff6384'}} disabled={isShuffling}>PDF 저장</button>
              {preShuffleState && !isShuffling && (
                <button className="primary-btn reshuffle-btn" onClick={reShuffle} style={{marginTop: 0, padding: '0.6em 1.2em'}}>
                  🔄 재배치
                </button>
              )}
              {(() => {
                const hasAssignableStudents = pendingStudents.some(s => !excludedStudentIds.includes(s.id));
                const hasEmptySeats = seats.some(s => !s.excluded && !s.student);
                const canRandom = hasAssignableStudents && hasEmptySeats && !isShuffling;
                return (
                  <button className="primary-btn" style={{marginTop: 0, padding: '0.6em 1.2em'}} onClick={randomAssign} disabled={!canRandom}>
                    {isShuffling ? '배치 중...' : '랜덤 배치'}
                  </button>
                );
              })()}
            </div>

            <div className="seat-map-container" id="seat-map-capture" ref={seatMapRef}>
              <div className="grid-wrapper" id="grid-wrapper-capture" style={{ zoom: mapScale }}>
                {viewMode === 'student' && <div className="glass-panel teacher-desk">교 탁</div>}
                
                <div 
                  className="seat-grid"  
                  style={{ 
                    gridTemplateColumns: `repeat(${cols}, 1fr)`,
                    gridTemplateRows: `repeat(${rows}, 1fr)`
                  }}
                >
                  {(viewMode === 'student' ? [...seats].reverse() : seats).map(seat => {
                    const isLanded = landedSeatIds.includes(seat.id);
                    const seatClass = [
                      'glass-panel seat',
                      seat.excluded ? 'excluded' : '',
                      seat.student ? 'filled' : '',
                      isShuffling && seat.student ? 'shuffling' : '',
                      isLanded ? 'landed' : ''
                    ].filter(Boolean).join(' ');
                    
                    return (
                    <div 
                      key={seat.id} 
                      className={seatClass}
                      onClick={() => !isShuffling && toggleExclude(seat.id)}
                      onDragOver={handleDragOver}
                      onDrop={(e) => handleDrop(e, seat.id)}
                    >
                      {!seat.student && !seat.excluded && (
                        <span className="seat-number">
                          {(seat.id % cols) * rows + (rows - Math.floor(seat.id / cols))}
                        </span>
                      )}
                      
                      {seat.student && (
                        <div 
                          className="student-card" 
                          style={{border: 'none', background: 'transparent', boxShadow: 'none', padding: 0}}
                          draggable={!isShuffling}
                          onDragStart={(e) => {
                            e.stopPropagation();
                            handleDragStart(e, seat.student, seat.id);
                          }}
                        >
                           <img src={getImageUrl(seat.student)} alt={seat.student.name} className="student-photo" draggable="false" style={getPhotoStyle(45)} />
                           <span className="student-name" style={{fontSize: '0.6rem', width: '70px'}}>{seat.student.name}</span>
                           <button 
                              className="remove-btn" 
                              onClick={(e) => removeFromSeat(e, seat.id)} 
                              onPointerDown={(e) => e.stopPropagation()}
                              onMouseDown={(e) => e.stopPropagation()}
                              data-html2canvas-ignore
                           >
                              x
                           </button>
                        </div>
                      )}
                    </div>
                  );})}
                </div>
                
                {viewMode !== 'student' && <div className="glass-panel teacher-desk">교 탁</div>}
              </div>
            </div>
          </div>

        </div>
      )}

      {showExcelModal && (
        <div className="setup-overlay" onClick={() => setShowExcelModal(false)}>
          <div className="glass-panel setup-modal" onClick={e => e.stopPropagation()} style={{ width: '440px', gap: '1.2rem' }}>
            <h2 className="setup-title" style={{ fontSize: '1.4rem' }}>엑셀 내보내기</h2>
            <p style={{ opacity: 0.8, fontSize: '0.95rem', margin: 0 }}>사진을 포함하시겠습니까?</p>
            <div style={{ display: 'flex', gap: '0.8rem', justifyContent: 'center' }}>
              <button className="primary-btn" style={{ marginTop: 0, padding: '0.6em 1.5em', fontSize: '1rem' }} onClick={() => exportExcel(true)}>
                📸 사진 포함 (.xlsx)
              </button>
              <button className="btn-secondary" style={{ padding: '0.6em 1.5em', fontSize: '1rem' }} onClick={() => exportExcel(false)}>
                📄 사진 미포함 (.csv)
              </button>
            </div>
            <button className="btn-secondary" style={{ fontSize: '0.85rem', opacity: 0.6 }} onClick={() => setShowExcelModal(false)}>취소</button>
          </div>
        </div>
      )}
    </div>
  );
}

export default App;
