import React, { useState } from 'react';
import html2canvas from 'html2canvas';
import { jsPDF } from 'jspdf';
import ExcelJS from 'exceljs';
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
  
  // Layout states
  const [sidebarWidth, setSidebarWidth] = useState(320);
  const [isResizing, setIsResizing] = useState(false);
  
  // Zoom state
  const [mapScale, setMapScale] = useState(1);
  const seatMapRef = React.useRef(null);
  const [showExcelModal, setShowExcelModal] = useState(false);

  // Strip only the extension from the filename
  const parseName = (filename) => {
    return filename.split('.').slice(0, -1).join('.');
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
    
    const loadedStudents = imageFiles.map((file, index) => {
      const filename = file.name;
      const name = parseName(filename);
      return {
        id: index,
        filename,
        name,
        url: URL.createObjectURL(file)
      };
    });
    
    setPendingStudents(loadedStudents);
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
    const targetSeat = seats.find(s => s.id === targetSeatId);
    if (!targetSeat || targetSeat.excluded) return;

    const studentIdStr = e.dataTransfer.getData('studentId');
    if (!studentIdStr) return;
    const studentId = parseInt(studentIdStr, 10);
    const fromSeatIdStr = e.dataTransfer.getData('fromSeatId');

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
    const fromSeatIdStr = e.dataTransfer.getData('fromSeatId');
    if (!fromSeatIdStr) return; // Not coming from a seat
    const fromSeatId = parseInt(fromSeatIdStr, 10);
    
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

  const randomAssign = () => {
    const availableSeats = seats.filter(s => !s.excluded && !s.student);
    const studentsToAssign = pendingStudents.filter(s => !excludedStudentIds.includes(s.id));
    const studentsToKeep = pendingStudents.filter(s => excludedStudentIds.includes(s.id));
    
    // Shuffle students
    for (let i = studentsToAssign.length - 1; i > 0; i--) {
      const j = Math.floor(Math.random() * (i + 1));
      [studentsToAssign[i], studentsToAssign[j]] = [studentsToAssign[j], studentsToAssign[i]];
    }

    // Shuffle available seats
    for (let i = availableSeats.length - 1; i > 0; i--) {
      const j = Math.floor(Math.random() * (i + 1));
      [availableSeats[i], availableSeats[j]] = [availableSeats[j], availableSeats[i]];
    }

    const newSeats = [...seats];
    let assignCount = Math.min(availableSeats.length, studentsToAssign.length);

    for (let i = 0; i < assignCount; i++) {
      const seatIndex = newSeats.findIndex(s => s.id === availableSeats[i].id);
      newSeats[seatIndex].student = studentsToAssign[i];
    }

    setSeats(newSeats);
    setPendingStudents([...studentsToKeep, ...studentsToAssign.slice(assignCount)]);
  };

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

  const exportExcel = async (withPhotos) => {
    setShowExcelModal(false);
    
    if (!withPhotos) {
      // 사진 미포함: 기존 CSV 방식
      const csvRows = [];
      for (let r = 0; r < rows; r++) {
        const rowData = [];
        for (let c = 0; c < cols; c++) {
          const seatIndex = r * cols + c;
          const seat = seats[seatIndex];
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
    const imgHeightPt = 85;
    const imgHeightPx = imgHeightPt * 1.33 - 6;
    const nameRowH = 22;
    
    // 인쇄: 한 페이지에 맞춤 + 가운데 정렬
    ws.pageSetup = {
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 1,
      horizontalCentered: true,
      verticalCentered: true,
    };
    
    const thickBorder = { style: 'medium', color: { argb: 'FF000000' } };
    const thinBorder = { style: 'thin', color: { argb: 'FF999999' } };
    
    for (let r = 0; r < rows; r++) {
      const excelImgRow = r * 3 + 1;
      const excelNameRow = r * 3 + 2;
      const excelSepRow = r * 3 + 3;
      ws.getRow(excelImgRow).height = imgHeightPt;
      ws.getRow(excelNameRow).height = nameRowH;
      if (r < rows - 1) ws.getRow(excelSepRow).height = 8;
      
      for (let c = 0; c < cols; c++) {
        const seatIndex = r * cols + c;
        const seat = seats[seatIndex];
        const excelCol = c * 2 + 1;
        const excelSepCol = c * 2 + 2;
        
        if (r === 0) {
          ws.getColumn(excelCol).width = colWidthChars;
          if (c < cols - 1) ws.getColumn(excelSepCol).width = 1.5;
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
            
            const imageId = wb.addImage({ buffer: arrayBuf, extension: imgType });
            ws.addImage(imageId, {
              tl: { col: (c * 2) + 0.05, row: (r * 3) + 0.05 },
              ext: { width: imgWidthPx, height: imgHeightPx },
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
    const deskRow = rows * 3 + 1;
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
              <label>사진 폴더 선택</label>
              <div style={{ display: 'flex', alignItems: 'center', gap: '1rem' }}>
                <label htmlFor="folder-upload" className="btn-secondary" style={{ cursor: 'pointer', padding: '0.4em 1em', fontSize: '0.9rem' }}>
                  폴더 선택
                </label>
                <span style={{ fontSize: '0.9rem', opacity: 0.7 }}>
                  {folderStatus ? folderStatus : "선택된 폴더 없음"}
                </span>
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
              <button 
                className="btn-secondary" 
                onClick={toggleAllExclude} 
                style={{ fontSize: '0.9rem', padding: '0.5em 1em', borderColor: '#bd93f9', color: theme === 'dark' ? '#bd93f9' : '#8e44ad' }}
              >
                전체 제외/해제
              </button>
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
                  draggable
                  onDragStart={(e) => handleDragStart(e, student)}
                >
                  <img src={getImageUrl(student)} alt={student.name} className="student-photo" draggable="false" />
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
              <button className="btn-secondary" onClick={toggleTheme} style={{marginRight: 'auto'}}>
                {theme === 'dark' ? '☀️ 라이트 모드' : '🌙 다크 모드'}
              </button>
              
              <button className="btn-secondary" onClick={() => setSetupComplete(false)}>설정 다시하기</button>
              <button className="btn-secondary" onClick={resetSeats} style={{borderColor: '#ffb86c', color: '#ffb86c'}}>배치 초기화</button>
              <button className="btn-secondary" onClick={() => setShowExcelModal(true)} style={{borderColor: '#4bc0c0', color: '#4bc0c0'}}>엑셀 내보내기</button>
              <button className="btn-secondary" onClick={exportPDF} style={{borderColor: '#ff6384', color: '#ff6384'}}>PDF 저장</button>
              <button className="primary-btn" style={{marginTop: 0, padding: '0.6em 1.2em'}} onClick={randomAssign}>랜덤 배치</button>
            </div>

            <div className="seat-map-container" id="seat-map-capture" ref={seatMapRef}>
              <div className="grid-wrapper" id="grid-wrapper-capture" style={{ zoom: mapScale }}>
                <div 
                  className="seat-grid"  
                  style={{ 
                    gridTemplateColumns: `repeat(${cols}, 1fr)`,
                    gridTemplateRows: `repeat(${rows}, 1fr)`
                  }}
                >
                  {seats.map(seat => (
                    <div 
                      key={seat.id} 
                      className={`glass-panel seat ${seat.excluded ? 'excluded' : ''} ${seat.student ? 'filled' : ''}`}
                      onClick={() => toggleExclude(seat.id)}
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
                          draggable
                          onDragStart={(e) => {
                            e.stopPropagation();
                            handleDragStart(e, seat.student, seat.id);
                          }}
                        >
                           <img src={getImageUrl(seat.student)} alt={seat.student.name} className="student-photo" draggable="false" style={{width: '45px', height: '45px'}} />
                           <span className="student-name" style={{fontSize: '0.75rem', width: '70px'}}>{seat.student.name}</span>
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
                  ))}
                </div>
                
                <div className="glass-panel teacher-desk">교 탁</div>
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
