// ==================== GLOBAL STATE MANAGEMENT ==================== //

class StudentDataManager {
    constructor() {
        this.data = [];
        this.originalData = [];
        this.headers = [];
        this.filteredData = [];
        this.currentEditCell = null;
        this.fileName = '효진쌤_내학생';
        this.isSearchActive = false;
        
        // 페이지네이션 관련 프로퍼티
        this.currentPage = 1;
        this.pageSize = 30;
        this.totalPages = 1;
        this.displayedData = [];
        
        // 캐시 관련 설정
        this.cacheKey = 'hjssam_student_data';
        this.cacheExpiry = 24 * 60 * 60 * 1000; // 24시간 (밀리초)
        
        this.validators = {
            studentName: (value) => /^[가-힣a-zA-Z\s]{1,20}$/.test(value?.toString() || ''),
            studentId: (value) => /^\d{4,12}$/.test(value?.toString() || ''),
            grade: (value) => {
                const num = parseInt(value);
                return !isNaN(num) && num >= 1 && num <= 12;
            },
            score: (value) => {
                const num = parseFloat(value);
                return !isNaN(num) && num >= 0 && num <= 100;
            },
            email: (value) => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(value?.toString() || ''),
            phone: (value) => /^[0-9-+\s()]{8,20}$/.test(value?.toString() || ''),
            default: (value) => value !== undefined && value !== null && value.toString().trim() !== ''
        };
        
        this.init();
    }

    init() {
        this.setupEventListeners();
        this.loadFromCache(); // 캐시에서 데이터 복원 시도
        
        // 캐시된 데이터가 없으면 업로드 섹션 표시
        if (this.data.length === 0) {
            this.showSection('upload');
        } else {
            this.showSection('data');
        }
        
        // 캐시 상태 UI 업데이트
        this.updateCacheStatusUI();
    }

    // ==================== EVENT LISTENERS ==================== //

    setupEventListeners() {
        // File upload listeners
        const fileInput = document.getElementById('fileInput');
        const uploadButton = document.getElementById('uploadButton');
        const uploadArea = document.getElementById('uploadArea');

        fileInput.addEventListener('change', (e) => this.handleFileSelect(e.target.files[0]));
        uploadButton.addEventListener('click', () => fileInput.click());

        // Drag and drop listeners
        uploadArea.addEventListener('dragover', this.handleDragOver.bind(this));
        uploadArea.addEventListener('dragleave', this.handleDragLeave.bind(this));
        uploadArea.addEventListener('drop', this.handleDrop.bind(this));

        // Control button listeners
        document.getElementById('addRowButton').addEventListener('click', () => this.addNewRow());
        
        // Export dropdown functionality
        document.getElementById('exportButton').addEventListener('click', () => this.toggleExportDropdown());
        document.getElementById('exportCurrent').addEventListener('click', () => this.exportToExcel('current'));
        document.getElementById('exportFiltered').addEventListener('click', () => this.exportToExcel('filtered'));
        document.getElementById('exportAll').addEventListener('click', () => this.exportToExcel('all'));
        
        document.getElementById('newFileButton').addEventListener('click', () => this.newFile());

        // Close export dropdown when clicking outside
        document.addEventListener('click', (e) => {
            const dropdown = document.getElementById('exportOptions');
            const button = document.getElementById('exportButton');
            if (!dropdown.contains(e.target) && !button.contains(e.target)) {
                dropdown.classList.add('hidden');
            }
        });

        // Search functionality
        document.getElementById('searchInput').addEventListener('input', (e) => this.handleSearch(e.target.value));
        document.getElementById('clearSearch').addEventListener('click', () => this.clearSearch());

        // Modal listeners
        document.getElementById('closeModal').addEventListener('click', () => this.closeEditModal());
        document.getElementById('cancelEdit').addEventListener('click', () => this.closeEditModal());
        document.getElementById('saveEdit').addEventListener('click', () => this.saveEdit());
        document.getElementById('editInput').addEventListener('keypress', (e) => {
            if (e.key === 'Enter') this.saveEdit();
            if (e.key === 'Escape') this.closeEditModal();
        });

        // Error section
        document.getElementById('retryButton').addEventListener('click', () => this.showSection('upload'));

        // Cache clear button
        document.getElementById('cacheClearBtn').addEventListener('click', () => this.handleCacheClear());

        // Global keyboard shortcuts
        document.addEventListener('keydown', (e) => {
            if (e.ctrlKey || e.metaKey) {
                switch(e.key) {
                    case 's':
                        e.preventDefault();
                        this.exportToExcel('current');
                        break;
                    case 'f':
                        e.preventDefault();
                        document.getElementById('searchInput').focus();
                        break;
                    case 'n':
                        e.preventDefault();
                        this.newFile();
                        break;
                }
            }
        });

        // 페이지네이션 이벤트 리스너
        document.getElementById('firstPageBtn').addEventListener('click', () => this.goToPage(1));
        document.getElementById('prevPageBtn').addEventListener('click', () => this.goToPage(this.currentPage - 1));
        document.getElementById('nextPageBtn').addEventListener('click', () => this.goToPage(this.currentPage + 1));
        document.getElementById('lastPageBtn').addEventListener('click', () => this.goToPage(this.totalPages));
        document.getElementById('pageSizeSelect').addEventListener('change', (e) => this.changePageSize(parseInt(e.target.value)));

        // 테이블 드래그 스크롤 기능
        this.setupTableDragScroll();
    }

    // ==================== FILE HANDLING ==================== //

    handleDragOver(e) {
        e.preventDefault();
        e.stopPropagation();
        document.getElementById('uploadArea').classList.add('drag-over');
    }

    handleDragLeave(e) {
        e.preventDefault();
        e.stopPropagation();
        document.getElementById('uploadArea').classList.remove('drag-over');
    }

    handleDrop(e) {
        e.preventDefault();
        e.stopPropagation();
        document.getElementById('uploadArea').classList.remove('drag-over');
        
        const files = Array.from(e.dataTransfer.files);
        const excelFile = files.find(file => 
            file.type === 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' ||
            file.type === 'application/vnd.ms-excel' ||
            file.name.endsWith('.xlsx') ||
            file.name.endsWith('.xls')
        );

        if (excelFile) {
            this.handleFileSelect(excelFile);
        } else {
            this.showError('엑셀 파일(.xlsx, .xls)만 업로드 가능합니다.');
        }
    }

    handleFileSelect(file) {
        if (!file) return;

        // Validate file type
        const validTypes = [
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            'application/vnd.ms-excel'
        ];
        
        if (!validTypes.includes(file.type) && !file.name.match(/\.(xlsx|xls)$/i)) {
            this.showError('지원하지 않는 파일 형식입니다. 엑셀 파일(.xlsx, .xls)을 업로드해주세요.');
            return;
        }

        // Validate file size (10MB limit)
        if (file.size > 10 * 1024 * 1024) {
            this.showError('파일 크기가 너무 큽니다. 10MB 이하의 파일을 업로드해주세요.');
            return;
        }

        this.fileName = file.name.replace(/\.(xlsx|xls)$/i, '');
        this.processExcelFile(file);
    }

    processExcelFile(file) {
        this.showSection('loading');

        const reader = new FileReader();
        reader.onload = (e) => {
            try {
                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, { 
                    type: 'array',
                    cellDates: true,
                    cellNF: false,
                    cellText: false 
                });

                if (workbook.SheetNames.length === 0) {
                    throw new Error('엑셀 파일에 시트가 없습니다.');
                }

                // Use first sheet
                const firstSheetName = workbook.SheetNames[0];
                const worksheet = workbook.Sheets[firstSheetName];
                
                // Convert to JSON with header row
                const jsonData = XLSX.utils.sheet_to_json(worksheet, {
                    header: 1,
                    defval: '',
                    blankrows: false
                });

                if (jsonData.length < 2) {
                    throw new Error('엑셀 파일에 데이터가 부족합니다. 최소 헤더와 1개 이상의 데이터 행이 필요합니다.');
                }

                this.processData(jsonData);

            } catch (error) {
                console.error('Excel processing error:', error);
                this.showError(`파일 처리 중 오류가 발생했습니다: ${error.message}`);
            }
        };

        reader.onerror = () => {
            this.showError('파일을 읽는 중 오류가 발생했습니다.');
        };

        reader.readAsArrayBuffer(file);
    }

    processData(jsonData) {
        // Extract headers (first row)
        this.headers = jsonData[0].map((header, index) => 
            header ? String(header).trim() : `컬럼${index + 1}`
        );

        // Extract data rows - 모든 필드가 비어있는 행 제외
        const dataRows = jsonData.slice(1).filter(row => 
            row.some(cell => cell !== null && cell !== undefined && String(cell).trim() !== '')
        );

        // Convert to objects
        this.originalData = dataRows.map((row, index) => {
            const obj = { _id: index + 1 };
            this.headers.forEach((header, colIndex) => {
                obj[header] = row[colIndex] !== undefined ? row[colIndex] : '';
            });
            return obj;
        });

        this.data = JSON.parse(JSON.stringify(this.originalData));
        this.filteredData = [...this.data];

        // 데이터를 캐시에 저장
        this.saveToCache();

        this.renderTable();
        this.updateDataCount();
        this.updateCacheStatusUI(); // 캐시 상태 UI 업데이트
        this.showSection('data');
    }

    // ==================== TABLE RENDERING ==================== //

    renderTable() {
        const tableHead = document.getElementById('tableHead');
        const tableBody = document.getElementById('tableBody');

        // Clear existing content
        tableHead.innerHTML = '';
        tableBody.innerHTML = '';

        // Create header row
        const headerRow = document.createElement('tr');
        this.headers.forEach(header => {
            const th = document.createElement('th');
            th.textContent = header;
            th.style.cursor = 'pointer';
            th.addEventListener('click', () => this.sortByColumn(header));
            headerRow.appendChild(th);
        });
        tableHead.appendChild(headerRow);

        // 페이지네이션을 위한 데이터 계산
        this.updatePagination();
        
        // Create data rows - 현재 페이지의 데이터만 표시
        this.displayedData.forEach((row, rowIndex) => {
            const tr = document.createElement('tr');
            tr.setAttribute('data-row-id', row._id);
            tr.classList.add('student-row');

            this.headers.forEach((header) => {
                const td = document.createElement('td');
                td.textContent = this.formatCellValue(row[header]);
                td.setAttribute('data-row-id', row._id);
                td.setAttribute('data-column', header);
                td.setAttribute('tabindex', '0');
                
                // Add click listener for editing
                td.addEventListener('click', () => this.openEditModal(row._id, header, row[header]));
                td.addEventListener('keypress', (e) => {
                    if (e.key === 'Enter' || e.key === ' ') {
                        this.openEditModal(row._id, header, row[header]);
                    }
                });

                tr.appendChild(td);
            });

            tableBody.appendChild(tr);
        });

        // 페이지네이션 UI 업데이트
        this.renderPagination();

        // Update table accessibility
        document.getElementById('dataTable').setAttribute('aria-label', `학생 데이터 테이블, ${this.filteredData.length}개 행`);
    }

    formatCellValue(value) {
        if (value === null || value === undefined) return '';
        if (typeof value === 'number') {
            // Check if it's a date serial number
            if (value > 25569 && value < 50000) {
                try {
                    const date = new Date((value - 25569) * 86400 * 1000);
                    // 간소한 날짜 형식: 2025.2.25
                    const year = date.getFullYear();
                    const month = date.getMonth() + 1; // 0-based이므로 +1
                    const day = date.getDate();
                    return `${year}.${month}.${day}`;
                } catch {
                    return value.toString();
                }
            }
            return value.toString();
        }
        
        // 문자열에서 날짜 패턴 감지 및 변환
        const dateString = String(value);
        
        // 이미 간소한 형식인지 확인 (예: 2025.2.25, 2025.02.25)
        const simpleFormat = /^\d{4}\.\d{1,2}\.\d{1,2}$/;
        if (simpleFormat.test(dateString)) {
            // 이미 원하는 형식이면 더 간소화 (예: 2025.02.25 → 2025.2.25)
            const parts = dateString.split('.');
            const year = parts[0];
            const month = parseInt(parts[1], 10); // 앞의 0 제거
            const day = parseInt(parts[2], 10); // 앞의 0 제거
            return `${year}.${month}.${day}`;
        }
        
        // 다른 날짜 형식들을 간소한 형식으로 변환
        const koreanDateFormats = [
            /(\d{4})년\s*(\d{1,2})월\s*(\d{1,2})일/, // 2025년 2월 25일
            /(\d{4})-(\d{1,2})-(\d{1,2})T(\d{1,2}):(\d{1,2}):(\d{1,2})\.(\d{3})Z/, // ISO 형식: 2025-02-05T14:59:08.000Z
            /(\d{4})-(\d{1,2})-(\d{1,2})/, // 2025-02-25
            /(\d{4})\/(\d{1,2})\/(\d{1,2})/, // 2025/02/25
            /(\d{1,2})\/(\d{1,2})\/(\d{4})/, // 02/25/2025 (미국 형식)
            /(\d{1,2})-(\d{1,2})-(\d{4})/ // 02-25-2025
        ];
        
        for (const format of koreanDateFormats) {
            const match = dateString.match(format);
            if (match) {
                if (format.source.includes('T.*Z')) {
                    // ISO 형식: 2025-02-05T14:59:08.000Z
                    const year = match[1];
                    const month = parseInt(match[2], 10);
                    const day = parseInt(match[3], 10);
                    return `${year}.${month}.${day}`;
                } else if (format.source.includes('(\\d{4})')) {
                    // 년도가 앞에 있는 경우
                    const year = match[1];
                    const month = parseInt(match[2], 10);
                    const day = parseInt(match[3], 10);
                    return `${year}.${month}.${day}`;
                } else {
                    // 년도가 뒤에 있는 경우 (미국 형식)
                    const month = parseInt(match[1], 10);
                    const day = parseInt(match[2], 10);
                    const year = match[3];
                    return `${year}.${month}.${day}`;
                }
            }
        }
        
        return dateString;
    }

    // ==================== DATA MANIPULATION ==================== //

    sortByColumn(columnName) {
        const isCurrentlySorted = this.filteredData.some((row, index) => {
            if (index === 0) return false;
            return this.compareValues(row[columnName], this.filteredData[index - 1][columnName]) < 0;
        });

        this.filteredData.sort((a, b) => {
            return isCurrentlySorted ? 
                this.compareValues(b[columnName], a[columnName]) : 
                this.compareValues(a[columnName], b[columnName]);
        });

        this.renderTable();
    }

    compareValues(a, b) {
        // Handle null/undefined values
        if (a == null && b == null) return 0;
        if (a == null) return -1;
        if (b == null) return 1;

        // Convert to strings for comparison
        const aStr = String(a).toLowerCase();
        const bStr = String(b).toLowerCase();

        // Try numeric comparison first
        const aNum = parseFloat(aStr);
        const bNum = parseFloat(bStr);
        
        if (!isNaN(aNum) && !isNaN(bNum)) {
            return aNum - bNum;
        }

        // String comparison with Korean support
        return aStr.localeCompare(bStr, 'ko-KR');
    }

    addNewRow() {
        const newId = Math.max(...this.data.map(row => row._id), 0) + 1;
        const newRow = { _id: newId };
        
        this.headers.forEach(header => {
            newRow[header] = '';
        });

        this.data.unshift(newRow); // Add at the beginning
        this.applyCurrentFilter();
        
        // 새 행 추가 후 캐시 업데이트
        this.saveToCache();
        
        this.renderTable();
        this.updateDataCount();

        // Focus on first cell of new row
        setTimeout(() => {
            const firstCell = document.querySelector(`[data-row-id="${newId}"]`);
            if (firstCell) {
                firstCell.click();
            }
        }, 100);
    }

    deleteRow(rowId) {
        this.data = this.data.filter(row => row._id !== rowId);
        this.applyCurrentFilter();
        
        // 행 삭제 후 캐시 업데이트
        this.saveToCache();
        
        this.renderTable();
        this.updateDataCount();
    }

    // ==================== SEARCH FUNCTIONALITY ==================== //

    handleSearch(searchTerm) {
        if (!searchTerm.trim()) {
            this.clearSearch();
            return;
        }

        this.isSearchActive = true;
        this.currentPage = 1; // 검색 시 첫 페이지로 이동
        const term = searchTerm.toLowerCase().trim();
        
        this.filteredData = this.data.filter(row => {
            return this.headers.some(header => {
                const value = String(row[header] || '').toLowerCase();
                return value.includes(term);
            });
        });

        this.renderTable();
        this.updateDataCount();
        this.updateTableStats(`"${searchTerm}" 검색 결과`);
    }

    clearSearch() {
        const searchInput = document.getElementById('searchInput');
        
        searchInput.value = '';
        this.isSearchActive = false;
        this.currentPage = 1; // 검색 해제 시 첫 페이지로 이동
        
        this.applyCurrentFilter();
        this.renderTable();
        this.updateDataCount();
        this.updateTableStats('전체 데이터를 표시하고 있습니다');
    }

    applyCurrentFilter() {
        this.filteredData = [...this.data];
    }

    // ==================== PAGINATION ==================== //

    updatePagination() {
        // 빈 행 필터링 (모든 필드가 비어있지 않은 행만)
        const validData = this.filteredData.filter(row => {
            return this.headers.some(header => {
                const value = row[header];
                return value !== null && value !== undefined && String(value).trim() !== '';
            });
        });

        this.totalPages = Math.ceil(validData.length / this.pageSize);
        
        // 현재 페이지가 총 페이지수를 초과하면 조정
        if (this.currentPage > this.totalPages && this.totalPages > 0) {
            this.currentPage = this.totalPages;
        }
        if (this.currentPage < 1) {
            this.currentPage = 1;
        }

        // 현재 페이지에 표시할 데이터 계산
        const startIndex = (this.currentPage - 1) * this.pageSize;
        const endIndex = startIndex + this.pageSize;
        this.displayedData = validData.slice(startIndex, endIndex);
    }

    renderPagination() {
        const container = document.getElementById('paginationContainer');
        const info = document.getElementById('paginationInfo');
        const pageNumbers = document.getElementById('pageNumbers');
        
        // 데이터가 페이지 사이즈보다 적으면 페이지네이션 숨기기
        const totalItems = this.filteredData.filter(row => {
            return this.headers.some(header => {
                const value = row[header];
                return value !== null && value !== undefined && String(value).trim() !== '';
            });
        }).length;

        if (totalItems <= this.pageSize) {
            container.classList.add('hidden');
            return;
        } else {
            container.classList.remove('hidden');
        }

        // 페이지 정보 업데이트
        const startItem = (this.currentPage - 1) * this.pageSize + 1;
        const endItem = Math.min(this.currentPage * this.pageSize, totalItems);
        info.textContent = `${startItem}-${endItem} of ${totalItems} 항목`;

        // 페이지 번호 버튼 생성
        pageNumbers.innerHTML = '';
        
        // 페이지 범위 계산 (최대 5개 페이지 버튼 표시)
        let startPage = Math.max(1, this.currentPage - 2);
        let endPage = Math.min(this.totalPages, startPage + 4);
        
        // 끝 페이지가 5개 미만이면 시작 페이지 조정
        if (endPage - startPage < 4) {
            startPage = Math.max(1, endPage - 4);
        }

        // 첫 페이지가 시작 페이지와 떨어져 있으면 생략 표시
        if (startPage > 1) {
            const firstBtn = this.createPageButton(1);
            pageNumbers.appendChild(firstBtn);
            
            if (startPage > 2) {
                const ellipsis = document.createElement('span');
                ellipsis.className = 'page-number ellipsis';
                ellipsis.textContent = '...';
                pageNumbers.appendChild(ellipsis);
            }
        }

        // 페이지 번호 버튼들
        for (let i = startPage; i <= endPage; i++) {
            const btn = this.createPageButton(i);
            if (i === this.currentPage) {
                btn.classList.add('active');
            }
            pageNumbers.appendChild(btn);
        }

        // 마지막 페이지가 끝 페이지와 떨어져 있으면 생략 표시
        if (endPage < this.totalPages) {
            if (endPage < this.totalPages - 1) {
                const ellipsis = document.createElement('span');
                ellipsis.className = 'page-number ellipsis';
                ellipsis.textContent = '...';
                pageNumbers.appendChild(ellipsis);
            }
            
            const lastBtn = this.createPageButton(this.totalPages);
            pageNumbers.appendChild(lastBtn);
        }

        // 네비게이션 버튼 상태 업데이트
        document.getElementById('firstPageBtn').disabled = this.currentPage === 1;
        document.getElementById('prevPageBtn').disabled = this.currentPage === 1;
        document.getElementById('nextPageBtn').disabled = this.currentPage === this.totalPages;
        document.getElementById('lastPageBtn').disabled = this.currentPage === this.totalPages;
    }

    createPageButton(pageNum) {
        const btn = document.createElement('button');
        btn.className = 'page-number shimmer-effect';
        btn.textContent = pageNum;
        btn.addEventListener('click', () => this.goToPage(pageNum));
        return btn;
    }

    goToPage(page) {
        if (page < 1 || page > this.totalPages || page === this.currentPage) {
            return;
        }
        
        this.currentPage = page;
        this.renderTable();
    }

    changePageSize(newSize) {
        this.pageSize = newSize;
        this.currentPage = 1; // 페이지 사이즈 변경시 첫 페이지로
        this.renderTable();
    }

    // ==================== TABLE DRAG SCROLL ==================== //

    setupTableDragScroll() {
        const tableContainer = document.getElementById('tableContainer');
        let isDown = false;
        let startX;
        let scrollLeft;

        tableContainer.addEventListener('mousedown', (e) => {
            // 테이블 셀 클릭은 무시 (편집 기능과 충돌 방지)
            if (e.target.tagName === 'TD' || e.target.tagName === 'TH') {
                return;
            }
            
            isDown = true;
            tableContainer.style.cursor = 'grabbing';
            startX = e.pageX - tableContainer.offsetLeft;
            scrollLeft = tableContainer.scrollLeft;
        });

        tableContainer.addEventListener('mouseleave', () => {
            isDown = false;
            tableContainer.style.cursor = 'grab';
        });

        tableContainer.addEventListener('mouseup', () => {
            isDown = false;
            tableContainer.style.cursor = 'grab';
        });

        tableContainer.addEventListener('mousemove', (e) => {
            if (!isDown) return;
            e.preventDefault();
            const x = e.pageX - tableContainer.offsetLeft;
            const walk = (x - startX) * 2; // 스크롤 속도 조절
            tableContainer.scrollLeft = scrollLeft - walk;
        });

        // 터치 디바이스 지원
        let touchStartX = 0;
        let touchScrollLeft = 0;

        tableContainer.addEventListener('touchstart', (e) => {
            if (e.target.tagName === 'TD' || e.target.tagName === 'TH') {
                return;
            }
            touchStartX = e.touches[0].pageX - tableContainer.offsetLeft;
            touchScrollLeft = tableContainer.scrollLeft;
        });

        tableContainer.addEventListener('touchmove', (e) => {
            if (e.target.tagName === 'TD' || e.target.tagName === 'TH') {
                return;
            }
            e.preventDefault();
            const x = e.touches[0].pageX - tableContainer.offsetLeft;
            const walk = (x - touchStartX) * 1.5;
            tableContainer.scrollLeft = touchScrollLeft - walk;
        });

        // 키보드 내비게이션
        tableContainer.addEventListener('keydown', (e) => {
            const scrollAmount = 100;
            switch(e.key) {
                case 'ArrowLeft':
                    e.preventDefault();
                    tableContainer.scrollLeft -= scrollAmount;
                    break;
                case 'ArrowRight':
                    e.preventDefault();
                    tableContainer.scrollLeft += scrollAmount;
                    break;
                case 'Home':
                    e.preventDefault();
                    tableContainer.scrollLeft = 0;
                    break;
                case 'End':
                    e.preventDefault();
                    tableContainer.scrollLeft = tableContainer.scrollWidth;
                    break;
            }
        });

        // 스크롤 위치 표시기
        this.setupScrollIndicator(tableContainer);
    }

    setupScrollIndicator(container) {
        // 스크롤 진행률 표시
        container.addEventListener('scroll', () => {
            const scrollProgress = container.scrollLeft / (container.scrollWidth - container.clientWidth);
            const progressPercent = Math.round(scrollProgress * 100);
            
            // 진행률이 0% 또는 100%가 아닐 때만 표시
            if (progressPercent > 0 && progressPercent < 100) {
                this.showScrollProgress(progressPercent);
            } else {
                this.hideScrollProgress();
            }
        });
    }

    showScrollProgress(percent) {
        let indicator = document.getElementById('scrollIndicator');
        if (!indicator) {
            indicator = document.createElement('div');
            indicator.id = 'scrollIndicator';
            indicator.style.cssText = `
                position: fixed;
                top: 20px;
                right: 20px;
                background: var(--system-grouped-background);
                backdrop-filter: blur(20px);
                -webkit-backdrop-filter: blur(20px);
                border: 1px solid var(--separator);
                color: var(--label-primary);
                padding: 8px 12px;
                border-radius: 8px;
                font-size: 0.75rem;
                font-weight: 500;
                z-index: 100;
                transition: opacity 0.3s ease;
                box-shadow: 0 4px 12px rgba(0, 0, 0, 0.2);
            `;
            document.body.appendChild(indicator);
        }
        
        indicator.textContent = `${percent}%`;
        indicator.style.opacity = '1';
        
        // 2초 후 자동 숨김
        clearTimeout(indicator.hideTimer);
        indicator.hideTimer = setTimeout(() => {
            indicator.style.opacity = '0';
        }, 2000);
    }

    hideScrollProgress() {
        const indicator = document.getElementById('scrollIndicator');
        if (indicator) {
            indicator.style.opacity = '0';
        }
    }

    // ==================== CELL EDITING ==================== //

    openEditModal(rowId, columnName, currentValue) {
        this.currentEditCell = { rowId, columnName, currentValue };
        
        const modal = document.getElementById('editModal');
        const label = document.getElementById('editLabel');
        const input = document.getElementById('editInput');
        const validationMessage = document.getElementById('validationMessage');
        
        label.textContent = `${columnName}:`;
        input.value = currentValue || '';
        input.placeholder = this.getPlaceholder(columnName);
        
        validationMessage.classList.add('hidden');
        validationMessage.textContent = '';
        
        modal.classList.remove('hidden');
        input.focus();
        input.select();

        // Add real-time validation
        input.oninput = () => this.validateInput(input.value, columnName);
    }

    closeEditModal() {
        const modal = document.getElementById('editModal');
        modal.classList.add('hidden');
        this.currentEditCell = null;
    }

    validateInput(value, columnName) {
        const validationMessage = document.getElementById('validationMessage');
        
        // Determine validator based on column name patterns
        let validator = this.validators.default;
        const lowerColumnName = columnName.toLowerCase();
        
        if (lowerColumnName.includes('이름') || lowerColumnName.includes('name')) {
            validator = this.validators.studentName;
        } else if (lowerColumnName.includes('학번') || lowerColumnName.includes('id')) {
            validator = this.validators.studentId;
        } else if (lowerColumnName.includes('학년') || lowerColumnName.includes('grade')) {
            validator = this.validators.grade;
        } else if (lowerColumnName.includes('점수') || lowerColumnName.includes('score')) {
            validator = this.validators.score;
        } else if (lowerColumnName.includes('이메일') || lowerColumnName.includes('email')) {
            validator = this.validators.email;
        } else if (lowerColumnName.includes('전화') || lowerColumnName.includes('phone')) {
            validator = this.validators.phone;
        }

        const isValid = validator(value);
        
        if (!isValid && value.trim() !== '') {
            validationMessage.textContent = this.getValidationMessage(columnName);
            validationMessage.className = 'validation-message error';
            validationMessage.classList.remove('hidden');
            return false;
        } else {
            validationMessage.classList.add('hidden');
            return true;
        }
    }

    getPlaceholder(columnName) {
        const lowerColumnName = columnName.toLowerCase();
        
        if (lowerColumnName.includes('이름') || lowerColumnName.includes('name')) {
            return '한글/영문 이름 (1-20자)';
        } else if (lowerColumnName.includes('학번') || lowerColumnName.includes('id')) {
            return '숫자 4-12자리';
        } else if (lowerColumnName.includes('학년') || lowerColumnName.includes('grade')) {
            return '1-12 사이의 숫자';
        } else if (lowerColumnName.includes('점수') || lowerColumnName.includes('score')) {
            return '0-100 사이의 점수';
        } else if (lowerColumnName.includes('이메일') || lowerColumnName.includes('email')) {
            return 'example@example.com';
        } else if (lowerColumnName.includes('전화') || lowerColumnName.includes('phone')) {
            return '010-1234-5678';
        }
        
        return '값을 입력하세요';
    }

    getValidationMessage(columnName) {
        const lowerColumnName = columnName.toLowerCase();
        
        if (lowerColumnName.includes('이름') || lowerColumnName.includes('name')) {
            return '한글 또는 영문으로 1-20자 이내로 입력하세요';
        } else if (lowerColumnName.includes('학번') || lowerColumnName.includes('id')) {
            return '숫자 4-12자리로 입력하세요';
        } else if (lowerColumnName.includes('학년') || lowerColumnName.includes('grade')) {
            return '1부터 12까지의 숫자를 입력하세요';
        } else if (lowerColumnName.includes('점수') || lowerColumnName.includes('score')) {
            return '0부터 100까지의 점수를 입력하세요';
        } else if (lowerColumnName.includes('이메일') || lowerColumnName.includes('email')) {
            return '올바른 이메일 형식을 입력하세요';
        } else if (lowerColumnName.includes('전화') || lowerColumnName.includes('phone')) {
            return '올바른 전화번호 형식을 입력하세요';
        }
        
        return '올바른 값을 입력하세요';
    }

    saveEdit() {
        if (!this.currentEditCell) return;

        const input = document.getElementById('editInput');
        const newValue = input.value.trim();
        const { rowId, columnName } = this.currentEditCell;

        // Validate input
        if (!this.validateInput(newValue, columnName)) {
            return;
        }

        // Find and update the row in data
        const rowIndex = this.data.findIndex(row => row._id === rowId);
        if (rowIndex !== -1) {
            this.data[rowIndex][columnName] = newValue;
        }

        // Update filtered data as well
        const filteredRowIndex = this.filteredData.findIndex(row => row._id === rowId);
        if (filteredRowIndex !== -1) {
            this.filteredData[filteredRowIndex][columnName] = newValue;
        }

        // 변경된 데이터를 캐시에 저장
        this.saveToCache();

        // Re-render table to show changes
        this.renderTable();
        this.closeEditModal();

        // Show success feedback
        this.showToast('데이터가 저장되었습니다', 'success');
    }

    // ==================== EXCEL EXPORT ==================== //

    toggleExportDropdown() {
        const dropdown = document.getElementById('exportOptions');
        dropdown.classList.toggle('hidden');
    }

    exportToExcel(exportType = 'current') {
        try {
            // 드롭다운 닫기
            document.getElementById('exportOptions').classList.add('hidden');
            
            let dataToExport;
            let filenameSuffix = '';

            // 내보내기 타입에 따라 데이터 선택
            switch (exportType) {
                case 'current':
                    // 현재 페이지만
                    dataToExport = this.displayedData && this.displayedData.length > 0 
                        ? this.displayedData 
                        : this.filteredData;
                    
                    if (this.totalPages > 1) {
                        filenameSuffix = `_페이지${this.currentPage}`;
                    }
                    
                    const searchInput = document.getElementById('searchInput');
                    if (searchInput && searchInput.value.trim()) {
                        filenameSuffix += `_검색결과`;
                    }
                    break;
                    
                case 'filtered':
                    // 검색/필터링된 전체 데이터
                    dataToExport = this.filteredData.length > 0 ? this.filteredData : this.data;
                    
                    const searchTerm = document.getElementById('searchInput').value.trim();
                    if (searchTerm) {
                        filenameSuffix = '_검색결과_전체';
                    } else {
                        filenameSuffix = '_필터링결과';
                    }
                    break;
                    
                case 'all':
                    // 전체 데이터 (원본)
                    dataToExport = this.data;
                    filenameSuffix = '_전체';
                    break;
                    
                default:
                    dataToExport = this.displayedData || this.filteredData;
            }

            // 빈 행 필터링 (모든 필드가 비어있는 행 제외)
            const validData = dataToExport.filter(row => {
                return this.headers.some(header => {
                    const value = row[header];
                    return value !== null && value !== undefined && String(value).trim() !== '';
                });
            });

            if (validData.length === 0) {
                this.showToast('내보낼 데이터가 없습니다', 'error');
                return;
            }

            // 데이터를 화면 표시 형식으로 변환 (formatCellValue 적용)
            const exportData = validData.map(row => {
                const exportRow = {};
                this.headers.forEach(header => {
                    // formatCellValue를 사용해서 화면에 표시되는 것과 동일한 형식으로 변환
                    exportRow[header] = this.formatCellValue(row[header]);
                });
                return exportRow;
            });

            // Create workbook and worksheet
            const wb = XLSX.utils.book_new();
            const ws = XLSX.utils.json_to_sheet(exportData);

            // Set column widths for better readability
            const colWidths = this.headers.map(header => {
                const maxLength = Math.max(
                    header.length,
                    ...validData.map(row => String(this.formatCellValue(row[header]) || '').length)
                );
                return { wch: Math.min(Math.max(maxLength, 10), 50) };
            });
            ws['!cols'] = colWidths;

            // Add the worksheet to workbook
            XLSX.utils.book_append_sheet(wb, ws, '학생데이터');

            // Generate filename with timestamp and additional info
            const now = new Date();
            const timestamp = now.toISOString().slice(0, 16).replace(/[:-]/g, '').replace('T', '_');
            const filename = `${this.fileName}${filenameSuffix}_${timestamp}.xlsx`;

            // Write file
            XLSX.writeFile(wb, filename, { compression: true });
            
            // 성공 메시지에 내보낸 데이터 개수 포함
            this.showToast(`${filename} 파일이 다운로드되었습니다 (${validData.length}개 항목)`, 'success');

        } catch (error) {
            console.error('Export error:', error);
            this.showError(`파일 내보내기 중 오류가 발생했습니다: ${error.message}`);
        }
    }

    // ==================== UI STATE MANAGEMENT ==================== //

    showSection(sectionName) {
        const sections = ['upload', 'loading', 'data', 'error'];
        
        sections.forEach(section => {
            const element = document.getElementById(`${section}Section`);
            if (element) {
                if (section === sectionName) {
                    element.classList.remove('hidden');
                } else {
                    element.classList.add('hidden');
                }
            }
        });
    }

    showError(message) {
        document.getElementById('errorMessage').textContent = message;
        this.showSection('error');
    }

    updateDataCount() {
        const totalCount = this.data.length;
        const filteredCount = this.filteredData.length;
        const countElement = document.getElementById('dataCount');
        
        if (this.isSearchActive && filteredCount !== totalCount) {
            countElement.textContent = `${filteredCount}개 (전체 ${totalCount}개 중)`;
        } else {
            countElement.textContent = `${totalCount}개 항목`;
        }
    }

    updateTableStats(message) {
        document.getElementById('tableStats').textContent = message;
    }

    showToast(message, type = 'info') {
        // Create toast element
        const toast = document.createElement('div');
        toast.className = `toast toast-${type}`;
        toast.textContent = message;
        
        // Style the toast
        Object.assign(toast.style, {
            position: 'fixed',
            top: '20px',
            right: '20px',
            padding: '12px 20px',
            borderRadius: '8px',
            color: 'white',
            fontWeight: '500',
            zIndex: '10000',
            opacity: '0',
            transform: 'translateX(100%)',
            transition: 'all 0.3s ease-in-out',
            fontSize: '14px',
            maxWidth: '300px',
            wordWrap: 'break-word'
        });

        // Set background color based on type
        switch(type) {
            case 'success':
                toast.style.backgroundColor = '#059669';
                break;
            case 'error':
                toast.style.backgroundColor = '#dc2626';
                break;
            case 'warning':
                toast.style.backgroundColor = '#d97706';
                break;
            default:
                toast.style.backgroundColor = '#2563eb';
        }

        document.body.appendChild(toast);

        // Animate in
        setTimeout(() => {
            toast.style.opacity = '1';
            toast.style.transform = 'translateX(0)';
        }, 100);

        // Auto remove after 3 seconds
        setTimeout(() => {
            toast.style.opacity = '0';
            toast.style.transform = 'translateX(100%)';
            setTimeout(() => {
                if (document.body.contains(toast)) {
                    document.body.removeChild(toast);
                }
            }, 300);
        }, 3000);
    }

    newFile() {
        if (this.data.length > 0) {
            if (confirm('현재 작업 중인 데이터가 있습니다. 새 파일을 시작하시겠습니까?')) {
                this.reset();
            }
        } else {
            this.reset();
        }
    }

    reset() {
        this.data = [];
        this.originalData = [];
        this.headers = [];
        this.filteredData = [];
        this.currentEditCell = null;
        this.fileName = '효진쌤_내학생';
        this.isSearchActive = false;
        
        // 페이지네이션 초기화
        this.currentPage = 1;
        this.pageSize = 30;
        this.totalPages = 1;
        this.displayedData = [];
        
        // 캐시 데이터 삭제
        this.clearCache();
        
        // Reset file input
        document.getElementById('fileInput').value = '';
        
        // Clear search
        document.getElementById('searchInput').value = '';
        
        this.showSection('upload');
    }

    // ==================== CACHE MANAGEMENT ==================== //

    saveToCache() {
        try {
            const cacheData = {
                data: this.data,
                originalData: this.originalData,
                headers: this.headers,
                fileName: this.fileName,
                timestamp: Date.now(),
                version: '1.0' // 버전 관리를 위한 필드
            };
            
            localStorage.setItem(this.cacheKey, JSON.stringify(cacheData));
            console.log('✅ 데이터가 브라우저 캐시에 저장되었습니다');
            
            // UI 업데이트
            this.updateCacheStatusUI();
            
        } catch (error) {
            console.warn('⚠️ 캐시 저장 실패:', error);
            // localStorage가 가득 찬 경우 등의 오류 처리
            if (error.name === 'QuotaExceededError') {
                this.showToast('저장 공간이 부족합니다. 브라우저 캐시를 정리해주세요.', 'warning');
            }
        }
    }

    loadFromCache() {
        try {
            const cachedData = localStorage.getItem(this.cacheKey);
            
            if (!cachedData) {
                console.log('💾 캐시된 데이터가 없습니다');
                return false;
            }

            const parsedData = JSON.parse(cachedData);
            
            // 캐시 만료 확인 (24시간)
            const now = Date.now();
            const cacheAge = now - parsedData.timestamp;
            
            if (cacheAge > this.cacheExpiry) {
                console.log('⏰ 캐시 데이터가 만료되었습니다. 삭제합니다.');
                this.clearCache();
                return false;
            }

            // 데이터 복원
            this.data = parsedData.data || [];
            this.originalData = parsedData.originalData || [];
            this.headers = parsedData.headers || [];
            this.fileName = parsedData.fileName || '효진쌤_내학생';
            this.filteredData = [...this.data];

            if (this.data.length > 0) {
                console.log(`✅ 캐시에서 ${this.data.length}개의 데이터를 복원했습니다`);
                this.renderTable();
                this.updateDataCount();
                
                // 사용자에게 복원 알림
                const cacheHours = Math.round(cacheAge / (1000 * 60 * 60));
                const cacheMinutes = Math.round((cacheAge % (1000 * 60 * 60)) / (1000 * 60));
                const timeAgo = cacheHours > 0 ? `${cacheHours}시간 전` : `${cacheMinutes}분 전`;
                this.showToast(`이전 작업 데이터를 복원했습니다 (${timeAgo})`, 'info');
                
                return true;
            }

        } catch (error) {
            console.error('❌ 캐시 로드 실패:', error);
            // 손상된 캐시 데이터 삭제
            this.clearCache();
        }

        return false;
    }

    clearCache() {
        try {
            localStorage.removeItem(this.cacheKey);
            console.log('🗑️ 캐시가 삭제되었습니다');
            
            // UI 업데이트
            this.updateCacheStatusUI();
        } catch (error) {
            console.error('❌ 캐시 삭제 실패:', error);
        }
    }

    getCacheInfo() {
        try {
            const cachedData = localStorage.getItem(this.cacheKey);
            
            if (!cachedData) {
                return { exists: false };
            }

            const parsedData = JSON.parse(cachedData);
            const now = Date.now();
            const cacheAge = now - parsedData.timestamp;
            const remainingTime = this.cacheExpiry - cacheAge;

            return {
                exists: true,
                dataCount: parsedData.data?.length || 0,
                fileName: parsedData.fileName || '알 수 없음',
                cacheAge: Math.round(cacheAge / (1000 * 60)), // 분 단위
                remainingTime: Math.round(remainingTime / (1000 * 60 * 60)), // 시간 단위
                isExpired: remainingTime <= 0
            };

        } catch (error) {
            console.error('❌ 캐시 정보 조회 실패:', error);
            return { exists: false, error: true };
        }
    }

    updateCacheStatusUI() {
        const cacheStatus = document.getElementById('cacheStatus');
        const cacheText = document.getElementById('cacheText');
        const cacheInfo = this.getCacheInfo();

        if (cacheInfo.exists && !cacheInfo.isExpired) {
            cacheStatus.classList.remove('hidden');
            
            if (cacheInfo.cacheAge < 60) {
                // 1시간 미만
                const minutes = Math.max(1, cacheInfo.cacheAge);
                cacheText.textContent = `${minutes}분 전 저장됨 (${cacheInfo.dataCount}개)`;
            } else {
                // 1시간 이상
                const hours = Math.round(cacheInfo.cacheAge / 60);
                cacheText.textContent = `${hours}시간 전 저장됨 (${cacheInfo.dataCount}개)`;
            }
        } else {
            cacheStatus.classList.add('hidden');
        }
    }

    handleCacheClear() {
        const cacheInfo = this.getCacheInfo();
        
        if (!cacheInfo.exists) {
            this.showToast('저장된 데이터가 없습니다', 'info');
            return;
        }

        if (confirm(`저장된 데이터 ${cacheInfo.dataCount}개를 삭제하시겠습니까?\n\n이 작업은 되돌릴 수 없습니다.`)) {
            this.clearCache();
            this.showToast('저장된 데이터가 삭제되었습니다', 'success');
        }
    }
}

// ==================== APPLICATION INITIALIZATION ==================== //

// Initialize application when DOM is loaded
document.addEventListener('DOMContentLoaded', () => {
    // Initialize the student data manager
    window.studentManager = new StudentDataManager();
    
    // Add some helpful console logs for debugging
    console.log('✅ 효진쌤 학생 관리 시스템이 초기화되었습니다');
    console.log('📖 사용 가능한 기능:');
    console.log('   - 엑셀 파일 업로드 (드래그 & 드롭 지원)');
    console.log('   - 데이터 편집 (셀 클릭)');
    console.log('   - 검색 및 정렬');
    console.log('   - 엑셀 파일 내보내기');
    console.log('   - 키보드 단축키: Ctrl+S (저장), Ctrl+F (검색), Ctrl+N (새파일)');
});

// ==================== ERROR HANDLING ==================== //

// Global error handler
window.addEventListener('error', (event) => {
    console.error('Global error:', event.error);
    
    if (window.studentManager) {
        window.studentManager.showToast('예상치 못한 오류가 발생했습니다', 'error');
    }
});

// Handle unhandled promise rejections
window.addEventListener('unhandledrejection', (event) => {
    console.error('Unhandled promise rejection:', event.reason);
    
    if (window.studentManager) {
        window.studentManager.showToast('처리 중 오류가 발생했습니다', 'error');
    }
});

// ==================== UTILITY FUNCTIONS ==================== //

// Korean text utilities
const KoreanUtils = {
    // Check if text contains Korean characters
    hasKorean: (text) => /[가-힣]/.test(text),
    
    // Extract initials from Korean text for search
    getKoreanInitials: (text) => {
        const CHOSUNG_LIST = ['ㄱ', 'ㄲ', 'ㄴ', 'ㄷ', 'ㄸ', 'ㄹ', 'ㅁ', 'ㅂ', 'ㅃ', 'ㅅ', 'ㅆ', 'ㅇ', 'ㅈ', 'ㅉ', 'ㅊ', 'ㅋ', 'ㅌ', 'ㅍ', 'ㅎ'];
        return text.replace(/[가-힣]/g, (char) => {
            const code = char.charCodeAt(0) - 44032;
            const chosungIndex = Math.floor(code / 588);
            return CHOSUNG_LIST[chosungIndex];
        });
    },
    
    // Format Korean names properly
    formatKoreanName: (name) => {
        return name.trim().replace(/\s+/g, ' ');
    }
};

// Export utilities to global scope for console access
window.KoreanUtils = KoreanUtils;

// ==================== INTERACTION ENHANCEMENTS ==================== //

// 버튼 인터랙션 개선을 위한 유틸리티 함수들
const InteractionUtils = {
    // 버튼에 로딩 스피너 추가
    addLoadingSpinner: (button, text = '처리중...') => {
        button.dataset.originalText = button.textContent;
        button.innerHTML = `<span class="loading-spinner"></span>${text}`;
        button.disabled = true;
        button.classList.add('loading');
    },

    // 버튼에서 로딩 스피너 제거
    removeLoadingSpinner: (button) => {
        if (button.dataset.originalText) {
            button.textContent = button.dataset.originalText;
            delete button.dataset.originalText;
        }
        button.disabled = false;
        button.classList.remove('loading');
    },

    // 버튼에 성공 상태 표시
    showButtonSuccess: (button, successText = '완료!', duration = 2000) => {
        const originalText = button.textContent;
        button.textContent = successText;
        button.classList.add('success-state');
        
        setTimeout(() => {
            button.textContent = originalText;
            button.classList.remove('success-state');
        }, duration);
    },

    // 버튼에 에러 상태 표시
    showButtonError: (button, errorText = '오류!', duration = 2000) => {
        const originalText = button.textContent;
        button.textContent = errorText;
        button.classList.add('error-state', 'vibrate-on-error');
        
        setTimeout(() => {
            button.textContent = originalText;
            button.classList.remove('error-state', 'vibrate-on-error');
        }, duration);
    },

    // 드래그 앤 드롭 애니메이션
    handleDragOver: (element) => {
        element.classList.add('drag-over');
    },

    handleDragLeave: (element) => {
        element.classList.remove('drag-over');
    },

    // 테이블 행에 호버 애니메이션 추가
    enhanceTableRows: () => {
        const rows = document.querySelectorAll('.student-row');
        rows.forEach(row => {
            row.addEventListener('mouseenter', () => {
                row.style.transform = 'translateX(4px)';
            });
            row.addEventListener('mouseleave', () => {
                row.style.transform = 'translateX(0)';
            });
        });
    },

    // 모달 진입 애니메이션
    animateModalEntry: (modal) => {
        modal.classList.add('fade-in');
        const content = modal.querySelector('.modal-content');
        if (content) {
            content.style.animation = 'modalEnter 0.4s cubic-bezier(0.34, 1.56, 0.64, 1)';
        }
    }
};

// StudentDataManager 클래스에 인터랙션 메서드 추가
if (typeof StudentDataManager !== 'undefined') {
    StudentDataManager.prototype.addButtonInteractions = function(buttons) {
        buttons.forEach(button => {
            if (!button) return;
            
            // 클릭 이벤트에 애니메이션 추가
            button.addEventListener('click', (e) => {
                // 리플 효과
                const ripple = document.createElement('span');
                const rect = button.getBoundingClientRect();
                const size = Math.max(rect.width, rect.height);
                const x = e.clientX - rect.left - size / 2;
                const y = e.clientY - rect.top - size / 2;
                
                ripple.style.width = ripple.style.height = size + 'px';
                ripple.style.left = x + 'px';
                ripple.style.top = y + 'px';
                ripple.classList.add('ripple');
                
                button.appendChild(ripple);
                
                setTimeout(() => {
                    ripple.remove();
                }, 600);
            });
        });
    };

    // 향상된 업로드 처리
    StudentDataManager.prototype.enhancedUpload = function(file) {
        const uploadButton = document.getElementById('uploadButton');
        InteractionUtils.addLoadingSpinner(uploadButton, '업로드 중...');
        
        return this.handleFile(file)
            .then(result => {
                InteractionUtils.removeLoadingSpinner(uploadButton);
                InteractionUtils.showButtonSuccess(uploadButton, '업로드 완료!');
                return result;
            })
            .catch(error => {
                InteractionUtils.removeLoadingSpinner(uploadButton);
                InteractionUtils.showButtonError(uploadButton, '업로드 실패');
                throw error;
            });
    };

    // 향상된 내보내기 처리
    StudentDataManager.prototype.enhancedExport = function() {
        const exportButton = document.getElementById('exportButton');
        InteractionUtils.addLoadingSpinner(exportButton, '내보내는 중...');
        
        try {
            this.exportToExcel();
            InteractionUtils.removeLoadingSpinner(exportButton);
            InteractionUtils.showButtonSuccess(exportButton, '다운로드 완료!');
        } catch (error) {
            InteractionUtils.removeLoadingSpinner(exportButton);
            InteractionUtils.showButtonError(exportButton, '내보내기 실패');
            throw error;
        }
    };
}

// 전역에서 사용할 수 있도록 export
window.InteractionUtils = InteractionUtils;