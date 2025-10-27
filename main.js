import jsPDF from 'jspdf';
import html2canvas from 'html2canvas';
import * as XLSX from 'xlsx';

// 기본 체크리스트 항목
const DEFAULT_CHECKLIST = {
    '수도/배수': [
        '수압',
        '변기 물내려감',
        '싱크대, 화장실 배수',
        '온수',
        '수도 고장 여부',
    ],
    '채광': [
        '창문 수',
        '방향 및 창문 상태',
        '창문 크기',
    ],
    '화장실': [
        '창문 존재 여부',
        '배수구 냄새',
        '샤워 공간',
        '곰팡이 여부',
    ],
    '기본옵션': [
        '에어컨',
        '냉장고',
        '세탁기',
        '수납공간',
        '기타 가구',
    ],
    '디테일': [
        '벽지 곰팡이',
        '콘센트 개수',
        '방음',
    ],
    '기타사항': [
        '관리비 포함 항목',
        '집/주인 거주 여부',
        '분리수거 시스템',
        '조방/분리 여부',
    ],
};

// LocalStorage 관리
class Storage {
    static STORAGE_KEY = 'bangcheck_rooms';

    static getRooms() {
        const data = localStorage.getItem(this.STORAGE_KEY);
        return data ? JSON.parse(data) : [];
    }

    static saveRooms(rooms) {
        localStorage.setItem(this.STORAGE_KEY, JSON.stringify(rooms));
    }

    static addRoom(room) {
        const rooms = this.getRooms();
        rooms.push(room);
        this.saveRooms(rooms);
        return room;
    }

    static updateRoom(roomId, updatedRoom) {
        const rooms = this.getRooms();
        const index = rooms.findIndex(r => r.id === roomId);
        if (index !== -1) {
            rooms[index] = { ...rooms[index], ...updatedRoom };
            this.saveRooms(rooms);
            return rooms[index];
        }
        return null;
    }

    static deleteRoom(roomId) {
        const rooms = this.getRooms();
        const filteredRooms = rooms.filter(r => r.id !== roomId);
        this.saveRooms(filteredRooms);
    }

    static getRoom(roomId) {
        const rooms = this.getRooms();
        return rooms.find(r => r.id === roomId);
    }
}

// 앱 상태 관리
class App {
    constructor() {
        this.currentRoomId = null;
        this.init();
    }

    init() {
        this.bindEvents();
        this.renderRoomList();
    }

    bindEvents() {
        // 방 추가 버튼
        document.getElementById('addRoomBtn').addEventListener('click', () => {
            this.createNewRoom();
        });

        // 목록으로 돌아가기
        document.getElementById('backToListBtn').addEventListener('click', () => {
            this.showRoomList();
        });

        // 방 저장
        document.getElementById('saveRoomBtn').addEventListener('click', () => {
            this.saveCurrentRoom();
        });

        // 방 삭제
        document.getElementById('deleteRoomBtn').addEventListener('click', () => {
            if (confirm('정말 이 방을 삭제하시겠습니까?')) {
                this.deleteCurrentRoom();
            }
        });

        // 사진 추가
        document.getElementById('addPhotoBtn').addEventListener('click', () => {
            document.getElementById('photoInput').click();
        });

        document.getElementById('photoInput').addEventListener('change', (e) => {
            this.handlePhotoUpload(e);
        });

        // PDF 내보내기
        document.getElementById('exportPdfBtn')?.addEventListener('click', () => {
            this.exportToPdf();
        });

        // Excel 내보내기
        document.getElementById('exportExcelBtn')?.addEventListener('click', () => {
            this.exportToExcel();
        });

        // 현재 방 PDF 내보내기
        document.getElementById('exportCurrentPdfBtn')?.addEventListener('click', () => {
            this.exportCurrentRoomToPdf();
        });
    }

    createNewRoom() {
        const newRoom = {
            id: Date.now().toString(),
            name: '',
            deposit: 0,
            monthlyRent: 0,
            maintenanceFee: 0,
            realEstate: '',
            memo: '',
            photos: [],
            checklist: this.initializeChecklist(),
            createdAt: new Date().toISOString(),
        };

        Storage.addRoom(newRoom);
        this.showRoomDetail(newRoom.id);
    }

    initializeChecklist() {
        const checklist = {};
        for (const [category, items] of Object.entries(DEFAULT_CHECKLIST)) {
            checklist[category] = items.map(item => ({
                text: item,
                checked: false,
                isCustom: false,
            }));
        }
        return checklist;
    }

    renderRoomList() {
        const rooms = Storage.getRooms();
        const roomList = document.getElementById('roomList');

        if (rooms.length === 0) {
            roomList.innerHTML = `
                <div class="empty-state">
                    <p>아직 등록된 방이 없습니다</p>
                    <p>새로운 방을 추가해보세요!</p>
                </div>
            `;
            return;
        }

        // 테이블 헤더 + 데이터
        const header = `
            <div class="room-table-header">
                <div>방 이름</div>
                <div>보증금 / 월세</div>
                <div>체크리스트</div>
            </div>
        `;

        const rows = rooms.map(room => {
            const totalChecked = Object.values(room.checklist).flat().filter(item => item.checked).length;
            const totalItems = Object.values(room.checklist).flat().length;
            const progress = Math.round((totalChecked / totalItems) * 100);

            return `
                <div class="room-card" data-room-id="${room.id}">
                    <div class="room-name">${room.name || '이름 없는 방'}</div>
                    <div class="price-info">
                        ${room.deposit}만원 / ${room.monthlyRent}만원
                    </div>
                    <div class="check-status">
                        ${totalChecked}/${totalItems} (${progress}%)
                    </div>
                </div>
            `;
        }).join('');

        roomList.innerHTML = header + rows;

        // 방 카드 클릭 이벤트
        roomList.querySelectorAll('.room-card').forEach(card => {
            card.addEventListener('click', () => {
                const roomId = card.dataset.roomId;
                this.showRoomDetail(roomId);
            });
        });
    }

    showRoomList() {
        document.querySelector('.room-list-section').classList.remove('hidden');
        document.getElementById('roomDetailSection').classList.add('hidden');
        this.currentRoomId = null;
        this.renderRoomList();
    }

    showRoomDetail(roomId) {
        this.currentRoomId = roomId;
        const room = Storage.getRoom(roomId);

        if (!room) {
            alert('방 정보를 찾을 수 없습니다.');
            this.showRoomList();
            return;
        }

        // 섹션 전환
        document.querySelector('.room-list-section').classList.add('hidden');
        document.getElementById('roomDetailSection').classList.remove('hidden');

        // 폼 데이터 채우기
        document.getElementById('roomName').value = room.name || '';
        document.getElementById('deposit').value = room.deposit || 0;
        document.getElementById('monthlyRent').value = room.monthlyRent || 0;
        document.getElementById('maintenanceFee').value = room.maintenanceFee || 0;
        document.getElementById('realEstate').value = room.realEstate || '';
        document.getElementById('memo').value = room.memo || '';

        // 사진 갤러리 렌더링
        this.renderPhotoGallery(room.photos);

        // 체크리스트 마이그레이션 (기존 데이터에 isCustom 플래그 추가)
        let needsUpdate = false;
        for (const [category, items] of Object.entries(room.checklist)) {
            for (const item of items) {
                if (item.isCustom === undefined) {
                    item.isCustom = false;
                    needsUpdate = true;
                }
            }
        }
        if (needsUpdate) {
            Storage.updateRoom(this.currentRoomId, room);
        }

        // 체크리스트 렌더링
        this.renderChecklist(room.checklist);
    }

    renderPhotoGallery(photos) {
        const gallery = document.getElementById('photoGallery');

        if (!photos || photos.length === 0) {
            gallery.innerHTML = '<p style="color: #999; margin-top: 10px;">등록된 사진이 없습니다</p>';
            return;
        }

        gallery.innerHTML = photos.map((photo, index) => `
            <div class="photo-item">
                <img src="${photo}" alt="방 사진 ${index + 1}">
                <button class="delete-photo" data-index="${index}">×</button>
            </div>
        `).join('');

        // 사진 삭제 이벤트
        gallery.querySelectorAll('.delete-photo').forEach(btn => {
            btn.addEventListener('click', (e) => {
                e.stopPropagation();
                const index = parseInt(btn.dataset.index);
                this.deletePhoto(index);
            });
        });
    }

    renderChecklist(checklist) {
        const container = document.getElementById('checklistContainer');

        container.innerHTML = Object.entries(checklist).map(([category, items]) => `
            <div class="checklist-category">
                <div class="category-header">
                    <h4>${category}</h4>
                    <button class="btn-add-item" data-category="${category}">+ 항목 추가</button>
                </div>
                ${items.map((item, index) => `
                    <div class="checklist-item">
                        <input
                            type="checkbox"
                            id="check-${category}-${index}"
                            data-category="${category}"
                            data-index="${index}"
                            ${item.checked ? 'checked' : ''}
                        >
                        <label for="check-${category}-${index}">${item.text}</label>
                        ${item.isCustom ? `
                            <button class="btn-delete-item" data-category="${category}" data-index="${index}">×</button>
                        ` : ''}
                    </div>
                `).join('')}
            </div>
        `).join('');

        // 체크박스 이벤트
        container.querySelectorAll('input[type="checkbox"]').forEach(checkbox => {
            checkbox.addEventListener('change', (e) => {
                const category = e.target.dataset.category;
                const index = parseInt(e.target.dataset.index);
                this.updateChecklistItem(category, index, e.target.checked);
            });
        });

        // 항목 추가 버튼 이벤트
        container.querySelectorAll('.btn-add-item').forEach(btn => {
            btn.addEventListener('click', (e) => {
                const category = e.target.dataset.category;
                this.addChecklistItem(category);
            });
        });

        // 항목 삭제 버튼 이벤트
        container.querySelectorAll('.btn-delete-item').forEach(btn => {
            btn.addEventListener('click', (e) => {
                const category = e.target.dataset.category;
                const index = parseInt(e.target.dataset.index);
                this.deleteChecklistItem(category, index);
            });
        });
    }

    updateChecklistItem(category, index, checked) {
        const room = Storage.getRoom(this.currentRoomId);
        if (room && room.checklist[category]) {
            room.checklist[category][index].checked = checked;
            Storage.updateRoom(this.currentRoomId, room);
        }
    }

    addChecklistItem(category) {
        const itemText = prompt('추가할 항목을 입력하세요:');

        if (!itemText || itemText.trim() === '') {
            return;
        }

        const room = Storage.getRoom(this.currentRoomId);
        if (!room || !room.checklist[category]) return;

        // 새 항목 추가
        room.checklist[category].push({
            text: itemText.trim(),
            checked: false,
            isCustom: true,
        });

        Storage.updateRoom(this.currentRoomId, room);
        this.renderChecklist(room.checklist);
    }

    deleteChecklistItem(category, index) {
        if (!confirm('이 항목을 삭제하시겠습니까?')) {
            return;
        }

        const room = Storage.getRoom(this.currentRoomId);
        if (!room || !room.checklist[category]) return;

        // 항목 삭제
        room.checklist[category].splice(index, 1);

        Storage.updateRoom(this.currentRoomId, room);
        this.renderChecklist(room.checklist);
    }

    async handlePhotoUpload(event) {
        const files = Array.from(event.target.files);
        const room = Storage.getRoom(this.currentRoomId);

        if (!room) return;

        for (const file of files) {
            if (file.type.startsWith('image/')) {
                const reader = new FileReader();

                reader.onload = (e) => {
                    room.photos.push(e.target.result);
                    Storage.updateRoom(this.currentRoomId, room);
                    this.renderPhotoGallery(room.photos);
                };

                reader.readAsDataURL(file);
            }
        }

        // 입력 초기화
        event.target.value = '';
    }

    deletePhoto(index) {
        const room = Storage.getRoom(this.currentRoomId);
        if (!room) return;

        room.photos.splice(index, 1);
        Storage.updateRoom(this.currentRoomId, room);
        this.renderPhotoGallery(room.photos);
    }

    saveCurrentRoom() {
        const room = Storage.getRoom(this.currentRoomId);
        if (!room) return;

        // 폼 데이터 수집
        const updatedData = {
            name: document.getElementById('roomName').value,
            deposit: parseInt(document.getElementById('deposit').value) || 0,
            monthlyRent: parseInt(document.getElementById('monthlyRent').value) || 0,
            maintenanceFee: parseInt(document.getElementById('maintenanceFee').value) || 0,
            realEstate: document.getElementById('realEstate').value,
            memo: document.getElementById('memo').value,
        };

        Storage.updateRoom(this.currentRoomId, updatedData);

        // 저장 완료 피드백
        const btn = document.getElementById('saveRoomBtn');
        const originalText = btn.textContent;
        btn.textContent = '✓ 저장 완료!';
        btn.style.background = '#00d25b';

        setTimeout(() => {
            btn.textContent = originalText;
            btn.style.background = '';
        }, 2000);
    }

    deleteCurrentRoom() {
        Storage.deleteRoom(this.currentRoomId);
        this.showRoomList();
    }

    // 현재 방 PDF 내보내기
    async exportCurrentRoomToPdf() {
        const room = Storage.getRoom(this.currentRoomId);
        if (!room) {
            alert('방 정보를 찾을 수 없습니다.');
            return;
        }

        await this.generatePdfForRoom(room);
    }

    // 모든 방 PDF 내보내기 (한 페이지에 한 집씩)
    async exportToPdf() {
        const rooms = Storage.getRooms();

        if (rooms.length === 0) {
            alert('내보낼 방이 없습니다.');
            return;
        }

        const pdf = new jsPDF('p', 'mm', 'a4');

        for (let i = 0; i < rooms.length; i++) {
            const room = rooms[i];

            if (i > 0) {
                pdf.addPage();
            }

            await this.addRoomToPdf(pdf, room, i + 1, rooms.length);
        }

        pdf.save('방체크_전체.pdf');
    }

    // 한 방의 PDF 생성
    async generatePdfForRoom(room) {
        const pdf = new jsPDF('p', 'mm', 'a4');
        await this.addRoomToPdf(pdf, room, 1, 1);
        pdf.save(`방체크_${room.name || '이름없는방'}.pdf`);
    }

    // PDF에 방 정보 추가
    async addRoomToPdf(pdf, room, pageNum, totalPages) {
        let yPos = 20;

        // 제목
        pdf.setFontSize(20);
        pdf.setFont(undefined, 'bold');
        pdf.text('🏠 방체크 - 자취방 체크리스트', 105, yPos, { align: 'center' });

        yPos += 10;
        pdf.setFontSize(10);
        pdf.setFont(undefined, 'normal');
        pdf.text(`${pageNum} / ${totalPages}`, 105, yPos, { align: 'center' });

        yPos += 15;

        // 기본 정보
        pdf.setFontSize(14);
        pdf.setFont(undefined, 'bold');
        pdf.text('기본 정보', 20, yPos);
        yPos += 8;

        pdf.setFontSize(11);
        pdf.setFont(undefined, 'normal');
        pdf.text(`방 이름: ${room.name || '이름 없는 방'}`, 25, yPos);
        yPos += 7;
        pdf.text(`보증금: ${room.deposit}만원 / 월세: ${room.monthlyRent}만원 / 관리비: ${room.maintenanceFee}만원`, 25, yPos);
        yPos += 7;
        if (room.realEstate) {
            pdf.text(`부동산: ${room.realEstate}`, 25, yPos);
            yPos += 7;
        }

        // 메모
        if (room.memo) {
            yPos += 3;
            pdf.setFont(undefined, 'bold');
            pdf.text('메모:', 25, yPos);
            yPos += 6;
            pdf.setFont(undefined, 'normal');

            const memoLines = pdf.splitTextToSize(room.memo, 160);
            memoLines.forEach(line => {
                pdf.text(line, 25, yPos);
                yPos += 5;
            });
        }

        yPos += 5;

        // 체크리스트
        pdf.setFontSize(14);
        pdf.setFont(undefined, 'bold');
        pdf.text('체크리스트', 20, yPos);
        yPos += 8;

        pdf.setFontSize(10);

        for (const [category, items] of Object.entries(room.checklist)) {
            // 페이지 넘김 체크
            if (yPos > 260) {
                pdf.addPage();
                yPos = 20;
            }

            pdf.setFont(undefined, 'bold');
            pdf.text(`[${category}]`, 25, yPos);
            yPos += 6;

            pdf.setFont(undefined, 'normal');
            for (const item of items) {
                if (yPos > 270) {
                    pdf.addPage();
                    yPos = 20;
                }

                const checkbox = item.checked ? '☑' : '☐';
                pdf.text(`${checkbox} ${item.text}`, 30, yPos);
                yPos += 5;
            }

            yPos += 3;
        }

        // 사진 (있는 경우)
        if (room.photos && room.photos.length > 0) {
            pdf.addPage();
            yPos = 20;

            pdf.setFontSize(14);
            pdf.setFont(undefined, 'bold');
            pdf.text('방 사진', 20, yPos);
            yPos += 10;

            let photoCount = 0;
            let xPos = 20;

            for (const photoData of room.photos.slice(0, 6)) { // 최대 6장
                try {
                    const imgWidth = 80;
                    const imgHeight = 60;

                    if (photoCount > 0 && photoCount % 2 === 0) {
                        yPos += imgHeight + 10;
                        xPos = 20;
                    }

                    if (yPos + imgHeight > 280) break;

                    pdf.addImage(photoData, 'JPEG', xPos, yPos, imgWidth, imgHeight);

                    xPos = xPos === 20 ? 110 : 20;
                    photoCount++;
                } catch (e) {
                    console.error('사진 추가 실패:', e);
                }
            }
        }
    }

    // Excel 내보내기
    async exportToExcel() {
        const rooms = Storage.getRooms();

        if (rooms.length === 0) {
            alert('내보낼 방이 없습니다.');
            return;
        }

        // Excel 데이터 구조 생성
        const data = [];

        // 헤더
        data.push([
            '방 이름',
            '보증금(만원)',
            '월세(만원)',
            '관리비(만원)',
            '부동산',
            '체크완료율',
            '체크항목',
            '메모'
        ]);

        // 각 방 데이터
        rooms.forEach(room => {
            const totalItems = Object.values(room.checklist).flat().length;
            const checkedItems = Object.values(room.checklist).flat().filter(item => item.checked).length;
            const checkRate = Math.round((checkedItems / totalItems) * 100);

            // 체크된 항목들만 추출
            const checkedList = [];
            for (const [category, items] of Object.entries(room.checklist)) {
                const checked = items.filter(item => item.checked);
                if (checked.length > 0) {
                    checkedList.push(`[${category}]`);
                    checked.forEach(item => {
                        checkedList.push(`✓ ${item.text}`);
                    });
                }
            }

            data.push([
                room.name || '이름 없는 방',
                room.deposit || 0,
                room.monthlyRent || 0,
                room.maintenanceFee || 0,
                room.realEstate || '',
                `${checkRate}% (${checkedItems}/${totalItems})`,
                checkedList.join('\n'),
                room.memo || ''
            ]);
        });

        // 워크북 생성
        const wb = XLSX.utils.book_new();
        const ws = XLSX.utils.aoa_to_sheet(data);

        // 열 너비 설정
        ws['!cols'] = [
            { wch: 20 },  // 방 이름
            { wch: 12 },  // 보증금
            { wch: 12 },  // 월세
            { wch: 12 },  // 관리비
            { wch: 20 },  // 부동산
            { wch: 15 },  // 체크완료율
            { wch: 50 },  // 체크항목
            { wch: 30 }   // 메모
        ];

        // 행 높이 설정 (체크항목이 긴 경우를 위해)
        ws['!rows'] = data.map((row, idx) => {
            if (idx === 0) return { hpt: 20 }; // 헤더
            return { hpt: Math.max(20, (row[6]?.split('\n').length || 1) * 15) };
        });

        XLSX.utils.book_append_sheet(wb, ws, '방 목록');

        // 파일 저장
        XLSX.writeFile(wb, '방체크_전체.xlsx');
    }
}

// 앱 시작
new App();
