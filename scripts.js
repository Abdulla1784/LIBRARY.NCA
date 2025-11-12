// تحميل البيانات من localStorage عند بدء التشغيل
let books = JSON.parse(localStorage.getItem('books') || '[]');
let borrowings = JSON.parse(localStorage.getItem('borrowings') || '[]');
let reservations = JSON.parse(localStorage.getItem('reservations') || '[]');
let beneficiaries = JSON.parse(localStorage.getItem('beneficiaries') || '[]');
let employees = JSON.parse(localStorage.getItem('employees') || '[]');
let newsItems = JSON.parse(localStorage.getItem('newsItems') || '[]');
const userRole = localStorage.getItem('userRole') || 'user';
const libraryName = localStorage.getItem('defaultLibrary') || 'engineering';

// إظهار/إخفاء الأقسام
function showSection(sectionId) {
    try {
        const sections = document.querySelectorAll('.section');
        sections.forEach(section => section.classList.remove('active'));
        const targetSection = document.getElementById(sectionId);
        if (targetSection) {
            targetSection.classList.add('active');
            window.scrollTo({ top: 0, behavior: 'smooth' });
        } else {
            console.error(`Section with ID ${sectionId} not found`);
        }
    } catch (error) {
        console.error('Error in showSection:', error);
    }
}

// إعدادات الإشعارات
function setupNotifications() {
    const notificationArea = document.getElementById('notificationArea');
    const notificationBell = document.getElementById('notificationBell');
    const notificationDropdown = document.getElementById('notificationDropdown');
    const notificationCount = document.getElementById('notificationCount');
    const notificationList = document.getElementById('notificationList');
    const whatsNewList = document.getElementById('whatsNewList');

    if (!notificationArea || !notificationBell || !notificationDropdown || !notificationCount || !notificationList || !whatsNewList) {
        console.error('One or more notification elements are missing in the DOM');
        return;
    }

    if (userRole === 'admin' || userRole === 'employee') {
        notificationArea.style.display = 'block';
        notificationBell.addEventListener('click', () => notificationDropdown.classList.toggle('hidden'));
    } else {
        notificationArea.style.display = 'none';
    }

    function updateNotifications() {
        notificationList.innerHTML = '';
        newsItems.forEach(item => {
            const li = document.createElement('li');
            li.className = 'notification-item';
            li.textContent = item;
            notificationList.appendChild(li);
        });
        notificationCount.textContent = notificationList.children.length;
        if (notificationList.children.length > 0) {
            notificationBell.classList.add('bell-pulse');
        } else {
            notificationBell.classList.remove('bell-pulse');
        }
        whatsNewList.innerHTML = '';
        newsItems.forEach(item => {
            const li = document.createElement('li');
            li.textContent = item;
            whatsNewList.appendChild(li);
        });
    }
    updateNotifications();
    setInterval(updateNotifications, 60000); // تحديث كل دقيقة
}

// تسجيل الخروج
function logout() {
    try {
        localStorage.removeItem('userRole');
        window.location.href = 'login.html';
    } catch (error) {
        console.error('Error in logout:', error);
    }
}

// إدارة الفهرسة
function setupCataloging() {
    const catalogBookForm = document.getElementById('catalogBookForm');
    if (!catalogBookForm) {
        console.error('Catalog book form not found');
        return;
    }

    catalogBookForm.addEventListener('submit', function(e) {
        e.preventDefault();
        try {
            const book = {
                id: Date.now(),
                title: document.getElementById('catalogTitle').value,
                author: document.getElementById('catalogAuthor').value,
                code: document.getElementById('catalogCode').value,
                isbn: document.getElementById('catalogISBN').value || '-',
                edition: document.getElementById('catalogEdition').value,
                pubDate: document.getElementById('catalogPubDate').value,
                publisher: document.getElementById('catalogPublisher').value,
                copies: parseInt(document.getElementById('catalogCopies').value),
                library: document.getElementById('catalogLibrary').value,
                status: document.getElementById('catalogStatus').value
            };
            const editId = document.getElementById('catalogEditId').value;
            if (editId) {
                books = books.map(b => b.id == editId ? book : b);
            } else {
                books.push(book);
            }
            localStorage.setItem('books', JSON.stringify(books));
            catalogBookForm.reset();
            document.getElementById('catalogEditId').value = '';
            renderCatalogTable();
            alert('تم حفظ الكتاب بنجاح!');
        } catch (error) {
            console.error('Error in catalogBookForm submit:', error);
        }
    });
}

function editCatalog(id) {
    try {
        const book = books.find(b => b.id == id);
        if (!book) {
            console.error(`Book with ID ${id} not found`);
            return;
        }
        document.getElementById('catalogEditId').value = book.id;
        document.getElementById('catalogTitle').value = book.title;
        document.getElementById('catalogAuthor').value = book.author;
        document.getElementById('catalogCode').value = book.code;
        document.getElementById('catalogISBN').value = book.isbn !== '-' ? book.isbn : '';
        document.getElementById('catalogEdition').value = book.edition;
        document.getElementById('catalogPubDate').value = book.pubDate;
        document.getElementById('catalogPublisher').value = book.publisher;
        document.getElementById('catalogCopies').value = book.copies;
        document.getElementById('catalogLibrary').value = book.library;
        document.getElementById('catalogStatus').value = book.status;
        window.scrollTo({ top: 0, behavior: 'smooth' });
    } catch (error) {
        console.error('Error in editCatalog:', error);
    }
}

function deleteCatalog(id) {
    try {
        if (confirm('هل أنت متأكد من حذف هذا الكتاب؟')) {
            books = books.filter(b => b.id != id);
            localStorage.setItem('books', JSON.stringify(books));
            renderCatalogTable();
        }
    } catch (error) {
        console.error('Error in deleteCatalog:', error);
    }
}

function importCatalogExcel() {
    try {
        const file = document.getElementById('catalogExcelImport').files[0];
        const library = document.getElementById('catalogExcelLibrary').value;
        if (!file) {
            alert('يرجى اختيار ملف Excel للاستيراد!');
            return;
        }
        const reader = new FileReader();
        reader.onload = function(e) {
            try {
                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, { type: 'array' });
                const sheet = workbook.Sheets[workbook.SheetNames[0]];
                const jsonData = XLSX.utils.sheet_to_json(sheet);
                jsonData.forEach(row => {
                    books.push({
                        id: Date.now(),
                        title: row['عنوان الكتاب'] || '',
                        author: row['المؤلف'] || '',
                        code: row['كود الكتاب'] || '',
                        isbn: row['الترقيم الدولي'] || '-',
                        edition: row['الطبعة'] || '',
                        pubDate: row['تاريخ النشر'] || '',
                        publisher: row['دار النشر'] || '',
                        copies: parseInt(row['عدد النسخ']) || 1,
                        library: library,
                        status: row['الحالة'] || 'متاح'
                    });
                });
                localStorage.setItem('books', JSON.stringify(books));
                renderCatalogTable();
                alert('تم استيراد الكتب بنجاح!');
            } catch (error) {
                console.error('Error in importCatalogExcel onload:', error);
            }
        };
        reader.readAsArrayBuffer(file);
    } catch (error) {
        console.error('Error in importCatalogExcel:', error);
    }
}

function renderCatalogTable() {
    try {
        const tableBody = document.getElementById('catalogTableBody');
        if (!tableBody) {
            console.error('Catalog table body not found');
            return;
        }
        tableBody.innerHTML = '';
        books.forEach((book, index) => {
            const row = document.createElement('tr');
            row.innerHTML = `
                <td class="p-3">${index + 1}</td>
                <td class="p-3">${book.title}</td>
                <td class="p-3">${book.author}</td>
                <td class="p-3">${book.code}</td>
                <td class="p-3">${book.isbn}</td>
                <td class="p-3">${book.edition}</td>
                <td class="p-3">${book.pubDate}</td>
                <td class="p-3">${book.publisher}</td>
                <td class="p-3">${book.copies}</td>
                <td class="p-3">${book.library}</td>
                <td class="p-3">${book.status}</td>
                <td class="p-3">
                    <button onclick="editCatalog(${book.id})" class="bg-yellow-500 text-white px-2 py-1 rounded-lg mr-2">تعديل</button>
                    <button onclick="deleteCatalog(${book.id})" class="bg-red-500 text-white px-2 py-1 rounded-lg">حذف</button>
                </td>
            `;
            tableBody.appendChild(row);
        });
        updateDashboard();
    } catch (error) {
        console.error('Error in renderCatalogTable:', error);
    }
}

// إدارة البحث
function setupSearch() {
    const searchForm = document.getElementById('searchForm');
    if (!searchForm) {
        console.error('Search form not found');
        return;
    }

    searchForm.addEventListener('submit', function(e) {
        e.preventDefault();
        try {
            const filteredData = books.filter(book =>
                (!document.getElementById('searchTitle').value || book.title.includes(document.getElementById('searchTitle').value)) &&
                (!document.getElementById('searchAuthor').value || book.author.includes(document.getElementById('searchAuthor').value)) &&
                (!document.getElementById('searchCode').value || book.code.includes(document.getElementById('searchCode').value)) &&
                (!document.getElementById('searchISBN').value || book.isbn.includes(document.getElementById('searchISBN').value)) &&
                (!document.getElementById('searchEdition').value || book.edition.includes(document.getElementById('searchEdition').value)) &&
                (!document.getElementById('searchPubDate').value || book.pubDate === document.getElementById('searchPubDate').value) &&
                (!document.getElementById('searchPublisher').value || book.publisher.includes(document.getElementById('searchPublisher').value)) &&
                (!document.getElementById('searchLibrary').value || book.library === document.getElementById('searchLibrary').value)
            );
            const tableBody = document.getElementById('searchTableBody');
            if (!tableBody) {
                console.error('Search table body not found');
                return;
            }
            tableBody.innerHTML = '';
            filteredData.forEach((book, index) => {
                const row = document.createElement('tr');
                row.innerHTML = `
                    <td class="p-3">${index + 1}</td>
                    <td class="p-3">${book.title}</td>
                    <td class="p-3">${book.author}</td>
                    <td class="p-3">${book.code}</td>
                    <td class="p-3">${book.isbn}</td>
                    <td class="p-3">${book.edition}</td>
                    <td class="p-3">${book.pubDate}</td>
                    <td class="p-3">${book.publisher}</td>
                    <td class="p-3">${book.copies}</td>
                    <td class="p-3">${book.library}</td>
                    <td class="p-3">${book.status}</td>
                `;
                tableBody.appendChild(row);
            });
        } catch (error) {
            console.error('Error in searchForm submit:', error);
        }
    });
}

// إدارة الحجوزات
function setupReservations() {
    const reservationForm = document.getElementById('reservationForm');
    if (!reservationForm) {
        console.error('Reservation form not found');
        return;
    }

    reservationForm.addEventListener('submit', function(e) {
        e.preventDefault();
        try {
            const reservation = {
                id: Date.now(),
                book: document.getElementById('reservationBook').value,
                user: document.getElementById('reservationUser').value,
                date: document.getElementById('reservationDate').value,
                library: document.getElementById('reservationLibrary').value
            };
            const editId = document.getElementById('reservationEditId').value;
            if (editId) {
                reservations = reservations.map(r => r.id == editId ? reservation : r);
            } else {
                reservations.push(reservation);
                const book = books.find(b => b.title === reservation.book && b.library === reservation.library);
                if (book) {
                    book.status = 'محجوز';
                    localStorage.setItem('books', JSON.stringify(books));
                    renderCatalogTable();
                }
            }
            localStorage.setItem('reservations', JSON.stringify(reservations));
            reservationForm.reset();
            document.getElementById('reservationEditId').value = '';
            renderReservationsTable();
            alert('تم حفظ الحجز بنجاح!');
        } catch (error) {
            console.error('Error in reservationForm submit:', error);
        }
    });
}

function editReservation(id) {
    try {
        const reservation = reservations.find(r => r.id == id);
        if (!reservation) {
            console.error(`Reservation with ID ${id} not found`);
            return;
        }
        document.getElementById('reservationEditId').value = reservation.id;
        document.getElementById('reservationBook').value = reservation.book;
        document.getElementById('reservationUser').value = reservation.user;
        document.getElementById('reservationDate').value = reservation.date;
        document.getElementById('reservationLibrary').value = reservation.library;
        window.scrollTo({ top: 0, behavior: 'smooth' });
    } catch (error) {
        console.error('Error in editReservation:', error);
    }
}

function deleteReservation(id) {
    try {
        if (confirm('هل أنت متأكد من حذف هذه الحجز؟')) {
            const reservation = reservations.find(r => r.id == id);
            const book = books.find(b => b.title === reservation.book && b.library === reservation.library);
            if (book) {
                book.status = 'متاح';
                localStorage.setItem('books', JSON.stringify(books));
                renderCatalogTable();
            }
            reservations = reservations.filter(r => r.id != id);
            localStorage.setItem('reservations', JSON.stringify(reservations));
            renderReservationsTable();
        }
    } catch (error) {
        console.error('Error in deleteReservation:', error);
    }
}

function renderReservationsTable() {
    try {
        const tableBody = document.getElementById('reservationsTableBody');
        if (!tableBody) {
            console.error('Reservations table body not found');
            return;
        }
        tableBody.innerHTML = '';
        reservations.forEach((reservation, index) => {
            const row = document.createElement('tr');
            row.innerHTML = `
                <td class="p-3">${index + 1}</td>
                <td class="p-3">${reservation.book}</td>
                <td class="p-3">${reservation.user}</td>
                <td class="p-3">${reservation.date}</td>
                <td class="p-3">${reservation.library}</td>
                <td class="p-3">
                    <button onclick="editReservation(${reservation.id})" class="bg-yellow-500 text-white px-2 py-1 rounded-lg mr-2">تعديل</button>
                    <button onclick="deleteReservation(${reservation.id})" class="bg-red-500 text-white px-2 py-1 rounded-lg">حذف</button>
                </td>
            `;
            tableBody.appendChild(row);
        });
    } catch (error) {
        console.error('Error in renderReservationsTable:', error);
    }
}

// إدارة الاستعارة
function toggleStudentID() {
    try {
        const role = document.getElementById('borrowingRole').value;
        const studentIDDiv = document.getElementById('studentID');
        if (studentIDDiv) {
            studentIDDiv.classList.toggle('hidden', role !== 'student');
        }
    } catch (error) {
        console.error('Error in toggleStudentID:', error);
    }
}

function setupBorrowing() {
    const borrowingForm = document.getElementById('borrowingForm');
    if (!borrowingForm) {
        console.error('Borrowing form not found');
        return;
    }

    borrowingForm.addEventListener('submit', function(e) {
        e.preventDefault();
        try {
            const borrowing = {
                id: Date.now(),
                book: document.getElementById('borrowingBook').value,
                code: document.getElementById('borrowingCode').value,
                author: document.getElementById('borrowingAuthor').value,
                user: document.getElementById('borrowingUser').value,
                role: document.getElementById('borrowingRole').value,
                studentID: document.getElementById('studentIDInput').value || '-',
                borrowDate: document.getElementById('borrowingDate').value,
                returnDate: document.getElementById('returnDate').value,
                library: document.getElementById('borrowingLibrary').value
            };
            const editId = document.getElementById('borrowingEditId').value;
            if (editId) {
                borrowings = borrowings.map(b => b.id == editId ? borrowing : b);
            } else {
                borrowings.push(borrowing);
                const book = books.find(b => b.code === borrowing.code && b.library === borrowing.library);
                if (book) {
                    book.status = 'معار';
                    localStorage.setItem('books', JSON.stringify(books));
                    renderCatalogTable();
                }
            }
            localStorage.setItem('borrowings', JSON.stringify(borrowings));
            borrowingForm.reset();
            document.getElementById('borrowingEditId').value = '';
            document.getElementById('studentID').classList.add('hidden');
            renderBorrowingTable();
            alert('تم حفظ الاستعارة بنجاح!');
        } catch (error) {
            console.error('Error in borrowingForm submit:', error);
        }
    });
}

function editBorrowing(id) {
    try {
        const borrowing = borrowings.find(b => b.id == id);
        if (!borrowing) {
            console.error(`Borrowing with ID ${id} not found`);
            return;
        }
        document.getElementById('borrowingEditId').value = borrowing.id;
        document.getElementById('borrowingBook').value = borrowing.book;
        document.getElementById('borrowingCode').value = borrowing.code;
        document.getElementById('borrowingAuthor').value = borrowing.author;
        document.getElementById('borrowingUser').value = borrowing.user;
        document.getElementById('borrowingRole').value = borrowing.role;
        document.getElementById('studentIDInput').value = borrowing.studentID !== '-' ? borrowing.studentID : '';
        document.getElementById('borrowingDate').value = borrowing.borrowDate;
        document.getElementById('returnDate').value = borrowing.returnDate;
        document.getElementById('borrowingLibrary').value = borrowing.library;
        if (borrowing.role === 'student') document.getElementById('studentID').classList.remove('hidden');
        window.scrollTo({ top: 0, behavior: 'smooth' });
    } catch (error) {
        console.error('Error in editBorrowing:', error);
    }
}

function deleteBorrowing(id) {
    try {
        if (confirm('هل أنت متأكد من حذف هذه الاستعارة؟')) {
            const borrowing = borrowings.find(b => b.id == id);
            const book = books.find(b => b.code === borrowing.code && b.library === borrowing.library);
            if (book) {
                book.status = 'متاح';
                localStorage.setItem('books', JSON.stringify(books));
                renderCatalogTable();
            }
            borrowings = borrowings.filter(b => b.id != id);
            localStorage.setItem('borrowings', JSON.stringify(borrowings));
            renderBorrowingTable();
        }
    } catch (error) {
        console.error('Error in deleteBorrowing:', error);
    }
}

function renderBorrowingTable() {
    try {
        const tableBody = document.getElementById('borrowingTableBody');
        if (!tableBody) {
            console.error('Borrowing table body not found');
            return;
        }
        tableBody.innerHTML = '';
        borrowings.forEach((borrowing, index) => {
            const row = document.createElement('tr');
            row.innerHTML = `
                <td class="p-3">${index + 1}</td>
                <td class="p-3">${borrowing.book}</td>
                <td class="p-3">${borrowing.code}</td>
                <td class="p-3">${borrowing.author}</td>
                <td class="p-3">${borrowing.user}</td>
                <td class="p-3">${borrowing.role}</td>
                <td class="p-3">${borrowing.studentID}</td>
                <td class="p-3">${borrowing.borrowDate}</td>
                <td class="p-3">${borrowing.returnDate}</td>
                <td class="p-3">${borrowing.library}</td>
                <td class="p-3">
                    <button onclick="editBorrowing(${borrowing.id})" class="bg-yellow-500 text-white px-2 py-1 rounded-lg mr-2">تعديل</button>
                    <button onclick="deleteBorrowing(${borrowing.id})" class="bg-red-500 text-white px-2 py-1 rounded-lg">حذف</button>
                </td>
            `;
            tableBody.appendChild(row);
        });
        updateDashboard();
    } catch (error) {
        console.error('Error in renderBorrowingTable:', error);
    }
}

// إدارة المستفيدين
function toggleStudentCode() {
    try {
        const type = document.getElementById('beneficiaryType').value;
        const studentCodeDiv = document.getElementById('studentCode');
        if (studentCodeDiv) {
            studentCodeDiv.classList.toggle('hidden', type !== 'طالب');
        }
    } catch (error) {
        console.error('Error in toggleStudentCode:', error);
    }
}

function setupBeneficiaries() {
    const beneficiaryForm = document.getElementById('beneficiaryForm');
    if (!beneficiaryForm) {
        console.error('Beneficiary form not found');
        return;
    }

    beneficiaryForm.addEventListener('submit', function(e) {
        e.preventDefault();
        try {
            const beneficiary = {
                id: Date.now(),
                name: document.getElementById('beneficiaryName').value,
                beneficiaryID: document.getElementById('beneficiaryID').value,
                email: document.getElementById('beneficiaryEmail').value,
                library: document.getElementById('beneficiaryLibrary').value,
                visitPurpose: document.getElementById('visitPurpose').value,
                type: document.getElementById('beneficiaryType').value,
                studentCode: document.getElementById('studentCodeInput').value || '-',
                level: document.getElementById('beneficiaryLevel').value
            };
            const editId = document.getElementById('beneficiaryEditId').value;
            if (editId) {
                beneficiaries = beneficiaries.map(b => b.id == editId ? beneficiary : b);
            } else {
                beneficiaries.push(beneficiary);
            }
            localStorage.setItem('beneficiaries', JSON.stringify(beneficiaries));
            beneficiaryForm.reset();
            document.getElementById('beneficiaryEditId').value = '';
            document.getElementById('studentCode').classList.add('hidden');
            renderBeneficiariesTable();
            alert('تم حفظ المستفيد بنجاح!');
        } catch (error) {
            console.error('Error in beneficiaryForm submit:', error);
        }
    });
}

function editBeneficiary(id) {
    try {
        const beneficiary = beneficiaries.find(b => b.id == id);
        if (!beneficiary) {
            console.error(`Beneficiary with ID ${id} not found`);
            return;
        }
        document.getElementById('beneficiaryEditId').value = beneficiary.id;
        document.getElementById('beneficiaryName').value = beneficiary.name;
        document.getElementById('beneficiaryID').value = beneficiary.beneficiaryID;
        document.getElementById('beneficiaryEmail').value = beneficiary.email;
        document.getElementById('beneficiaryLibrary').value = beneficiary.library;
        document.getElementById('visitPurpose').value = beneficiary.visitPurpose;
        document.getElementById('beneficiaryType').value = beneficiary.type;
        document.getElementById('studentCodeInput').value = beneficiary.studentCode !== '-' ? beneficiary.studentCode : '';
        document.getElementById('beneficiaryLevel').value = beneficiary.level;
        if (beneficiary.type === 'طالب') document.getElementById('studentCode').classList.remove('hidden');
        window.scrollTo({ top: 0, behavior: 'smooth' });
    } catch (error) {
        console.error('Error in editBeneficiary:', error);
    }
}

function deleteBeneficiary(id) {
    try {
        if (confirm('هل أنت متأكد من حذف هذا المستفيد؟')) {
            beneficiaries = beneficiaries.filter(b => b.id != id);
            localStorage.setItem('beneficiaries', JSON.stringify(beneficiaries));
            renderBeneficiariesTable();
        }
    } catch (error) {
        console.error('Error in deleteBeneficiary:', error);
    }
}

function renderBeneficiariesTable() {
    try {
        const tableBody = document.getElementById('beneficiariesTableBody');
        if (!tableBody) {
            console.error('Beneficiaries table body not found');
            return;
        }
        tableBody.innerHTML = '';
        beneficiaries.forEach((beneficiary, index) => {
            const row = document.createElement('tr');
            row.innerHTML = `
                <td class="p-3">${index + 1}</td>
                <td class="p-3">${beneficiary.name}</td>
                <td class="p-3">${beneficiary.beneficiaryID}</td>
                <td class="p-3">${beneficiary.email}</td>
                <td class="p-3">${beneficiary.library}</td>
                <td class="p-3">${beneficiary.visitPurpose}</td>
                <td class="p-3">${beneficiary.type}</td>
                <td class="p-3">${beneficiary.studentCode}</td>
                <td class="p-3">${beneficiary.level}</td>
                <td class="p-3">
                    <button onclick="editBeneficiary(${beneficiary.id})" class="bg-yellow-500 text-white px-2 py-1 rounded-lg mr-2">تعديل</button>
                    <button onclick="deleteBeneficiary(${beneficiary.id})" class="bg-red-500 text-white px-2 py-1 rounded-lg">حذف</button>
                </td>
            `;
            tableBody.appendChild(row);
        });
        updateDashboard();
    } catch (error) {
        console.error('Error in renderBeneficiariesTable:', error);
    }
}

// إدارة التقارير
function generateReport() {
    try {
        const reportType = document.getElementById('reportType').value;
        const reportLibrary = document.getElementById('reportLibrary').value;
        const startDate = document.getElementById('reportStartDate').value;
        const endDate = document.getElementById('reportEndDate').value;
        const reportTable = document.getElementById('reportTable');

        if (!reportTable) {
            console.error('Report table not found');
            return;
        }

        let data = [];
        let headers = [];
        let title = '';

        if (reportType === 'books') {
            title = 'تقرير الكتب';
            headers = ['رقم', 'عنوان الكتاب', 'المؤلف', 'كود الكتاب', 'الترقيم الدولي', 'الطبعة', 'تاريخ النشر', 'دار النشر', 'عدد النسخ', 'المعهد', 'الحالة'];
            data = books.filter(book => (!reportLibrary || book.library === reportLibrary));
        } else if (reportType === 'borrowing') {
            title = 'تقرير الاستعارة';
            headers = ['رقم', 'عنوان الكتاب', 'كود الكتاب', 'المؤلف', 'المستفيد', 'الوظيفة', 'رقم الطالب', 'تاريخ الاستعارة', 'تاريخ الإرجاع', 'المعهد'];
            data = borrowings.filter(borrowing => (!reportLibrary || borrowing.library === reportLibrary) &&
                (!startDate || borrowing.borrowDate >= startDate) &&
                (!endDate || borrowing.borrowDate <= endDate));
        } else if (reportType === 'reservations') {
            title = 'تقرير الحجوزات';
            headers = ['رقم', 'عنوان الكتاب', 'المستفيد', 'تاريخ الحجز', 'المعهد'];
            data = reservations.filter(reservation => (!reportLibrary || reservation.library === reportLibrary) &&
                (!startDate || reservation.date >= startDate) &&
                (!endDate || reservation.date <= endDate));
        } else if (reportType === 'beneficiaries') {
            title = 'تقرير المستفيدين';
            headers = ['رقم', 'اسم المستفيد', 'رقم المستفيد', 'البريد الإلكتروني', 'المعهد', 'الغرض من الزيارة', 'نوع المستفيد', 'كود الطالب', 'مستوى المستفيد'];
            data = beneficiaries.filter(beneficiary => (!reportLibrary || beneficiary.library === reportLibrary));
        }

        reportTable.classList.remove('hidden');
        reportTable.innerHTML = `
            <div class="report-container">
                <div class="report-header">
                    <img src="logo.png" alt="شعار المكتبة" onerror="this.src='https://via.placeholder.com/150';">
                    <h2 class="report-title">${title}</h2>
                    <div class="report-date">التاريخ: ${new Date().toLocaleDateString('ar-EG')}</div>
                </div>
                <div class="report-table">
                    <table>
                        <thead>
                            <tr>
                                ${headers.map(header => `<th>${header}</th>`).join('')}
                            </tr>
                        </thead>
                        <tbody>
                            ${data.map((item, index) => {
                                if (reportType === 'books') {
                                    return `
                                        <tr>
                                            <td>${index + 1}</td>
                                            <td>${item.title}</td>
                                            <td>${item.author}</td>
                                            <td>${item.code}</td>
                                            <td>${item.isbn}</td>
                                            <td>${item.edition}</td>
                                            <td>${item.pubDate}</td>
                                            <td>${item.publisher}</td>
                                            <td>${item.copies}</td>
                                            <td>${item.library}</td>
                                            <td>${item.status}</td>
                                        </tr>
                                    `;
                                } else if (reportType === 'borrowing') {
                                    return `
                                        <tr>
                                            <td>${index + 1}</td>
                                            <td>${item.book}</td>
                                            <td>${item.code}</td>
                                            <td>${item.author}</td>
                                            <td>${item.user}</td>
                                            <td>${item.role}</td>
                                            <td>${item.studentID}</td>
                                            <td>${item.borrowDate}</td>
                                            <td>${item.returnDate}</td>
                                            <td>${item.library}</td>
                                        </tr>
                                    `;
                                } else if (reportType === 'reservations') {
                                    return `
                                        <tr>
                                            <td>${index + 1}</td>
                                            <td>${item.book}</td>
                                            <td>${item.user}</td>
                                            <td>${item.date}</td>
                                            <td>${item.library}</td>
                                        </tr>
                                    `;
                                } else if (reportType === 'beneficiaries') {
                                    return `
                                        <tr>
                                            <td>${index + 1}</td>
                                            <td>${item.name}</td>
                                            <td>${item.beneficiaryID}</td>
                                            <td>${item.email}</td>
                                            <td>${item.library}</td>
                                            <td>${item.visitPurpose}</td>
                                            <td>${item.type}</td>
                                            <td>${item.studentCode}</td>
                                            <td>${item.level}</td>
                                        </tr>
                                    `;
                                }
                            }).join('')}
                        </tbody>
                    </table>
                </div>
                <div class="report-footer">
                    تم إنشاء هذا التقرير بواسطة نظام إدارة المكتبات - معاهد القاهرة الجديدة للعلوم والفنون
                </div>
            </div>
        `;
    } catch (error) {
        console.error('Error in generateReport:', error);
    }
}

function createReportWindow() {
    try {
        const reportTable = document.getElementById('reportTable');
        if (!reportTable) {
            console.error('Report table not found');
            return null;
        }

        const printWindow = window.open('', '_blank', 'width=800,height=600');
        if (!printWindow) {
            console.error('Failed to open print window');
            return null;
        }

        const reportContent = reportTable.querySelector('.report-container').outerHTML;
        printWindow.document.write(`
            <html>
            <head>
                <meta charset="UTF-8">
                <title>طباعة التقرير</title>
                <link href="https://fonts.googleapis.com/css2?family=Cairo:wght@400;700&display=swap" rel="stylesheet">
                <style>
                    body {
                        margin: 0;
                        padding: 0;
                        font-family: 'Cairo', sans-serif;
                        direction: rtl;
                    }
                    .report-container {
                        background: #fff;
                        padding: 20px;
                        margin: 20px auto;
                        max-width: 1000px;
                        font-family: 'Cairo', sans-serif;
                    }
                    .report-header {
                        display: flex;
                        align-items: center;
                        justify-content: space-between;
                        background: linear-gradient(135deg, #2c3e50, #3498db);
                        color: white;
                        padding: 15px;
                        border-bottom: 4px solid #1a252f;
                        position: relative;
                    }
                    .report-header img {
                        height: 60px;
                    }
                    .report-title {
                        font-size: 1.8em;
                        font-weight: bold;
                        text-align: center;
                        flex-grow: 1;
                    }
                    .report-date {
                        font-size: 0.9em;
                        text-align: left;
                    }
                    .report-table {
                        overflow: visible;
                    }
                    .report-table table {
                        width: 100%;
                        border-collapse: collapse;
                        margin-top: 15px;
                        font-size: 0.9em;
                        table-layout: fixed;
                    }
                    .report-table th, .report-table td {
                        border: 1px solid #d1d5db;
                        padding: 10px;
                        text-align: center;
                        word-wrap: break-word;
                    }
                    .report-table th {
                        background: linear-gradient(135deg, #4a5568, #2d3748);
                        color: white;
                        font-weight: bold;
                    }
                    .report-table td {
                        background: #f7fafc;
                        color: #2d3748;
                    }
                    .report-table tr:nth-child(even) td {
                        background: #e5e7eb;
                    }
                    .report-table tr:hover td {
                        background: #d1d5db;
                        transition: background 0.3s ease;
                    }
                    .report-footer {
                        text-align: center;
                        margin-top: 15px;
                        padding: 10px;
                        background: #f1f5f9;
                        font-size: 0.85em;
                        color: #4a5568;
                    }
                    @media print {
                        body {
                            background: #fff !important;
                            margin: 0;
                            padding: 0;
                            font-size: 12pt;
                        }
                        .report-container {
                            box-shadow: none;
                            padding: 0;
                            margin: 0;
                            max-width: 100%;
                            page-break-inside: auto;
                        }
                        .report-header {
                            background: linear-gradient(135deg, #2c3e50, #3498db) !important;
                            color: white !important;
                            border-bottom: 4px solid #1a252f !important;
                            padding: 15px !important;
                            position: running(header) !important;
                        }
                        .report-table table {
                            width: 100% !important;
                            border-collapse: collapse !important;
                            margin-top: 0 !important;
                            page-break-inside: auto !important;
                        }
                        .report-table thead {
                            display: table-header-group !important;
                        }
                        .report-table th {
                            background: linear-gradient(135deg, #4a5568, #2d3748) !important;
                            color: white !important;
                            font-weight: bold !important;
                            position: sticky !important;
                            top: 0 !important;
                            z-index: 1 !important;
                            page-break-after: avoid !important;
                        }
                        .report-table td {
                            background: #f7fafc !important;
                            color: #2d3748 !important;
                            page-break-inside: avoid !important;
                        }
                        .report-table tr {
                            page-break-inside: avoid !important;
                        }
                        .report-footer {
                            text-align: center !important;
                            margin-top: 15px !important;
                            padding: 10px !important;
                            background: #f1f5f9 !important;
                            font-size: 0.85em !important;
                            color: #4a5568 !important;
                            position: running(footer) !important;
                            page-break-after: avoid !important;
                        }
                        @page {
                            margin: 20mm;
                            @top-center {
                                content: element(header);
                            }
                            @bottom-center {
                                content: element(footer);
                            }
                        }
                    }
                    @media screen {
                        .report-table th {
                            position: sticky;
                            top: 0;
                            z-index: 1;
                        }
                    }
                </style>
            </head>
            <body>
                <div class="report-container">
                    ${reportContent}
                </div>
            </body>
            </html>
        `);
        printWindow.document.close();
        return printWindow;
    } catch (error) {
        console.error('Error in createReportWindow:', error);
        return null;
    }
}

function printReport() {
    try {
        const printWindow = createReportWindow();
        if (!printWindow) {
            alert('فشل في إنشاء نافذة الطباعة. يرجى التحقق من إعدادات المتصفح.');
            return;
        }
        printWindow.onload = function() {
            printWindow.focus();
            printWindow.print();
            printWindow.close();
        };
    } catch (error) {
        console.error('Error in printReport:', error);
    }
}

function exportReport() {
    try {
        const reportType = document.getElementById('reportType').value;
        const reportLibrary = document.getElementById('reportLibrary').value;
        const startDate = document.getElementById('reportStartDate').value;
        const endDate = document.getElementById('reportEndDate').value;

        let data = [];
        let sheetName = '';
        let fileName = '';

        if (reportType === 'books') {
            sheetName = 'تقرير الكتب';
            fileName = 'Books_Report.xlsx';
            data = books.filter(book => (!reportLibrary || book.library === reportLibrary))
                .map((book, index) => ({
                    'رقم': index + 1,
                    'عنوان الكتاب': book.title,
                    'المؤلف': book.author,
                    'كود الكتاب': book.code,
                    'الترقيم الدولي': book.isbn,
                    'الطبعة': book.edition,
                    'تاريخ النشر': book.pubDate,
                    'دار النشر': book.publisher,
                    'عدد النسخ': book.copies,
                    'المعهد': book.library,
                    'الحالة': book.status
                }));
        } else if (reportType === 'borrowing') {
            sheetName = 'تقرير الاستعارة';
            fileName = 'Borrowing_Report.xlsx';
            data = borrowings.filter(borrowing => (!reportLibrary || borrowing.library === reportLibrary) &&
                (!startDate || borrowing.borrowDate >= startDate) &&
                (!endDate || borrowing.borrowDate <= endDate))
                .map((borrowing, index) => ({
                    'رقم': index + 1,
                    'عنوان الكتاب': borrowing.book,
                    'كود الكتاب': borrowing.code,
                    'المؤلف': borrowing.author,
                    'المستفيد': borrowing.user,
                    'الوظيفة': borrowing.role,
                    'رقم الطالب': borrowing.studentID,
                    'تاريخ الاستعارة': borrowing.borrowDate,
                    'تاريخ الإرجاع': borrowing.returnDate,
                    'المعهد': borrowing.library
                }));
        } else if (reportType === 'reservations') {
            sheetName = 'تقرير الحجوزات';
            fileName = 'Reservations_Report.xlsx';
            data = reservations.filter(reservation => (!reportLibrary || reservation.library === reportLibrary) &&
                (!startDate || reservation.date >= startDate) &&
                (!endDate || reservation.date <= endDate))
                .map((reservation, index) => ({
                    'رقم': index + 1,
                    'عنوان الكتاب': reservation.book,
                    'المستفيد': reservation.user,
                    'تاريخ الحجز': reservation.date,
                    'المعهد': reservation.library
                }));
        } else if (reportType === 'beneficiaries') {
            sheetName = 'تقرير المستفيدين';
            fileName = 'Beneficiaries_Report.xlsx';
            data = beneficiaries.filter(beneficiary => (!reportLibrary || beneficiary.library === reportLibrary))
                .map((beneficiary, index) => ({
                    'رقم': index + 1,
                    'اسم المستفيد': beneficiary.name,
                    'رقم المستفيد': beneficiary.beneficiaryID,
                    'البريد الإلكتروني': beneficiary.email,
                    'المعهد': beneficiary.library,
                    'الغرض من الزيارة': beneficiary.visitPurpose,
                    'نوع المستفيد': beneficiary.type,
                    'كود الطالب': beneficiary.studentCode,
                    'مستوى المستفيد': beneficiary.level
                }));
        }

        const ws = XLSX.utils.json_to_sheet(data);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, sheetName);
        XLSX.writeFile(wb, fileName);
    } catch (error) {
        console.error('Error in exportReport:', error);
    }
}

function exportReportJSON() {
    try {
        const reportType = document.getElementById('reportType').value;
        const reportLibrary = document.getElementById('reportLibrary').value;
        const startDate = document.getElementById('reportStartDate').value;
        const endDate = document.getElementById('reportEndDate').value;

        let data = [];
        let fileName = '';

        if (reportType === 'books') {
            fileName = 'Books_Report.json';
            data = books.filter(book => (!reportLibrary || book.library === reportLibrary));
        } else if (reportType === 'borrowing') {
            fileName = 'Borrowing_Report.json';
            data = borrowings.filter(borrowing => (!reportLibrary || borrowing.library === reportLibrary) &&
                (!startDate || borrowing.borrowDate >= startDate) &&
                (!endDate || borrowing.borrowDate <= endDate));
        } else if (reportType === 'reservations') {
            fileName = 'Reservations_Report.json';
            data = reservations.filter(reservation => (!reportLibrary || reservation.library === reportLibrary) &&
                (!startDate || reservation.date >= startDate) &&
                (!endDate || reservation.date <= endDate));
        } else if (reportType === 'beneficiaries') {
            fileName = 'Beneficiaries_Report.json';
            data = beneficiaries.filter(beneficiary => (!reportLibrary || beneficiary.library === reportLibrary));
        }

        const jsonData = JSON.stringify(data, null, 2);
        const blob = new Blob([jsonData], { type: 'application/json' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = fileName;
        a.click();
        URL.revokeObjectURL(url);
    } catch (error) {
        console.error('Error in exportReportJSON:', error);
    }
}

function exportToPDF() {
    try {
        const printWindow = createReportWindow();
        if (!printWindow) {
            alert('فشل في إنشاء نافذة التصدير. يرجى التحقق من إعدادات المتصفح.');
            return;
        }

        printWindow.onload = function() {
            const { jsPDF } = window.jspdf;
            const doc = new jsPDF({
                orientation: 'portrait',
                unit: 'mm',
                format: 'a4'
            });

            const reportContainer = printWindow.document.querySelector('.report-container');
            if (!reportContainer) {
                console.error('Report container not found in print window');
                printWindow.close();
                return;
            }

            html2canvas(reportContainer, { scale: 2 }).then(canvas => {
                const imgData = canvas.toDataURL('image/png');
                const imgWidth = 210;
                const pageHeight = 295;
                const imgHeight = (canvas.height * imgWidth) / canvas.width;
                let heightLeft = imgHeight;
                let position = 0;

                doc.addImage(imgData, 'PNG', 0, position, imgWidth, imgHeight);
                heightLeft -= pageHeight;

                while (heightLeft > 0) {
                    position = heightLeft - imgHeight;
                    doc.addPage();
                    doc.addImage(imgData, 'PNG', 0, position, imgWidth, imgHeight);
                    heightLeft -= pageHeight;
                }

                const reportType = document.getElementById('reportType').value;
                let fileName = '';
                if (reportType === 'books') fileName = 'Books_Report.pdf';
                else if (reportType === 'borrowing') fileName = 'Borrowing_Report.pdf';
                else if (reportType === 'reservations') fileName = 'Reservations_Report.pdf';
                else if (reportType === 'beneficiaries') fileName = 'Beneficiaries_Report.pdf';

                doc.save(fileName);
                printWindow.close();
            }).catch(error => {
                console.error('Error in html2canvas:', error);
                printWindow.close();
            });
        };
    } catch (error) {
        console.error('Error in exportToPDF:', error);
    }
}

// إدارة الإعدادات
function setupSettings() {
    const settingsForm = document.getElementById('settingsForm');
    const newsForm = document.getElementById('newsForm');
    const employeeForm = document.getElementById('employeeForm');
    const clearDataForm = document.getElementById('clearDataForm');

    if (!settingsForm || !newsForm || !employeeForm || !clearDataForm) {
        console.error('One or more settings forms not found');
        return;
    }

    settingsForm.addEventListener('submit', function(e) {
        e.preventDefault();
        try {
            const adminUsername = document.getElementById('adminUsername').value;
            const adminPassword = document.getElementById('adminPassword').value;
            const defaultLibrary = document.getElementById('defaultLibrary').value;
            localStorage.setItem('adminUsername', adminUsername);
            localStorage.setItem('adminPassword', adminPassword);
            localStorage.setItem('defaultLibrary', defaultLibrary);
            alert('تم حفظ إعدادات النظام بنجاح!');
        } catch (error) {
            console.error('Error in settingsForm submit:', error);
        }
    });

    document.getElementById('adminUsername').value = localStorage.getItem('adminUsername') || '';
    document.getElementById('adminPassword').value = localStorage.getItem('adminPassword') || '';
    document.getElementById('defaultLibrary').value = localStorage.getItem('defaultLibrary') || 'engineering';

    newsForm.addEventListener('submit', function(e) {
        e.preventDefault();
        try {
            const newsInput = document.getElementById('newsInput').value;
            if (newsInput) {
                newsItems.push(newsInput);
                localStorage.setItem('newsItems', JSON.stringify(newsItems));
                newsForm.reset();
                setupNotifications();
                alert('تم إضافة الخبر بنجاح!');
            }
        } catch (error) {
            console.error('Error in newsForm submit:', error);
        }
    });

    employeeForm.addEventListener('submit', function(e) {
        e.preventDefault();
        try {
            const permissions = Array.from(document.querySelectorAll('input[name="permissions"]:checked')).map(input => input.value);
            const employee = {
                id: Date.now(),
                name: document.getElementById('employeeName').value,
                employeeID: document.getElementById('employeeID').value,
                password: document.getElementById('employeePassword').value,
                permissions: permissions
            };
            const editId = document.getElementById('employeeEditId').value;
            if (editId) {
                employees = employees.map(e => e.id == editId ? employee : e);
            } else {
                employees.push(employee);
            }
            localStorage.setItem('employees', JSON.stringify(employees));
            employeeForm.reset();
            document.getElementById('employeeEditId').value = '';
            renderEmployeesTable();
            alert('تم حفظ الموظف بنجاح!');
        } catch (error) {
            console.error('Error in employeeForm submit:', error);
        }
    });

    clearDataForm.addEventListener('submit', function(e) {
        e.preventDefault();
        try {
            if (confirm('هل أنت متأكد من تفريغ بيانات هذا المعهد؟')) {
                const library = document.getElementById('clearLibrary').value;
                books = books.filter(b => b.library !== library);
                borrowings = borrowings.filter(b => b.library !== library);
                reservations = reservations.filter(r => r.library !== library);
                beneficiaries = beneficiaries.filter(b => b.library !== library);
                localStorage.setItem('books', JSON.stringify(books));
                localStorage.setItem('borrowings', JSON.stringify(borrowings));
                localStorage.setItem('reservations', JSON.stringify(reservations));
                localStorage.setItem('beneficiaries', JSON.stringify(beneficiaries));
                renderCatalogTable();
                renderBorrowingTable();
                renderReservationsTable();
                renderBeneficiariesTable();
                alert('تم تفريغ بيانات المعهد بنجاح!');
            }
        } catch (error) {
            console.error('Error in clearDataForm submit:', error);
        }
    });
}

function editEmployee(id) {
    try {
        const employee = employees.find(e => e.id == id);
        if (!employee) {
            console.error(`Employee with ID ${id} not found`);
            return;
        }
        document.getElementById('employeeEditId').value = employee.id;
        document.getElementById('employeeName').value = employee.name;
        document.getElementById('employeeID').value = employee.employeeID;
        document.getElementById('employeePassword').value = employee.password;
        document.querySelectorAll('input[name="permissions"]').forEach(input => {
            input.checked = employee.permissions.includes(input.value);
        });
        window.scrollTo({ top: 0, behavior: 'smooth' });
    } catch (error) {
        console.error('Error in editEmployee:', error);
    }
}

function deleteEmployee(id) {
    try {
        if (confirm('هل أنت متأكد من حذف هذا الموظف؟')) {
            employees = employees.filter(e => e.id != id);
            localStorage.setItem('employees', JSON.stringify(employees));
            renderEmployeesTable();
        }
    } catch (error) {
        console.error('Error in deleteEmployee:', error);
    }
}

function renderEmployeesTable() {
    try {
        const tableBody = document.getElementById('employeesTableBody');
        if (!tableBody) {
            console.error('Employees table body not found');
            return;
        }
        tableBody.innerHTML = '';
        employees.forEach((employee, index) => {
            const row = document.createElement('tr');
            row.innerHTML = `
                <td class="p-3">${index + 1}</td>
                <td class="p-3">${employee.name}</td>
                <td class="p-3">${employee.employeeID}</td>
                <td class="p-3">${employee.permissions.join(', ')}</td>
                <td class="p-3">
                    <button onclick="editEmployee(${employee.id})" class="bg-yellow-500 text-white px-2 py-1 rounded-lg mr-2">تعديل</button>
                    <button onclick="deleteEmployee(${employee.id})" class="bg-red-500 text-white px-2 py-1 rounded-lg">حذف</button>
                </td>
            `;
            tableBody.appendChild(row);
        });
    } catch (error) {
        console.error('Error in renderEmployeesTable:', error);
    }
}

function backupData() {
    try {
        const backup = {
            books: books,
            borrowings: borrowings,
            reservations: reservations,
            beneficiaries: beneficiaries,
            employees: employees,
            newsItems: newsItems
        };
        const blob = new Blob([JSON.stringify(backup)], { type: 'application/json' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = 'library_backup.json';
        a.click();
        URL.revokeObjectURL(url);
    } catch (error) {
        console.error('Error in backupData:', error);
    }
}

function restoreData() {
    try {
        const file = document.getElementById('restoreBackup').files[0];
        if (!file) {
            alert('يرجى اختيار ملف النسخ الاحتياطي!');
            return;
        }
        const reader = new FileReader();
        reader.onload = function(e) {
            try {
                const backup = JSON.parse(e.target.result);
                books = backup.books || [];
                borrowings = backup.borrowings || [];
                reservations = backup.reservations || [];
                beneficiaries = backup.beneficiaries || [];
                employees = backup.employees || [];
                newsItems = backup.newsItems || [];
                localStorage.setItem('books', JSON.stringify(books));
                localStorage.setItem('borrowings', JSON.stringify(borrowings));
                localStorage.setItem('reservations', JSON.stringify(reservations));
                localStorage.setItem('beneficiaries', JSON.stringify(beneficiaries));
                localStorage.setItem('employees', JSON.stringify(employees));
                localStorage.setItem('newsItems', JSON.stringify(newsItems));
                renderCatalogTable();
                renderBorrowingTable();
                renderReservationsTable();
                renderBeneficiariesTable();
                renderEmployeesTable();
                setupNotifications();
                alert('تم استعادة البيانات بنجاح!');
            } catch (error) {
                console.error('Error in restoreData onload:', error);
            }
        };
        reader.readAsText(file);
    } catch (error) {
        console.error('Error in restoreData:', error);
    }
}

// تحديث لوحة التحكم
function updateDashboard() {
    try {
        const totalBooks = document.getElementById('totalBooks');
        const totalBeneficiaries = document.getElementById('totalBeneficiaries');
        const totalBorrowings = document.getElementById('totalBorrowings');
        const totalOverdues = document.getElementById('totalOverdues');

        if (!totalBooks || !totalBeneficiaries || !totalBorrowings || !totalOverdues) {
            console.error('One or more dashboard elements not found');
            return;
        }

        totalBooks.textContent = books.length;
        totalBeneficiaries.textContent = beneficiaries.length;
        totalBorrowings.textContent = borrowings.length;
        const today = new Date().toISOString().split('T')[0];
        const overdueBorrowings = borrowings.filter(b => b.returnDate < today).length;
        totalOverdues.textContent = overdueBorrowings;
    } catch (error) {
        console.error('Error in updateDashboard:', error);
    }
}

// تهيئة النظام عند التحميل
document.addEventListener('DOMContentLoaded', function() {
    try {
        // إعادة توجيه إذا لم يكن هناك userRole صالح
        if (userRole === 'user') {
            window.location.href = 'login.html';
            return;
        }

        // تقييد الوصول بناءً على دور المستخدم وتهيئة الوظائف المناسبة فقط
        if (userRole === 'beneficiary') {
            // إخفاء الأقسام المخصصة للمديرين والموظفين
            document.querySelectorAll('.admin-employee-only').forEach(item => {
                item.style.display = 'none';
            });
            document.querySelectorAll('.admin-only').forEach(item => {
                item.style.display = 'none';
            });
            // إظهار قسم البحث افتراضيًا
            showSection('search');
            // تهيئة الوظائف المتعلقة بالبحث والحجوزات فقط
            setupSearch();
            setupReservations();
            renderReservationsTable();
        } else if (userRole === 'employee') {
            // إخفاء الأقسام المخصصة للمديرين فقط
            document.querySelectorAll('.admin-only').forEach(item => {
                item.style.display = 'none';
            });
            // إظهار لوحة التحكم افتراضيًا
            showSection('dashboard');
            // تهيئة جميع الوظائف باستثناء الإعدادات
            setupNotifications();
            setupCataloging();
            setupSearch();
            setupReservations();
            setupBorrowing();
            setupBeneficiaries();
            renderCatalogTable();
            renderReservationsTable();
            renderBorrowingTable();
            renderBeneficiariesTable();
            updateDashboard();
        } else if (userRole === 'admin') {
            // إظهار جميع الأقسام
            showSection('dashboard');
            // تهيئة جميع الوظائف
            setupNotifications();
            setupCataloging();
            setupSearch();
            setupReservations();
            setupBorrowing();
            setupBeneficiaries();
            setupSettings();
            renderCatalogTable();
            renderReservationsTable();
            renderBorrowingTable();
            renderBeneficiariesTable();
            renderEmployeesTable();
            updateDashboard();
        }
    } catch (error) {
        console.error('Error in DOMContentLoaded:', error);
    }
});