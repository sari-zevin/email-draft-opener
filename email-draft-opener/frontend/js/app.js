// ========================================
// הגדרות גלובליות
// ========================================

const CONFIG = {
    serverUrl: 'http://localhost:5000',
    endpoints: {
        health: '/health',
        createDrafts: '/create-drafts'
    },
    statusCheckInterval: 5000 // בדיקת סטטוס כל 5 שניות
};

// ========================================
// אלמנטים מה-DOM
// ========================================

const elements = {
    form: document.getElementById('emailForm'),
    submitBtn: document.getElementById('submitBtn'),
    messageBox: document.getElementById('messageBox'),
    serverStatus: document.getElementById('serverStatus'),
    fileInput: document.getElementById('attachment'),
    fileName: document.getElementById('fileName'),
    subject: document.getElementById('subject'),
    recipients: document.getElementById('recipients'),
    body: document.getElementById('body')
};

// ========================================
// בדיקת חיבור לשרת המקומי
// ========================================

async function checkServerStatus() {
    try {
        const response = await fetch(`${CONFIG.serverUrl}${CONFIG.endpoints.health}`, {
            method: 'GET',
            headers: {
                'Content-Type': 'application/json'
            }
        });

        if (response.ok) {
            updateServerStatus(true);
            return true;
        } else {
            updateServerStatus(false);
            return false;
        }
    } catch (error) {
        updateServerStatus(false);
        return false;
    }
}

function updateServerStatus(isConnected) {
    if (isConnected) {
        elements.serverStatus.className = 'status-badge connected';
        elements.serverStatus.innerHTML = `
            <span class="status-dot"></span>
            <span class="status-text">השרת המקומי מחובר ✓</span>
        `;
        elements.submitBtn.disabled = false;
    } else {
        elements.serverStatus.className = 'status-badge disconnected';
        elements.serverStatus.innerHTML = `
            <span class="status-dot"></span>
            <span class="status-text">השרת המקומי אינו מחובר ✗</span>
        `;
        elements.submitBtn.disabled = true;
    }
}

// בדיקה ראשונית ובדיקה מתמשכת
checkServerStatus();
setInterval(checkServerStatus, CONFIG.statusCheckInterval);

// ========================================
// טיפול בהעלאת קובץ
// ========================================

elements.fileInput.addEventListener('change', function(e) {
    const file = e.target.files[0];
    if (file) {
        elements.fileName.textContent = `📄 ${file.name}`;
        elements.fileName.style.display = 'inline-block';
    } else {
        elements.fileName.textContent = '';
        elements.fileName.style.display = 'none';
    }
});

// ========================================
// ולידציה של השדות
// ========================================

function validateForm() {
    const errors = [];

    // בדיקת נושא
    if (!elements.subject.value.trim()) {
        errors.push('יש למלא נושא למייל');
    }

    // בדיקת נמענים
    const recipients = parseRecipients(elements.recipients.value);
    if (recipients.length === 0) {
        errors.push('יש להזין לפחות כתובת מייל אחת');
    } else {
        // בדיקת תקינות כתובות המייל
        const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
        const invalidEmails = recipients.filter(email => !emailRegex.test(email));
        if (invalidEmails.length > 0) {
            errors.push(`כתובות מייל לא תקינות: ${invalidEmails.join(', ')}`);
        }
    }

    // בדיקת גוף ההודעה
    if (!elements.body.value.trim()) {
        errors.push('יש למלא את גוף ההודעה');
    }

    // בדיקת קובץ
    if (!elements.fileInput.files.length) {
        errors.push('יש לצרף קובץ קורות חיים');
    } else {
        const file = elements.fileInput.files[0];
        const allowedExtensions = ['.pdf', '.doc', '.docx'];
        const fileExtension = '.' + file.name.split('.').pop().toLowerCase();
        
        if (!allowedExtensions.includes(fileExtension)) {
            errors.push('פורמט הקובץ אינו נתמך. אנא העלי PDF, DOC או DOCX');
        }

        // בדיקת גודל קובץ (מקסימום 10MB)
        const maxSize = 10 * 1024 * 1024; // 10MB
        if (file.size > maxSize) {
            errors.push('הקובץ גדול מדי. גודל מקסימלי: 10MB');
        }
    }

    return errors;
}

// ========================================
// פיצול כתובות מייל
// ========================================

function parseRecipients(recipientsText) {
    return recipientsText
        .split('\n')
        .map(email => email.trim())
        .filter(email => email.length > 0);
}

// ========================================
// הצגת הודעות למשתמש
// ========================================

function showMessage(message, type = 'info') {
    elements.messageBox.textContent = message;
    elements.messageBox.className = `message-box ${type}`;
    elements.messageBox.classList.remove('hidden');

    // הסתרה אוטומטית אחרי 5 שניות להודעות הצלחה
    if (type === 'success') {
        setTimeout(() => {
            elements.messageBox.classList.add('hidden');
        }, 5000);
    }
}

function hideMessage() {
    elements.messageBox.classList.add('hidden');
}

// ========================================
// מצב טעינה של הכפתור
// ========================================

function setButtonLoading(isLoading) {
    if (isLoading) {
        elements.submitBtn.disabled = true;
        elements.submitBtn.classList.add('loading');
        elements.submitBtn.querySelector('.btn-icon').textContent = '⏳';
        elements.submitBtn.querySelector('.btn-text').textContent = 'יוצר טיוטות...';
    } else {
        elements.submitBtn.disabled = false;
        elements.submitBtn.classList.remove('loading');
        elements.submitBtn.querySelector('.btn-icon').textContent = '🚀';
        elements.submitBtn.querySelector('.btn-text').textContent = 'צור טיוטות ב-Outlook';
    }
}

// ========================================
// שליחת הטופס
// ========================================

elements.form.addEventListener('submit', async function(e) {
    e.preventDefault();
    hideMessage();

    // ולידציה
    const errors = validateForm();
    if (errors.length > 0) {
        showMessage(errors.join(' • '), 'error');
        return;
    }

    // בדיקה אחרונה שהשרת מחובר
    const isServerConnected = await checkServerStatus();
    if (!isServerConnected) {
        showMessage('השרת המקומי אינו זמין. אנא ודאי שהתוכנה המקומית פועלת.', 'error');
        return;
    }

    // הכנת הנתונים
    setButtonLoading(true);

    try {
        const formData = new FormData();
        formData.append('subject', elements.subject.value.trim());
        formData.append('recipients', elements.recipients.value.trim());
        formData.append('body', elements.body.value.trim());
        formData.append('attachment', elements.fileInput.files[0]);

        // שליחה לשרת
        const response = await fetch(`${CONFIG.serverUrl}${CONFIG.endpoints.createDrafts}`, {
            method: 'POST',
            body: formData
        });

        const result = await response.json();

        if (response.ok) {
            const recipientCount = parseRecipients(elements.recipients.value).length;
            showMessage(
                `✅ הצלחה! נוצרו ${recipientCount} טיוטות ב-Outlook. בדקי את תיבת הדואר היוצא.`,
                'success'
            );
            
            // ניקוי הטופס
            elements.form.reset();
            elements.fileName.textContent = '';
            elements.fileName.style.display = 'none';
        } else {
            showMessage(`❌ שגיאה: ${result.error || 'קרתה שגיאה בלתי צפויה'}`, 'error');
        }
    } catch (error) {
        console.error('Error:', error);
        showMessage('❌ שגיאה בתקשורת עם השרת המקומי. אנא נסי שוב.', 'error');
    } finally {
        setButtonLoading(false);
    }
});

// ========================================
// הוספת אנימציות ואינטראקציות
// ========================================

// אנימציה לשדות הטופס בעת פוקוס
document.querySelectorAll('input, textarea').forEach(input => {
    input.addEventListener('focus', function() {
        this.parentElement.style.transform = 'scale(1.01)';
        this.parentElement.style.transition = 'transform 0.2s ease';
    });

    input.addEventListener('blur', function() {
        this.parentElement.style.transform = 'scale(1)';
    });
});

// ========================================
// הודעת ברוכים הבאים
// ========================================

window.addEventListener('load', function() {
    setTimeout(() => {
        showMessage('👋 ברוכה הבאה! מלאי את הטופס ליצירת טיוטות מייל אוטומטיות.', 'info');
    }, 500);
});

// ========================================
// לוג למטרת דיבוג (ניתן להסרה בגרסת ייצור)
// ========================================

console.log('📧 מערכת יצירת טיוטות מייל - נטענה בהצלחה!');
console.log('🔗 כתובת שרת:', CONFIG.serverUrl);