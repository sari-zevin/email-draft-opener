# ========================================
# ייבוא ספריות
# ========================================

from flask import Flask, request, jsonify
from flask_cors import CORS
import win32com.client
import pythoncom  # <-- חשוב! זה היה חסר
import os
import tempfile
from datetime import datetime

# ========================================
# יצירת אפליקציית Flask
# ========================================

app = Flask(__name__)
CORS(app)

# ========================================
# תיקייה זמנית לשמירת קבצים
# ========================================

TEMP_DIR = os.path.join(os.path.dirname(__file__), 'temp_files')
os.makedirs(TEMP_DIR, exist_ok=True)

# ========================================
# פונקציה ליצירת טיוטת מייל ב-Outlook
# ========================================

def create_outlook_draft(subject, recipient, body, attachment_path):
    """
    יוצר טיוטת מייל אחת ב-Outlook
    """
    outlook = None
    mail = None
    
    try:
        # אתחול COM
        pythoncom.CoInitialize()
        
        # המתנה קצרה
        import time
        time.sleep(0.5)
        
        # התחברות ל-Outlook
        try:
            outlook = win32com.client.GetActiveObject('Outlook.Application')
            print("🔗 התחבר ל-Outlook קיים")
        except:
            outlook = win32com.client.Dispatch('Outlook.Application')
            print("🆕 יצר Outlook חדש")
        
        # יצירת מייל חדש
        mail = outlook.CreateItem(0)
        
        # מילוי פרטי המייל
        mail.Subject = subject
        mail.To = recipient
        mail.Body = body
        
        # הוספת קובץ מצורף
        if attachment_path and os.path.exists(attachment_path):
            full_path = os.path.abspath(attachment_path)
            print(f"📎 מצרף קובץ: {full_path}")
            mail.Attachments.Add(full_path)
        
        # שמירה כטיוטה
        mail.Save()
        
        print(f"✅ טיוטה נוצרה בהצלחה עבור: {recipient}")
        print(f"📧 הטיוטה נמצאת בתיקיית Drafts ב-Outlook")
        
        # שחרור האובייקטים
        mail = None
        outlook = None
        
        # ניקוי COM
        pythoncom.CoUninitialize()
        
        return True
        
    except Exception as e:
        print(f"❌ שגיאה ביצירת טיוטה עבור {recipient}: {str(e)}")
        import traceback
        print(traceback.format_exc())
        
        # ניקוי
        if mail is not None:
            mail = None
        if outlook is not None:
            outlook = None
            
        try:
            pythoncom.CoUninitialize()
        except:
            pass
        return False




    """
    יוצר טיוטת מייל אחת ב-Outlook
    """
    outlook = None
    mail = None
    
    try:
        # אתחול COM
        pythoncom.CoInitialize()
        
        # המתנה קצרה - תן ל-Outlook להיות מוכן
        import time
        time.sleep(1)
        
        # התחברות ל-Outlook
        try:
            # ניסיון להתחבר ל-Outlook קיים
            outlook = win32com.client.GetActiveObject('Outlook.Application')
            print("🔗 התחבר ל-Outlook קיים")
        except:
            # אם אין, ניצור חדש
            outlook = win32com.client.Dispatch('Outlook.Application')
            print("🆕 יצר Outlook חדש")
        
        # יצירת מייל חדש
        mail = outlook.CreateItem(0)  # 0 = MailItem
        
        # מילוי פרטי המייל
        mail.Subject = subject
        mail.To = recipient
        mail.Body = body
        
        # הוספת קובץ מצורף
        if attachment_path and os.path.exists(attachment_path):
            full_path = os.path.abspath(attachment_path)
            print(f"📎 מצרף קובץ: {full_path}")
            mail.Attachments.Add(full_path)
        
        # שמירה כטיוטה
        mail.Save()
        mail.Display()


        print(f"✅ טיוטה נוצרה בהצלחה עבור: {recipient}")
        
        # שחרור האובייקטים
        mail = None
        outlook = None
        
        # ניקוי COM
        pythoncom.CoUninitialize()
        
        return True
        
    except Exception as e:
        print(f"❌ שגיאה ביצירת טיוטה עבור {recipient}: {str(e)}")
        import traceback
        print(traceback.format_exc())
        
        # ניקוי
        if mail is not None:
            mail = None
        if outlook is not None:
            outlook = None
            
        try:
            pythoncom.CoUninitialize()
        except:
            pass
        return False

# def create_outlook_draft(subject, recipient, body, attachment_path):
    """
    יוצר טיוטת מייל אחת ב-Outlook
    
    Args:
        subject (str): נושא המייל
        recipient (str): כתובת הנמען
        body (str): גוף ההודעה
        attachment_path (str): נתיב מלא לקובץ המצורף
    
    Returns:
        bool: True אם הצליח, False אם נכשל
    """
    import subprocess
    
    try:
        # יצירת פקודה לפתיחת Outlook עם טיוטה
        # נשתמש בגישה של שורת פקודה
        outlook_path = r"C:\Program Files\Microsoft Office\root\Office16\OUTLOOK.EXE"
        
        # אם הנתיב לא קיים, ננסה נתיב אחר
        if not os.path.exists(outlook_path):
            outlook_path = r"C:\Program Files (x86)\Microsoft Office\root\Office16\OUTLOOK.EXE"
        
        if not os.path.exists(outlook_path):
            outlook_path = "outlook"  # ננסה דרך PATH
        
        # בניית הפקודה
        # Outlook מקבל פרמטרים דרך שורת פקודה
        cmd = f'"{outlook_path}" /c ipm.note /m "{recipient}" /a "{os.path.abspath(attachment_path)}"'
        
        # הרצת הפקודה
        subprocess.Popen(cmd, shell=True)
        
        print(f"✅ פתיחת Outlook עם טיוטה עבור: {recipient}")
        
        # המשתמש יצטרך למלא את הנושא והגוף ידנית
        # זה לא אידיאלי אבל זה עובד
        
        return True
        
    except Exception as e:
        print(f"❌ שגיאה ביצירת טיוטה עבור {recipient}: {str(e)}")
        import traceback
        print(traceback.format_exc())
        return False
# ========================================
# נקודת קצה: בדיקת תקינות השרת
# ========================================

@app.route('/health', methods=['GET'])
def health_check():
    """
    בדיקה פשוטה שהשרת פעיל
    """
    return jsonify({
        'status': 'ok',
        'message': 'השרת המקומי פעיל ומוכן לעבודה',
        'timestamp': datetime.now().isoformat()
    }), 200

# ========================================
# נקודת קצה: יצירת טיוטות מייל
# ========================================

@app.route('/create-drafts', methods=['POST'])
def create_drafts():
    """
    מקבל נתונים מהטופס ויוצר טיוטות ב-Outlook
    """
    try:
        # קבלת הנתונים מהטופס
        subject = request.form.get('subject', '').strip()
        recipients_text = request.form.get('recipients', '').strip()
        body = request.form.get('body', '').strip()
        attachment = request.files.get('attachment')
        
        # ולידציה - בדיקה שכל השדות קיימים
        if not subject:
            return jsonify({'error': 'חסר נושא למייל'}), 400
        
        if not recipients_text:
            return jsonify({'error': 'חסרות כתובות נמענים'}), 400
        
        if not body:
            return jsonify({'error': 'חסר גוף ההודעה'}), 400
        
        if not attachment:
            return jsonify({'error': 'חסר קובץ מצורף'}), 400
        
        # פיצול כתובות הנמענים לרשימה
        recipients = [email.strip() for email in recipients_text.split('\n') if email.strip()]
        
        if len(recipients) == 0:
            return jsonify({'error': 'לא נמצאו כתובות מייל תקינות'}), 400
        
        # שמירת הקובץ זמנית
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        filename = f"{timestamp}_{attachment.filename}"
        attachment_path = os.path.join(TEMP_DIR, filename)
        attachment.save(attachment_path)
        
        print(f"📁 קובץ נשמר: {attachment_path}")
        
        # יצירת טיוטה לכל נמען
        success_count = 0
        failed_count = 0
        
        for recipient in recipients:
            if create_outlook_draft(subject, recipient, body, attachment_path):
                success_count += 1
            else:
                failed_count += 1
        
        # מחיקת הקובץ הזמני אחרי שיצרנו את כל הטיוטות
        try:
            os.remove(attachment_path)
            print(f"🗑️ קובץ זמני נמחק: {attachment_path}")
        except:
            pass
        
        # תגובה למשתמש
        if success_count == len(recipients):
            return jsonify({
                'success': True,
                'message': f'נוצרו {success_count} טיוטות בהצלחה!',
                'drafts_created': success_count
            }), 200
        elif success_count > 0:
            return jsonify({
                'success': True,
                'message': f'נוצרו {success_count} טיוטות, {failed_count} נכשלו',
                'drafts_created': success_count,
                'drafts_failed': failed_count
            }), 200
        else:
            return jsonify({
                'error': f'כל הטיוטות נכשלו ({failed_count})'
            }), 500
            
    except Exception as e:
        print(f"❌ שגיאה כללית: {str(e)}")
        return jsonify({
            'error': f'שגיאה בשרת: {str(e)}'
        }), 500

# ========================================
# הרצת השרת
# ========================================

if __name__ == '__main__':
    print("=" * 50)
    print("🚀 השרת המקומי מתחיל לעבוד...")
    print("📍 כתובת: http://localhost:5000")
    print("💡 לעצירה: לחצי Ctrl+C")
    print("=" * 50)
    
    app.run(host='localhost', port=5000, debug=True)