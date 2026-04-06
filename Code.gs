// ===== CONFIGURATION =====
const CONFIG = {
  SHEET_ID: 'YOUR_SHEET_ID', // Add your sheet ID here
  MAIN_SHEET: 'Registrations',
  SALES_TEAM_EMAIL: 'YOUR_MAIL',
  MARKETING_TEAM_EMAIL: 'YOUR_ALTERNATE_MAIL',
  INTERNAL_PASSWORD: 'PUT_YOUR_PASSWORD'
};

// ===== WEB APP ENTRY POINT =====
function doGet() {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('ORG_NAME | Admin Portal')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setFaviconUrl('YOUR_FAVICON_URL_LINK');

}

// ===== INCLUDE FUNCTION =====
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ===== GET REGISTRATION FORM =====
function getRegistrationForm() {
  return include('registration');
}

// ===== SUBMIT FORM FUNCTION =====
function submitForm(formData) {
  try {
    if (!formData || typeof formData !== 'object') {
      throw new Error('Invalid form data received');
    }
    
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    let sheet = ss.getSheetByName(CONFIG.MAIN_SHEET);
    if (!sheet) {
      sheet = createMainSheet(ss);
    }
    
    const registrationId = generateRegistrationId(sheet);
    const timestamp = new Date();
    const rowData = prepareRowData(formData, registrationId, timestamp);
    sheet.appendRow(rowData);
    sendEmails(formData, registrationId);
    
    return {
      success: true,
      registrationId: registrationId,
      message: 'Registration submitted successfully!'
    };
    
  } catch (error) {
    console.error('Error in submitForm:', error);
    return {
      success: false,
      message: 'Error: ' + error.toString()
    };
  }
}

// ===== CREATE MAIN SHEET =====
function createMainSheet(ss) {
  const sheet = ss.insertSheet(CONFIG.MAIN_SHEET);
  
  const headers = [
    'Registration_ID', 'Timestamp',
    'Full_Name', 'Email', 'Mobile', 'Alternate_Mobile', 'Relation',
    'City', 'Other_City', 'Area_Locality', 'Full_Address',
    'Current_Status', 'Other_Status', 'Stream_Background', 'Other_Stream',
    'Institution_Name', 'Company_Name', 'Work_Experience_Years', 'Work_Experience_Months',
    'Previous_Department', 'Current_CTC',
    'Total_Course_Fee', 'Discount_Type', 'Discount_Value', 'Final_Fee',
    'Initial_Payment', 'EMI_Required', 'EMI_Months', 'EMI_Per_Month', 'Balance_Fee',
    'Career_Goal',
    'Program_Interested', 'Custom_Program', 'Mode_Preferred', 'Preferred_Schedule', 'Preferred_Time_Slot',
    'Source',
    'Assigned_Counsellor', 'Internal_Notes'
  ];
  
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  const headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setBackground('#c4161c').setFontColor('white').setFontWeight('bold').setWrap(true);
  sheet.setColumnWidth(1, 120);
  sheet.setColumnWidth(2, 150);
  sheet.setColumnWidth(3, 150);
  sheet.setColumnWidth(4, 200);
  sheet.setColumnWidth(5, 120);
  sheet.setFrozenRows(1);
  
  console.log('Created new sheet: ' + CONFIG.MAIN_SHEET);
  return sheet;
}

// ===== GENERATE REGISTRATION ID =====
function generateRegistrationId(sheet) {
  const currentYear = new Date().getFullYear();
  const prefix = 'LA-' + currentYear + '-';
  const lastRow = sheet.getLastRow();
  
  if (lastRow <= 1) return prefix + '00001';
  
  const idColumn = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  let maxSequence = 0;
  
  idColumn.forEach(row => {
    const id = row[0];
    if (id && id.startsWith(prefix)) {
      const sequence = parseInt(id.replace(prefix, ''));
      if (!isNaN(sequence) && sequence > maxSequence) maxSequence = sequence;
    }
  });
  
  const nextSequence = maxSequence + 1;
  return prefix + String(nextSequence).padStart(5, '0');
}

// ===== GENERATE ENROLLMENT ID (SEQUENTIAL) =====
function generateEnrollmentId(sheet) {
  const currentYear = new Date().getFullYear();
  const prefix = 'ENR-' + currentYear + '-';
  const lastRow = sheet.getLastRow();
  
  if (lastRow <= 1) return prefix + '00001';
  
  const idColumn = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  let maxSequence = 0;
  
  for (let i = 0; i < idColumn.length; i++) {
    const id = idColumn[i][0];
    if (id && typeof id === 'string' && id.startsWith(prefix)) {
      const sequence = parseInt(id.replace(prefix, ''));
      if (!isNaN(sequence) && sequence > maxSequence) {
        maxSequence = sequence;
      }
    }
  }
  
  const nextSequence = maxSequence + 1;
  const sequenceStr = String(nextSequence).padStart(5, '0');
  
  return prefix + sequenceStr;
}

// ===== CHECK IF ENROLLMENT EXISTS =====
function checkExistingEnrollment(registrationId) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName('Enrollments');
    if (!sheet || sheet.getLastRow() <= 1) return null;
    
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const regIdIndex = headers.indexOf('Registration_ID');
    if (regIdIndex === -1) return null;
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][regIdIndex] === registrationId) {
        const enrollment = {};
        headers.forEach((header, index) => {
          const value = data[i][index];
          enrollment[header] = value instanceof Date ? value.toISOString() : value;
        });
        return enrollment;
      }
    }
    return null;
  } catch (error) {
    console.error('Error checking enrollment:', error);
    return null;
  }
}

// ===== PREPARE ROW DATA =====
function prepareRowData(formData, registrationId, timestamp) {
  let programToStore = formData.program || '';
  if (formData.program === 'Custom' && formData.customProgram) programToStore = formData.customProgram;
  
  let cityToStore = formData.city || '';
  if (formData.city === 'Other' && formData.otherCity) cityToStore = formData.otherCity;
  
  let statusToStore = formData.status || '';
  if (formData.status === 'Other' && formData.otherStatus) statusToStore = formData.otherStatus;
  
  let institutionName = '', companyName = '', workExpYears = '', workExpMonths = '', previousDept = '', currentCTC = '';
  
  if (statusToStore === 'Working Professional') {
    companyName = formData.companyName || '';
    workExpYears = formData.workExpYears || '';
    workExpMonths = formData.workExpMonths || '';
    previousDept = formData.previousDept || '';
    currentCTC = formData.currentCTC || '';
  } else if (['10th', '12th', 'FY / SY / TY', 'Final Year', 'Graduate'].includes(statusToStore)) {
    institutionName = formData.institutionName || '';
  }
  
  const totalFee = parseFloat(formData.totalFee) || 0;
  const discountType = formData.discountType || 'Rs';
  const discountValue = parseFloat(formData.discountValue) || 0;
  const initialPayment = parseFloat(formData.initialPayment) || 0;
  
  let finalFee = totalFee;
  if (discountType === 'Rs') finalFee = totalFee - discountValue;
  else if (discountType === '%') finalFee = totalFee - (totalFee * discountValue / 100);
  finalFee = Math.max(0, finalFee);
  
  const balanceFee = Math.max(0, finalFee - initialPayment);
  const emiRequired = formData.emiRequired || 'No';
  
  let emiMonths = 0, emiPerMonth = 0;
  if (emiRequired === 'Yes' && balanceFee > 0) {
    if (programToStore.includes('Diploma')) emiMonths = 13;
    else if (programToStore.includes('PG')) emiMonths = 8;
    else if (programToStore.includes('Certification')) emiMonths = 2;
    if (emiMonths > 0) emiPerMonth = Math.ceil(balanceFee / emiMonths);
  }
  
  const careerGoal = formData.careerGoal || '';
  const sourceString = formData.source || '';
  
  return [
    registrationId, timestamp,
    formData.fullName || '', formData.email || '', formData.mobile || '', formData.altMobile || '', formData.relation || '',
    cityToStore, formData.otherCity || '', formData.area || '', formData.address || '',
    statusToStore, formData.otherStatus || '', formData.stream || '', formData.otherStream || '',
    institutionName, companyName, workExpYears, workExpMonths, previousDept, currentCTC,
    totalFee, discountType, discountValue, finalFee, initialPayment, emiRequired, emiMonths, emiPerMonth, balanceFee,
    careerGoal,
    programToStore, formData.customProgram || '', formData.mode || '', formData.schedule || '', formData.timeSlot || '',
    sourceString,
    formData.counsellor || '', formData.notes || ''
  ];
}

// ===== SUBMIT OR UPDATE ENROLLMENT =====
function submitEnrollment(enrollmentData) {
  try {
    console.log('Processing enrollment for:', enrollmentData.fullName);
    console.log('EMI Required:', enrollmentData.emiRequired);
    console.log('Balance Fee:', enrollmentData.balanceFee);
    
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const enrollmentSheet = createEnrollmentSheet(ss);
    
    const totalFee = parseFloat(enrollmentData.totalFee) || 0;
    const discountValue = parseFloat(enrollmentData.discountValue) || 0;
    const discountType = enrollmentData.discountType || 'Rs';
    
    // Calculate final fee based on discount type
    let finalFee = totalFee;
    if (discountType === 'Rs') {
      finalFee = totalFee - discountValue;
    } else if (discountType === '%') {
      finalFee = totalFee - (totalFee * discountValue / 100);
    }
    finalFee = Math.max(0, finalFee);
    
    const initialPaid = parseFloat(enrollmentData.initialPaid) || 0;
    const balanceFee = Math.max(0, finalFee - initialPaid);
    
    let emiMonths = parseInt(enrollmentData.emiMonths) || 0;
    let emiPerMonth = parseFloat(enrollmentData.emiPerMonth) || 0;
    
    // If EMI is required but months not set, calculate them
    if (enrollmentData.emiRequired === 'Yes' && balanceFee > 0 && emiMonths === 0) {
      const programName = enrollmentData.programSelected || '';
      if (programName.includes('Diploma')) {
        emiMonths = 13;
      } else if (programName.includes('PG')) {
        emiMonths = 8;
      } else if (programName.includes('Certification')) {
        emiMonths = 2;
      }
      if (emiMonths > 0) {
        emiPerMonth = Math.ceil(balanceFee / emiMonths);
      }
      console.log('Auto-calculated EMI: months=' + emiMonths + ', perMonth=' + emiPerMonth);
    }
    
    let screenshotUrl = '';
    if (enrollmentData.paymentScreenshot && enrollmentData.paymentScreenshot.data) {
      screenshotUrl = uploadPaymentScreenshot(enrollmentData);
    }
    
    const enrollmentDate = new Date();
    
    const existingEnrollment = checkExistingEnrollment(enrollmentData.registrationId);
    let enrollmentId;
    let isUpdate = false;
    
    if (existingEnrollment) {
      enrollmentId = existingEnrollment.Enrollment_ID;
      isUpdate = true;
      console.log('Updating existing enrollment:', enrollmentId);
      
      const headers = enrollmentSheet.getRange(1, 1, 1, enrollmentSheet.getLastColumn()).getValues()[0];
      const data = enrollmentSheet.getDataRange().getValues();
      
      for (let i = 1; i < data.length; i++) {
        if (data[i][headers.indexOf('Registration_ID')] === enrollmentData.registrationId) {
          // Update all columns
          const updates = [
            enrollmentDate,
            enrollmentData.registrationId || '',
            enrollmentData.fullName || '',
            enrollmentData.email || '',
            enrollmentData.mobile || '',
            enrollmentData.city || '',
            enrollmentData.programSelected || '',
            totalFee,
            discountType,
            discountValue,
            finalFee,
            initialPaid,
            balanceFee,
            enrollmentData.emiRequired || 'No',
            emiMonths,
            emiPerMonth,
            enrollmentData.fullFeeStatus || 'PENDING',
            enrollmentData.batchMonth || '',
            enrollmentData.batchYear || '',
            enrollmentData.paymentMode || '',
            enrollmentData.transactionId || '',
            screenshotUrl,
            enrollmentData.counselorNotes || '',
            'Enrolled',
            enrollmentDate
          ];
          
          for (let j = 0; j < updates.length; j++) {
            enrollmentSheet.getRange(i + 1, j + 2).setValue(updates[j]);
          }
          break;
        }
      }
    } else {
      // CREATE new enrollment
      enrollmentId = generateEnrollmentId(enrollmentSheet);
      isUpdate = false;
      console.log('Creating new enrollment with ID:', enrollmentId);
      
      const rowData = [
        enrollmentId,
        enrollmentDate,
        enrollmentData.registrationId || '',
        enrollmentData.fullName || '',
        enrollmentData.email || '',
        enrollmentData.mobile || '',
        enrollmentData.city || '',
        enrollmentData.programSelected || '',
        totalFee,
        discountType,
        discountValue,
        finalFee,
        initialPaid,
        balanceFee,
        enrollmentData.emiRequired || 'No',
        emiMonths,
        emiPerMonth,
        enrollmentData.fullFeeStatus || 'PENDING',
        enrollmentData.batchMonth || '',
        enrollmentData.batchYear || '',
        enrollmentData.paymentMode || '',
        enrollmentData.transactionId || '',
        screenshotUrl,
        enrollmentData.counselorNotes || '',
        'Enrolled',
        enrollmentDate
      ];
      
      enrollmentSheet.appendRow(rowData);
    }
    
    // ===== EMI SCHEDULE GENERATION =====
    console.log('EMI Schedule Generation Check:');
    console.log('- EMI Required:', enrollmentData.emiRequired);
    console.log('- Balance Fee:', balanceFee);
    console.log('- EMI Months (calculated):', emiMonths);
    console.log('- Enrollment ID:', enrollmentId);
    
    // Generate EMI schedule if conditions are met
    if (enrollmentData.emiRequired === 'Yes' && balanceFee > 0 && emiMonths > 0) {
      console.log('Starting EMI schedule generation...');
      
      // Delete any existing EMI schedule for this enrollment
      const existingPayments = getPaymentSchedule(enrollmentId);
      if (existingPayments && existingPayments.length > 0) {
        console.log('Deleting existing EMI schedule for enrollment:', enrollmentId);
        deleteEMISchedule(enrollmentId);
      }
      
      // Prepare enrollment data for schedule generation
      const enrollmentForSchedule = {
        enrollmentId: enrollmentId,
        registrationId: enrollmentData.registrationId,
        fullName: enrollmentData.fullName,
        mobile: enrollmentData.mobile,
        email: enrollmentData.email,
        balanceFee: balanceFee,
        emiMonths: emiMonths,
        emiPerMonth: emiPerMonth,
        batchMonth: enrollmentData.batchMonth,
        batchYear: enrollmentData.batchYear
      };
      
      const generated = generateEMISchedule(enrollmentForSchedule);
      console.log('EMI Schedule generation result:', generated);
      
      if (generated) {
        console.log('✅ EMI schedule generated successfully for enrollment:', enrollmentId);
      }
    } else {
      console.log('EMI schedule NOT generated. Conditions not met:');
      console.log('- EMI Required =', enrollmentData.emiRequired);
      console.log('- Balance Fee > 0 =', balanceFee > 0);
      console.log('- EMI Months > 0 =', emiMonths > 0);
      
      // If EMI is not required, delete any existing EMI schedule
      const existingPayments = getPaymentSchedule(enrollmentId);
      if (existingPayments && existingPayments.length > 0) {
        console.log('Deleting existing EMI schedule for enrollment (EMI not required):', enrollmentId);
        deleteEMISchedule(enrollmentId);
      }
    }
    
    // Send email confirmation
    const rowDataForEmail = [
      enrollmentId,
      enrollmentDate,
      enrollmentData.registrationId || '',
      enrollmentData.fullName || '',
      enrollmentData.email || '',
      enrollmentData.mobile || '',
      enrollmentData.city || '',
      enrollmentData.programSelected || '',
      totalFee,
      discountType,
      discountValue,
      finalFee,
      initialPaid,
      balanceFee,
      enrollmentData.emiRequired || 'No',
      emiMonths,
      emiPerMonth,
      enrollmentData.fullFeeStatus || 'PENDING',
      enrollmentData.batchMonth || '',
      enrollmentData.batchYear || '',
      enrollmentData.paymentMode || '',
      enrollmentData.transactionId || '',
      screenshotUrl,
      enrollmentData.counselorNotes || '',
      'Enrolled',
      enrollmentDate
    ];
    
    sendEnrollmentConfirmation(enrollmentData, enrollmentId, rowDataForEmail, isUpdate);
    
    return {
      success: true,
      enrollmentId: enrollmentId,
      message: isUpdate ? 'Enrollment updated successfully!' : 'Enrollment submitted successfully!',
      isUpdate: isUpdate
    };
    
  } catch (error) {
    console.error('Error in submitEnrollment:', error);
    return {
      success: false,
      message: 'Error: ' + error.toString()
    };
  }
}

// ===== CREATE ENROLLMENT SHEET =====
function createEnrollmentSheet(ss) {
  const sheetName = 'Enrollments';
  let sheet = ss.getSheetByName(sheetName);
  
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    
    const headers = [
      'Enrollment_ID', 'Enrollment_Date', 'Registration_ID',
      'Full_Name', 'Email', 'Mobile', 'City', 'Program_Selected',
      'Total_Course_Fee', 'Discount_Type', 'Discount_Value', 'Final_Fee', 
      'Initial_Amount_Paid', 'Balance_Fee',
      'EMI_Required', 'EMI_Months', 'EMI_Per_Month', 'Full_Fee_Status',
      'Batch_Start_Month', 'Batch_Start_Year',
      'Payment_Mode', 'Transaction_ID', 'Payment_Screenshot_URL',
      'Counselor_Notes', 'Enrollment_Status', 'Last_Updated'
    ];
    
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setBackground('#2e7d32').setFontColor('white').setFontWeight('bold');
    sheet.setFrozenRows(1);
    console.log('Created enrollment sheet:', sheetName);
  }
  return sheet;
}

// ===== DELETE EMI SCHEDULE =====
function deleteEMISchedule(enrollmentId) {
  try {
    const paymentsSheet = getPaymentsSheet();
    const data = paymentsSheet.getDataRange().getValues();
    const headers = data[0];
    const enrollmentIdIndex = headers.indexOf('Enrollment_ID');
    
    const rowsToDelete = [];
    for (let i = data.length - 1; i >= 1; i--) {
      if (data[i][enrollmentIdIndex] === enrollmentId) {
        rowsToDelete.push(i + 1);
      }
    }
    
    rowsToDelete.sort((a, b) => b - a);
    for (const rowNum of rowsToDelete) {
      paymentsSheet.deleteRow(rowNum);
    }
    
    console.log(`Deleted ${rowsToDelete.length} payment records for enrollment ${enrollmentId}`);
    return true;
  } catch (error) {
    console.error('Error deleting EMI schedule:', error);
    return false;
  }
}

// ===== UPLOAD PAYMENT SCREENSHOT (For Enrollment) =====
function uploadPaymentScreenshot(enrollmentData) {
  try {
    const rootFolder = DriveApp.getRootFolder();
    const mainFolderName = 'ORG_NAME - Enrollment Screenshots';
    
    let mainFolder;
    const folders = rootFolder.getFoldersByName(mainFolderName);
    mainFolder = folders.hasNext() ? folders.next() : rootFolder.createFolder(mainFolderName);
    
    const studentFolderName = `${enrollmentData.fullName}_${enrollmentData.mobile}`.replace(/[^a-zA-Z0-9]/g, '_');
    let studentFolder;
    const studentFolders = mainFolder.getFoldersByName(studentFolderName);
    studentFolder = studentFolders.hasNext() ? studentFolders.next() : mainFolder.createFolder(studentFolderName);
    
    const fileName = `Payment_${enrollmentData.transactionId || Date.now()}.${enrollmentData.paymentScreenshot.name.split('.').pop()}`;
    const file = studentFolder.createFile(
      Utilities.newBlob(
        Utilities.base64Decode(enrollmentData.paymentScreenshot.data),
        enrollmentData.paymentScreenshot.mimeType,
        fileName
      )
    );
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return file.getUrl();
  } catch (error) {
    console.error('Error uploading screenshot:', error);
    return '';
  }
}

// ===== UPLOAD PAYMENT RECEIPT (For Installments) =====
function uploadPaymentReceipt(fileData, enrollmentId, installmentNumber, studentName, mobile) {
  try {
    const rootFolder = DriveApp.getRootFolder();
    const mainFolderName = 'ORG_NAME - Payment Receipts';
    let mainFolder;
    const folders = rootFolder.getFoldersByName(mainFolderName);
    mainFolder = folders.hasNext() ? folders.next() : rootFolder.createFolder(mainFolderName);
    
    const enrollmentFolderName = `${enrollmentId}_${studentName.replace(/[^a-zA-Z0-9]/g, '_')}`;
    let enrollmentFolder;
    const enrollmentFolders = mainFolder.getFoldersByName(enrollmentFolderName);
    enrollmentFolder = enrollmentFolders.hasNext() ? enrollmentFolders.next() : mainFolder.createFolder(enrollmentFolderName);
    
    const installmentsFolderName = 'Installments';
    let installmentsFolder;
    const installmentsFolders = enrollmentFolder.getFoldersByName(installmentsFolderName);
    installmentsFolder = installmentsFolders.hasNext() ? installmentsFolders.next() : enrollmentFolder.createFolder(installmentsFolderName);
    
    const timestamp = new Date();
    const dateStr = `${timestamp.getFullYear()}-${String(timestamp.getMonth() + 1).padStart(2, '0')}-${String(timestamp.getDate()).padStart(2, '0')}`;
    const fileName = `Installment_${installmentNumber}_${dateStr}_${timestamp.getTime()}.${fileData.name.split('.').pop()}`;
    
    const file = installmentsFolder.createFile(
      Utilities.newBlob(
        Utilities.base64Decode(fileData.data),
        fileData.mimeType,
        fileName
      )
    );
    
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return file.getUrl();
    
  } catch (error) {
    console.error('Error uploading payment receipt:', error);
    return '';
  }
}

// ===== SEND ENROLLMENT CONFIRMATION EMAIL =====
function sendEnrollmentConfirmation(enrollmentData, enrollmentId, rowData, isUpdate) {
  try {
    const action = isUpdate ? 'UPDATED' : 'CONFIRMED';
    
    if (enrollmentData.email) {
      const studentSubject = `Enrollment ${action} - ${enrollmentData.fullName}`;
      const studentBody = `
🎉 ENROLLMENT ${action}!

Dear ${enrollmentData.fullName},

Your enrollment has been ${isUpdate ? 'updated' : 'successfully processed'}.

📋 Enrollment Details:
• Enrollment ID: ${enrollmentId}
• Registration ID: ${enrollmentData.registrationId || 'N/A'}
• Program: ${enrollmentData.programSelected}
• Batch: ${enrollmentData.batchMonth} ${enrollmentData.batchYear}

💰 Payment Summary:
• Total Fee: ₹${rowData[8]}
• Discount Type: ${rowData[9]}
• Discount Value: ${rowData[10]}
• Final Fee: ₹${rowData[11]}
• Amount Paid: ₹${rowData[12]}
• Balance: ₹${rowData[13]}

✅ Next Steps:
1. You will receive course access details within 24 hours
2. Batch orientation will be conducted before start date
3. Keep your Enrollment ID for all future communications

Best regards,
ORG_NAME Team
      `;
      
      MailApp.sendEmail({ 
        to: enrollmentData.email, 
        subject: studentSubject, 
        body: studentBody, 
        name: 'ORG_NAME' 
      });
    }
    
    const salesSubject = `Enrollment ${action}: ${enrollmentId} - ${enrollmentData.fullName}`;
    const salesBody = `
${isUpdate ? '✏️ ENROLLMENT UPDATED' : '🚀 NEW ENROLLMENT COMPLETED'}

Enrollment ID: ${enrollmentId}
Registration ID: ${enrollmentData.registrationId || 'N/A'}
Student: ${enrollmentData.fullName}
Mobile: ${enrollmentData.mobile}
Email: ${enrollmentData.email}

Program: ${enrollmentData.programSelected}
Batch: ${enrollmentData.batchMonth} ${enrollmentData.batchYear}

Fee Details:
• Total: ₹${rowData[8]}
• Discount Type: ${rowData[9]}
• Discount Value: ${rowData[10]}
• Final: ₹${rowData[11]}
• Paid: ₹${rowData[12]}
• Balance: ₹${rowData[13]}

Payment Mode: ${enrollmentData.paymentMode}
Transaction ID: ${enrollmentData.transactionId || 'N/A'}

Timestamp: ${new Date().toLocaleString()}

Please update the student's record accordingly.

Best regards,
ORG_NAME System
    `;
    
    MailApp.sendEmail({ 
      to: CONFIG.SALES_TEAM_EMAIL, 
      subject: salesSubject, 
      body: salesBody 
    });
    
  } catch (error) {
    console.error('Error sending enrollment emails:', error);
  }
}

// ===== OTHER FUNCTIONS =====
function sendEmails(formData, registrationId) {
  const studentName = formData.fullName || 'Student';
  const studentEmail = formData.email;
  const sources = [formData.source];
  
  sendToSalesTeam(studentName, registrationId, formData);
  
  const marketingSources = ['Google', 'Google Search', 'Google Ads'];
  const hasMarketingSource = sources.some(source => 
    marketingSources.some(marketingSource => source && source.toLowerCase().includes(marketingSource.toLowerCase()))
  );
  
  if (hasMarketingSource) sendToMarketingTeam(studentName, registrationId, formData);
  if (studentEmail) sendToStudent(studentEmail, studentName, registrationId);
}

function sendToSalesTeam(studentName, registrationId, formData) {
  const subject = `New Registration: ${registrationId} - ${studentName}`;
  const body = `🚨 NEW REGISTRATION RECEIVED\n\nRegistration ID: ${registrationId}\nStudent Name: ${studentName}\nMobile: ${formData.mobile || 'N/A'}\nEmail: ${formData.email || 'N/A'}\nProgram: ${formData.program || 'N/A'}\nCity: ${formData.city || 'N/A'}\n\nAdditional Details:\n• Alternate Mobile: ${formData.altMobile || 'N/A'}\n• Current Status: ${formData.status || 'N/A'}\n• Stream: ${formData.stream || 'N/A'}\n• Source: ${formData.source || 'N/A'}\n\nTimestamp: ${new Date().toLocaleString()}\n\nPlease contact the student within 24 hours.\n\nBest regards,\nORG_NAME System`;
  
  try { MailApp.sendEmail({ to: CONFIG.SALES_TEAM_EMAIL, subject: subject, body: body }); } catch (error) { console.error('Failed to send email to Sales Team:', error); }
}

function sendToMarketingTeam(studentName, registrationId, formData) {
  const subject = `Marketing Lead: ${registrationId} - ${studentName}`;
  const body = `🎯 MARKETING LEAD IDENTIFIED\n\nRegistration ID: ${registrationId}\nStudent Name: ${studentName}\nMobile: ${formData.mobile || 'N/A'}\nEmail: ${formData.email || 'N/A'}\n\nThis lead came from: ${formData.source || 'N/A'}\n\nAdditional Info:\n• City: ${formData.city || 'N/A'}\n• Program Interested: ${formData.program || 'N/A'}\n• Current Status: ${formData.status || 'N/A'}\n\nTimestamp: ${new Date().toLocaleString()}\n\nPlease track this in your marketing CRM.\n\nBest regards,\nORG_NAME System`;
  
  try { MailApp.sendEmail({ to: CONFIG.MARKETING_TEAM_EMAIL, subject: subject, body: body }); } catch (error) { console.error('Failed to send email to Marketing Team:', error); }
}

function sendToStudent(studentEmail, studentName, registrationId) {
  const subject = 'Registration Confirmed - ORG_NAME';
  const body = `Dear ${studentName},\n\n🎉 Thank you for registering with ORG_NAME!\n\n📋 Your Registration Details:\n• Registration ID: ${registrationId}\n• Registration Date: ${new Date().toLocaleDateString()}\n\n✅ What happens next?\n1. Our counselor will contact you within 24 hours\n2. We'll discuss your career goals and suitable programs\n3. Schedule a counseling session at your convenience\n4. Proceed with enrollment when you're ready\n\n🔐 Keep your Registration ID safe:\nYou'll need it for:\n• Enrollment process\n• Payment tracking\n• Course access\n• Certificate issuance\n\nBest regards,\nORG_NAME Team`;
  
  try { MailApp.sendEmail({ to: studentEmail, subject: subject, body: body, name: 'ORG_NAME' }); } catch (error) { console.error('Failed to send email to student:', error); }
}

function testConnection() {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(CONFIG.MAIN_SHEET);
    if (!sheet) return { success: false, message: 'Sheet not found. Run initialize() first.' };
    return { success: true, message: 'Connected successfully!', sheetName: CONFIG.MAIN_SHEET, totalRows: sheet.getLastRow() - 1 };
  } catch (error) { return { success: false, message: 'Connection failed: ' + error.toString() }; }
}

function initialize() {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = createMainSheet(ss);
    return { success: true, message: 'Initialized successfully!' };
  } catch (error) { console.error('Error in initialize:', error); return { success: false, message: 'Initialization failed: ' + error.toString() }; }
}

function getStats() {
  try {
    const dashboardStats = getDashboardStats();
    const thisMonth = Object.values(dashboardStats.byCity).reduce((sum, count) => sum + count, 0);
    return { total: dashboardStats.total, today: dashboardStats.today, thisMonth: thisMonth };
  } catch (error) { return { total: 0, today: 0, thisMonth: 0 }; }
}

function getRegistrations(page = 1, pageSize = 20) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(CONFIG.MAIN_SHEET);
    if (!sheet || sheet.getLastRow() <= 1) return { data: [], total: 0, page: page, pageSize: pageSize, totalPages: 0 };
    
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const rows = data.slice(1);
    const total = rows.length;
    const totalPages = Math.ceil(total / pageSize);
    const startIndex = (page - 1) * pageSize;
    const endIndex = Math.min(startIndex + pageSize, total);
    const paginatedRows = rows.slice(startIndex, endIndex);
    
    const registrations = paginatedRows.map(row => {
      const obj = {};
      headers.forEach((header, index) => { obj[header] = row[index] instanceof Date ? row[index].toISOString() : row[index]; });
      return obj;
    });
    
    return { data: registrations, total: total, page: page, pageSize: pageSize, totalPages: totalPages };
  } catch (error) { return { data: [], total: 0, page: page, pageSize: pageSize, totalPages: 0 }; }
}

function getDashboardStats() {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(CONFIG.MAIN_SHEET);
    if (!sheet || sheet.getLastRow() <= 1) return { total: 0, today: 0, byCity: {}, byProgram: {}, byStatus: {} };
    
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const rows = data.slice(1);
    const stats = { total: rows.length, today: 0, byCity: {}, byProgram: {}, byStatus: {} };
    const today = new Date();
    const todayStart = new Date(today.getFullYear(), today.getMonth(), today.getDate());
    const todayEnd = new Date(today.getFullYear(), today.getMonth(), today.getDate() + 1);
    
    rows.forEach(row => {
      const reg = {};
      headers.forEach((header, index) => { reg[header] = row[index]; });
      if (reg.Timestamp instanceof Date && reg.Timestamp >= todayStart && reg.Timestamp < todayEnd) stats.today++;
      stats.byCity[reg.City || 'Other'] = (stats.byCity[reg.City || 'Other'] || 0) + 1;
      stats.byProgram[reg.Program_Interested || 'Unknown'] = (stats.byProgram[reg.Program_Interested || 'Unknown'] || 0) + 1;
      stats.byStatus[reg.Current_Status || 'Unknown'] = (stats.byStatus[reg.Current_Status || 'Unknown'] || 0) + 1;
    });
    return stats;
  } catch (error) { return { total: 0, today: 0, byCity: {}, byProgram: {}, byStatus: {} }; }
}

function debugSheetInfo() {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(CONFIG.MAIN_SHEET);
    if (!sheet) return { success: false, message: `Sheet "${CONFIG.MAIN_SHEET}" not found! Available sheets: ${ss.getSheets().map(s => s.getName()).join(', ')}` };
    return { success: true, sheetName: sheet.getName(), totalRows: sheet.getLastRow(), totalColumns: sheet.getLastColumn(), allSheets: ss.getSheets().map(s => s.getName()), headers: sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0] };
  } catch (error) { return { success: false, message: 'Error: ' + error.toString() }; }
}

function searchRegistrations(query, page = 1, pageSize = 20) {
  console.log('=== SEARCH FUNCTION CALLED ===');
  console.log('Query:', query, 'Page:', page, 'PageSize:', pageSize);
  
  try {
    if (!query || query.toString().trim() === '') return { data: [], total: 0, page: page, pageSize: pageSize, totalPages: 0 };
    const searchTerm = query.toString().toLowerCase().trim();
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(CONFIG.MAIN_SHEET);
    if (!sheet || sheet.getLastRow() <= 1) return { data: [], total: 0, page: page, pageSize: pageSize, totalPages: 0 };
    
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const regIdIndex = 0, nameIndex = 2, emailIndex = 3, mobileIndex = 4;
    const allMatches = [];
    
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const regId = row[regIdIndex] ? String(row[regIdIndex]).toLowerCase() : '';
      const name = row[nameIndex] ? String(row[nameIndex]).toLowerCase() : '';
      const email = row[emailIndex] ? String(row[emailIndex]).toLowerCase() : '';
      const mobile = row[mobileIndex] ? String(row[mobileIndex]).toLowerCase() : '';
      
      if (regId.includes(searchTerm) || name.includes(searchTerm) || email.includes(searchTerm) || mobile.includes(searchTerm)) {
        const result = {};
        headers.forEach((header, index) => { result[header] = row[index] instanceof Date ? row[index].toISOString() : row[index]; });
        allMatches.push(result);
      }
    }
    
    const total = allMatches.length;
    const totalPages = Math.ceil(total / pageSize);
    const startIndex = (page - 1) * pageSize;
    const endIndex = Math.min(startIndex + pageSize, total);
    const paginatedResults = allMatches.slice(startIndex, endIndex);
    
    return { data: paginatedResults, total: total, page: page, pageSize: pageSize, totalPages: totalPages };
  } catch (error) { return { data: [], total: 0, page: page, pageSize: pageSize, totalPages: 0 }; }
}

function getRegistrationById(registrationId) {
  try {
    if (!registrationId) return null;
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName(CONFIG.MAIN_SHEET);
    if (!sheet || sheet.getLastRow() <= 1) return null;
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const regIdIndex = 0;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][regIdIndex]) === registrationId) {
        const registration = {};
        headers.forEach((header, index) => { registration[header] = data[i][index] instanceof Date ? data[i][index].toISOString() : data[i][index]; });
        return registration;
      }
    }
    return null;
  } catch (error) { return null; }
}

function getEnrollmentForm() { return HtmlService.createHtmlOutputFromFile('enrollment').getContent(); }
function testSheetData() {
  const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
  const sheet = ss.getSheetByName(CONFIG.MAIN_SHEET);
  if (!sheet) { console.log('Sheet not found!'); return; }
  const lastRow = sheet.getLastRow();
  console.log('Total rows:', lastRow);
  if (lastRow <= 1) { console.log('No data rows'); return; }
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  console.log('Headers:', headers);
  const data = sheet.getRange(2, 1, Math.min(5, lastRow-1), sheet.getLastColumn()).getValues();
  data.forEach((row, index) => { console.log(`Row ${index + 2}:`, { Registration_ID: row[0], Full_Name: row[2], Email: row[3], Mobile: row[4] }); });
}

function getAdminView() { return HtmlService.createHtmlOutputFromFile('admin').getContent(); }
function verifyInternalPassword(password) { return password === CONFIG.INTERNAL_PASSWORD; }
function getPaymentsView() { return HtmlService.createHtmlOutputFromFile('payments').getContent(); }

// ===== PAYMENT FUNCTIONS =====

function getPaymentsSheet() {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    let sheet = ss.getSheetByName('Payments');
    
    if (!sheet) {
      console.log('Creating Payments sheet...');
      sheet = ss.insertSheet('Payments');
      
      const headers = [
        'Payment_ID', 'Payment_Date', 'Enrollment_ID', 'Registration_ID',
        'Student_Name', 'Mobile', 'Email', 'Installment_Number',
        'Due_Date', 'Due_Amount', 'Paid_Amount', 'Payment_Mode',
        'Transaction_ID', 'Payment_Status', 'Payment_Screenshot_URL',
        'Remarks', 'Recorded_By', 'Recorded_Date'
      ];
      
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      const headerRange = sheet.getRange(1, 1, 1, headers.length);
      headerRange.setBackground('#c4161c').setFontColor('white').setFontWeight('bold');
      sheet.setFrozenRows(1);
      
      sheet.setColumnWidth(1, 120);
      sheet.setColumnWidth(2, 120);
      sheet.setColumnWidth(3, 120);
      sheet.setColumnWidth(4, 120);
      sheet.setColumnWidth(5, 150);
      sheet.setColumnWidth(6, 120);
      sheet.setColumnWidth(7, 200);
      sheet.setColumnWidth(8, 100);
      sheet.setColumnWidth(9, 100);
      sheet.setColumnWidth(10, 100);
      sheet.setColumnWidth(11, 100);
      sheet.setColumnWidth(12, 120);
      sheet.setColumnWidth(13, 150);
      sheet.setColumnWidth(14, 100);
      sheet.setColumnWidth(15, 150);
      sheet.setColumnWidth(16, 200);
      sheet.setColumnWidth(17, 120);
      sheet.setColumnWidth(18, 120);
      
      console.log('Created Payments sheet successfully');
    }
    
    return sheet;
  } catch (error) {
    console.error('Error in getPaymentsSheet:', error);
    throw error;
  }
}

function generatePaymentId() {
  try {
    const currentYear = new Date().getFullYear();
    const prefix = 'PAY-' + currentYear + '-';
    const sheet = getPaymentsSheet();
    
    if (!sheet) {
      return prefix + '00001';
    }
    
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return prefix + '00001';
    }
    
    const idColumn = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    let maxSequence = 0;
    
    for (let i = 0; i < idColumn.length; i++) {
      const id = idColumn[i][0];
      if (id && typeof id === 'string' && id.startsWith(prefix)) {
        const sequence = parseInt(id.replace(prefix, ''));
        if (!isNaN(sequence) && sequence > maxSequence) {
          maxSequence = sequence;
        }
      }
    }
    
    const nextSequence = maxSequence + 1;
    return prefix + String(nextSequence).padStart(5, '0');
  } catch (error) {
    console.error('Error generating payment ID:', error);
    const currentYear = new Date().getFullYear();
    return 'PAY-' + currentYear + '-' + Date.now();
  }
}

function getPaymentSchedule(enrollmentId) {
  try {
    console.log('=== GET PAYMENT SCHEDULE CALLED ===');
    console.log('Enrollment ID:', enrollmentId);
    
    if (!enrollmentId) {
      console.log('No enrollment ID provided');
      return [];
    }
    
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const paymentsSheet = ss.getSheetByName('Payments');
    
    if (!paymentsSheet) {
      console.log('Payments sheet not found');
      return [];
    }
    
    const lastRow = paymentsSheet.getLastRow();
    console.log('Payments sheet last row:', lastRow);
    
    if (lastRow <= 1) {
      console.log('No data in payments sheet');
      return [];
    }
    
    const dataRange = paymentsSheet.getDataRange();
    const data = dataRange.getValues();
    const headers = data[0];
    
    console.log('Headers found:', headers);
    
    let enrollmentIdCol = -1;
    for (let i = 0; i < headers.length; i++) {
      if (headers[i] === 'Enrollment_ID') {
        enrollmentIdCol = i;
        break;
      }
    }
    
    if (enrollmentIdCol === -1) {
      console.log('Enrollment_ID column not found in Payments sheet');
      return [];
    }
    
    const results = [];
    const targetEnrollmentId = String(enrollmentId).trim();
    
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const rowEnrollmentId = row[enrollmentIdCol];
      const rowEnrollmentIdStr = rowEnrollmentId ? String(rowEnrollmentId).trim() : '';
      
      if (rowEnrollmentIdStr === targetEnrollmentId) {
        const payment = {};
        
        for (let j = 0; j < headers.length; j++) {
          const header = headers[j];
          let value = row[j];
          
          if (value === undefined || value === null) {
            value = '';
          } else if (value instanceof Date) {
            const day = value.getDate();
            const month = value.getMonth() + 1;
            const year = value.getFullYear();
            value = `${day}/${month}/${year}`;
          } else if (typeof value === 'string' && value.match(/^\d{1,2}\/\d{1,2}\/\d{4}$/)) {
            value = value;
          }
          
          payment[header] = value;
        }
        
        results.push(payment);
        console.log(`Found payment ${i}: Installment ${payment.Installment_Number}, Due: ${payment.Due_Date}, Amount: ${payment.Due_Amount}`);
      }
    }
    
    console.log(`✅ Returning ${results.length} payment records for enrollment ${enrollmentId}`);
    return results;
    
  } catch (error) {
    console.error('Error in getPaymentSchedule:', error);
    return [];
  }
}

function generateEMISchedule(enrollmentData) {
  try {
    console.log('=== GENERATE EMI SCHEDULE CALLED ===');
    console.log('Enrollment Data:', JSON.stringify(enrollmentData));
    
    if (!enrollmentData.enrollmentId) {
      console.error('EMI schedule not generated: enrollmentId is missing');
      return false;
    }
    
    const enrollmentId = enrollmentData.enrollmentId;
    const registrationId = enrollmentData.registrationId || '';
    const studentName = enrollmentData.fullName || '';
    const mobile = enrollmentData.mobile || '';
    const email = enrollmentData.email || '';
    const balanceFee = parseFloat(enrollmentData.balanceFee) || 0;
    const emiMonths = parseInt(enrollmentData.emiMonths) || 0;
    const emiPerMonth = parseFloat(enrollmentData.emiPerMonth) || 0;
    const batchMonth = enrollmentData.batchMonth;
    const batchYear = enrollmentData.batchYear;
    
    console.log('Parsed values:');
    console.log('- enrollmentId:', enrollmentId);
    console.log('- balanceFee:', balanceFee);
    console.log('- emiMonths:', emiMonths);
    console.log('- emiPerMonth:', emiPerMonth);
    
    if (emiMonths <= 0) {
      console.log('EMI schedule not generated: emiMonths is 0 or less');
      return false;
    }
    
    if (balanceFee <= 0) {
      console.log('EMI schedule not generated: balanceFee is 0 or less');
      return false;
    }
    
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    let paymentsSheet = ss.getSheetByName('Payments');
    
    if (!paymentsSheet) {
      console.log('Creating Payments sheet...');
      paymentsSheet = ss.insertSheet('Payments');
      
      const headers = [
        'Payment_ID', 'Payment_Date', 'Enrollment_ID', 'Registration_ID',
        'Student_Name', 'Mobile', 'Email', 'Installment_Number',
        'Due_Date', 'Due_Amount', 'Paid_Amount', 'Payment_Mode',
        'Transaction_ID', 'Payment_Status', 'Payment_Screenshot_URL',
        'Remarks', 'Recorded_By', 'Recorded_Date'
      ];
      
      paymentsSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      const headerRange = paymentsSheet.getRange(1, 1, 1, headers.length);
      headerRange.setBackground('#c4161c').setFontColor('white').setFontWeight('bold');
      paymentsSheet.setFrozenRows(1);
      console.log('Created Payments sheet');
    }
    
    let startDate;
    if (batchMonth && batchYear) {
      const monthMap = {
        'January': 0, 'February': 1, 'March': 2, 'April': 3,
        'May': 4, 'June': 5, 'July': 6, 'August': 7,
        'September': 8, 'October': 9, 'November': 10, 'December': 11
      };
      const monthNum = monthMap[batchMonth];
      if (monthNum !== undefined) {
        startDate = new Date(parseInt(batchYear), monthNum, 15);
      } else {
        startDate = new Date();
        startDate.setDate(15);
        startDate.setMonth(startDate.getMonth() + 1);
      }
    } else {
      startDate = new Date();
      startDate.setDate(15);
      startDate.setMonth(startDate.getMonth() + 1);
    }
    
    console.log(`Generating ${emiMonths} EMI installments for enrollment ${enrollmentId}, amount: ₹${emiPerMonth}/month`);
    
    let generatedCount = 0;
    
    for (let i = 0; i < emiMonths; i++) {
      const dueDate = new Date(startDate);
      dueDate.setMonth(startDate.getMonth() + i);
      
      const paymentId = generatePaymentId();
      
      const day = dueDate.getDate();
      const month = dueDate.getMonth() + 1;
      const year = dueDate.getFullYear();
      const formattedDate = `${day}/${month}/${year}`;
      
      const paymentData = [
        paymentId,
        '',
        enrollmentId,
        registrationId,
        studentName,
        mobile,
        email,
        i + 1,
        formattedDate,
        emiPerMonth,
        0,
        '',
        '',
        'Pending',
        '',
        '',
        '',
        ''
      ];
      
      paymentsSheet.appendRow(paymentData);
      generatedCount++;
      console.log(`Generated installment ${i + 1}: Payment ID ${paymentId}, Due Date ${formattedDate}, Amount ₹${emiPerMonth}`);
    }
    
    console.log(`✅ Generated ${generatedCount} EMI installments for enrollment ${enrollmentId}`);
    
    const verifySchedule = getPaymentSchedule(enrollmentId);
    console.log(`Verification: Found ${verifySchedule.length} payment records after generation`);
    
    return generatedCount > 0;
    
  } catch (error) {
    console.error('Error generating EMI schedule:', error);
    return false;
  }
}

function recordPayment(paymentData) {
  try {
    const paymentsSheet = getPaymentsSheet();
    const data = paymentsSheet.getDataRange().getValues();
    const headers = data[0];
    
    const paymentIdIndex = headers.indexOf('Payment_ID');
    const paidAmountIndex = headers.indexOf('Paid_Amount');
    const paymentStatusIndex = headers.indexOf('Payment_Status');
    const paymentDateIndex = headers.indexOf('Payment_Date');
    const paymentModeIndex = headers.indexOf('Payment_Mode');
    const transactionIdIndex = headers.indexOf('Transaction_ID');
    const screenshotUrlIndex = headers.indexOf('Payment_Screenshot_URL');
    const remarksIndex = headers.indexOf('Remarks');
    const recordedByIndex = headers.indexOf('Recorded_By');
    const recordedDateIndex = headers.indexOf('Recorded_Date');
    const installmentNumberIndex = headers.indexOf('Installment_Number');
    
    let found = false;
    let paymentId = '';
    let installmentNumber = '';
    let enrollmentId = paymentData.enrollmentId;
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][paymentIdIndex] === paymentData.paymentId) {
        // Only write metadata here — paid amount & status are handled by updateRemainingInstallments
        paymentsSheet.getRange(i + 1, paymentDateIndex + 1).setValue(new Date());
        paymentsSheet.getRange(i + 1, paymentModeIndex + 1).setValue(paymentData.paymentMode);
        paymentsSheet.getRange(i + 1, transactionIdIndex + 1).setValue(paymentData.transactionId || '');
        paymentsSheet.getRange(i + 1, screenshotUrlIndex + 1).setValue(paymentData.screenshotUrl || '');
        paymentsSheet.getRange(i + 1, remarksIndex + 1).setValue(paymentData.remarks || '');
        paymentsSheet.getRange(i + 1, recordedByIndex + 1).setValue(paymentData.recordedBy || 'System');
        paymentsSheet.getRange(i + 1, recordedDateIndex + 1).setValue(new Date());
        
        installmentNumber = data[i][installmentNumberIndex];
        paymentId = data[i][paymentIdIndex];
        found = true;
        break;
      }
    }
    
    if (!found) return { success: false, message: 'Payment record not found' };
    
    updateRemainingInstallments(paymentData.enrollmentId, paymentData.paidAmount, installmentNumber);
    updateEnrollmentBalance(paymentData.enrollmentId);
    
    return {
      success: true,
      paymentId: paymentId,
      message: 'Payment recorded successfully'
    };
    
  } catch (error) {
    console.error('Error recording payment:', error);
    return { success: false, message: 'Error: ' + error.toString() };
  }
}

function updateRemainingInstallments(enrollmentId, paidAmount, currentInstallmentNum) {
  try {
    const paymentsSheet = getPaymentsSheet();
    const data = paymentsSheet.getDataRange().getValues();
    const headers = data[0];
    
    const enrollmentIdIndex    = headers.indexOf('Enrollment_ID');
    const installmentNumIndex  = headers.indexOf('Installment_Number');
    const dueAmountIndex       = headers.indexOf('Due_Amount');
    const paidAmountColIndex   = headers.indexOf('Paid_Amount');
    const paymentStatusIndex   = headers.indexOf('Payment_Status');
    
    // Collect all installments for this enrollment, sorted by number
    const installments = [];
    for (let i = 1; i < data.length; i++) {
      if (data[i][enrollmentIdIndex] === enrollmentId) {
        installments.push({
          row:            i + 1,
          installmentNum: data[i][installmentNumIndex],
          dueAmount:      parseFloat(data[i][dueAmountIndex])     || 0,
          paidAmount:     parseFloat(data[i][paidAmountColIndex])  || 0,
          status:         data[i][paymentStatusIndex]
        });
      }
    }
    installments.sort(function(a, b) { return a.installmentNum - b.installmentNum; });
    
    // Find the installment being paid now
    let currentIndex = -1;
    for (let i = 0; i < installments.length; i++) {
      if (installments[i].installmentNum == currentInstallmentNum) {
        currentIndex = i;
        break;
      }
    }
    if (currentIndex === -1) return;
    
    const cur          = installments[currentIndex];
    const alreadyPaid  = cur.paidAmount;                   // what was already on this row
    const totalForCur  = alreadyPaid + paidAmount;         // new cumulative paid on this installment
    
    // ── RULE: Due_Amount is NEVER changed. It is the original agreed amount. ──
    // Status and Paid_Amount are the only things we write.
    
    if (totalForCur >= cur.dueAmount) {
      // Fully paid or overpaid on this installment
      const overpayment = totalForCur - cur.dueAmount;
      const newStatus   = overpayment > 0 ? 'Paid More' : 'Paid';
      
      paymentsSheet.getRange(cur.row, paidAmountColIndex + 1).setValue(totalForCur);
      paymentsSheet.getRange(cur.row, paymentStatusIndex + 1).setValue(newStatus);
      
      // Apply overflow sequentially to next installments (fill their Paid_Amount in order)
      // Due_Amount on those rows stays untouched.
      if (overpayment > 0) {
        let remaining = overpayment;
        for (let i = currentIndex + 1; i < installments.length && remaining > 0; i++) {
          const inst        = installments[i];
          const alreadyHere = inst.paidAmount;
          const stillNeeded = inst.dueAmount - alreadyHere;   // how much this installment still needs
          
          if (stillNeeded <= 0) continue;                     // already fully covered, skip
          
          const apply       = Math.min(remaining, stillNeeded);
          const newPaid     = alreadyHere + apply;
          remaining        -= apply;
          
          paymentsSheet.getRange(inst.row, paidAmountColIndex + 1).setValue(newPaid);
          
          if (newPaid >= inst.dueAmount) {
            paymentsSheet.getRange(inst.row, paymentStatusIndex + 1).setValue('Paid');
          } else {
            paymentsSheet.getRange(inst.row, paymentStatusIndex + 1).setValue('Partial');
          }
        }
        // Note: if remaining > 0 after the loop, it means the total paid exceeded the entire
        // fee — this is already blocked by the frontend balance cap, but the balance
        // recalculation in updateEnrollmentBalance will still reflect the truth.
      }
      
    } else {
      // Partial payment — record what was paid, leave Due_Amount alone, mark Partial
      paymentsSheet.getRange(cur.row, paidAmountColIndex + 1).setValue(totalForCur);
      paymentsSheet.getRange(cur.row, paymentStatusIndex  + 1).setValue('Partial');
    }
    
  } catch (error) {
    console.error('Error in updateRemainingInstallments:', error);
  }
}

function updateEnrollmentBalance(enrollmentId) {
  try {
    const paymentsSheet = getPaymentsSheet();
    const paymentsData  = paymentsSheet.getDataRange().getValues();
    const paymentsHdrs  = paymentsData[0];
    
    const pmtEnrollIdx  = paymentsHdrs.indexOf('Enrollment_ID');
    const pmtPaidIdx    = paymentsHdrs.indexOf('Paid_Amount');
    const pmtDateIdx    = paymentsHdrs.indexOf('Payment_Date');
    
    // Sum only installments that had a real payment recorded (Payment_Date is set).
    // Overflow-applied rows (from sequential fill) do NOT get a Payment_Date,
    // so they are automatically excluded — no double-counting.
    let totalEmiPaid = 0;
    for (let i = 1; i < paymentsData.length; i++) {
      if (paymentsData[i][pmtEnrollIdx] === enrollmentId) {
        const payDate    = paymentsData[i][pmtDateIdx];
        const hasDate    = payDate && String(payDate).trim() !== '';
        if (hasDate) {
          totalEmiPaid += parseFloat(paymentsData[i][pmtPaidIdx]) || 0;
        }
      }
    }
    
    const ss              = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const enrollSheet     = ss.getSheetByName('Enrollments');
    const enrollData      = enrollSheet.getDataRange().getValues();
    const enrollHdrs      = enrollData[0];
    
    const enrIdIdx        = enrollHdrs.indexOf('Enrollment_ID');
    const initialPaidIdx  = enrollHdrs.indexOf('Initial_Amount_Paid');  // upfront at enrollment — read-only here
    const balanceIdx      = enrollHdrs.indexOf('Balance_Fee');
    const statusIdx       = enrollHdrs.indexOf('Full_Fee_Status');
    const finalFeeIdx     = enrollHdrs.indexOf('Final_Fee');
    
    for (let i = 1; i < enrollData.length; i++) {
      if (enrollData[i][enrIdIdx] === enrollmentId) {
        const finalFee       = parseFloat(enrollData[i][finalFeeIdx])     || 0;
        const initialUpfront = parseFloat(enrollData[i][initialPaidIdx])  || 0;  // upfront, never changed here
        const grandTotalPaid = initialUpfront + totalEmiPaid;
        const newBalance     = Math.max(0, finalFee - grandTotalPaid);
        const newStatus      = newBalance <= 0 ? 'PAID' : (grandTotalPaid > 0 ? 'PARTIAL' : 'PENDING');
        
        // Only update Balance_Fee and Full_Fee_Status.
        // Initial_Amount_Paid is the enrollment-time upfront and must NOT be overwritten.
        enrollSheet.getRange(i + 1, balanceIdx + 1).setValue(newBalance);
        enrollSheet.getRange(i + 1, statusIdx   + 1).setValue(newStatus);
        
        console.log('Balance updated for ' + enrollmentId +
          ': upfront=₹' + initialUpfront +
          ', emiPaid=₹' + totalEmiPaid +
          ', total=₹'   + grandTotalPaid +
          ', balance=₹' + newBalance);
        break;
      }
    }
    
    return true;
  } catch (error) {
    console.error('Error in updateEnrollmentBalance:', error);
    return false;
  }
}

function getEnrollmentPaymentSummary(enrollmentId) {
  try {
    const paymentsSheet = getPaymentsSheet();
    const data = paymentsSheet.getDataRange().getValues();
    const headers = data[0];
    
    const enrollmentIdIndex = headers.indexOf('Enrollment_ID');
    const dueAmountIndex = headers.indexOf('Due_Amount');
    const paidAmountIndex = headers.indexOf('Paid_Amount');
    const paymentStatusIndex = headers.indexOf('Payment_Status');
    const dueDateIndex = headers.indexOf('Due_Date');
    const installmentNumberIndex = headers.indexOf('Installment_Number');
    const paymentIdIndex = headers.indexOf('Payment_ID');
    
    const installments = [];
    let totalDue = 0;
    let totalPaid = 0;
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][enrollmentIdIndex] === enrollmentId) {
        const installment = {
          paymentId: data[i][paymentIdIndex],
          installmentNumber: data[i][installmentNumberIndex],
          dueDate: data[i][dueDateIndex],
          dueAmount: data[i][dueAmountIndex],
          paidAmount: data[i][paidAmountIndex] || 0,
          status: data[i][paymentStatusIndex]
        };
        installments.push(installment);
        totalDue += parseFloat(installment.dueAmount) || 0;
        totalPaid += parseFloat(installment.paidAmount) || 0;
      }
    }
    
    return {
      success: true,
      installments: installments,
      totalDue: totalDue,
      totalPaid: totalPaid,
      balance: totalDue - totalPaid
    };
    
  } catch (error) {
    console.error('Error getting payment summary:', error);
    return { success: false, error: error.toString() };
  }
}

function searchEnrollmentsForPayment(query) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName('Enrollments');
    
    if (!sheet || sheet.getLastRow() <= 1) return [];
    
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const searchTerm = query.toString().toLowerCase().trim();
    
    const results = [];
    
    for (let i = 1; i < Math.min(data.length, 200); i++) {
      const row = data[i];
      const enrollmentId = (row[0] || '').toString().toLowerCase();
      const name = (row[3] || '').toString().toLowerCase();
      const mobile = (row[5] || '').toString().toLowerCase();
      const email = (row[4] || '').toString().toLowerCase();
      
      if (enrollmentId.includes(searchTerm) || 
          name.includes(searchTerm) || 
          mobile.includes(searchTerm) || 
          email.includes(searchTerm)) {
        
        const enrollment = {
          Enrollment_ID: row[0],
          Full_Name: row[3],
          Mobile: row[5],
          Email: row[4],
          City: row[6],
          Program_Selected: row[7],
          Final_Fee: row[11],
          Initial_Amount_Paid: row[12],
          Balance_Fee: row[13],
          EMI_Required: row[14],
          EMI_Months: row[15]
        };
        results.push(enrollment);
        if (results.length >= 20) break;
      } 
    }
    
    return results;
  } catch (error) {
    console.error('Error searching enrollments:', error);
    return [];
  }
}

function getEnrollmentById(enrollmentId) {
  try {
    if (!enrollmentId) return null;
    
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName('Enrollments');
    
    if (!sheet || sheet.getLastRow() <= 1) return null;
    
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    
    const enrollmentIdIndex = headers.indexOf('Enrollment_ID');
    if (enrollmentIdIndex === -1) return null;
    
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][enrollmentIdIndex]) === enrollmentId) {
        const enrollment = {};
        headers.forEach((header, index) => {
          const value = data[i][index];
          enrollment[header] = value instanceof Date ? value.toISOString() : value;
        });
        return enrollment;
      }
    }
    return null;
  } catch (error) {
    console.error('Error getting enrollment by ID:', error);
    return null;
  }
}

// ===== ENROLLMENT LIST FUNCTIONS =====

function getAllEnrollments() {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName('Enrollments');
    
    if (!sheet || sheet.getLastRow() <= 1) return [];
    
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const enrollments = [];
    
    for (let i = 1; i < data.length; i++) {
      const enrollment = {};
      headers.forEach((header, index) => {
        const value = data[i][index];
        enrollment[header] = value instanceof Date ? value.toISOString() : value;
      });
      enrollments.push(enrollment);
    }
    
    return enrollments;
  } catch (error) {
    console.error('Error getting all enrollments:', error);
    return [];
  }
}

function searchEnrollments(query) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName('Enrollments');
    
    if (!sheet || sheet.getLastRow() <= 1) return [];
    
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const searchTerm = query.toString().toLowerCase().trim();
    
    if (!searchTerm) return [];
    
    const results = [];
    
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const enrollmentId = (row[0] || '').toString().toLowerCase();
      const name = (row[3] || '').toString().toLowerCase();
      const mobile = (row[5] || '').toString().toLowerCase();
      const email = (row[4] || '').toString().toLowerCase();
      const registrationId = (row[2] || '').toString().toLowerCase();
      
      if (enrollmentId.includes(searchTerm) || 
          name.includes(searchTerm) || 
          mobile.includes(searchTerm) || 
          email.includes(searchTerm) ||
          registrationId.includes(searchTerm)) {
        
        const enrollment = {};
        headers.forEach((header, index) => {
          const value = data[i][index];
          enrollment[header] = value instanceof Date ? value.toISOString() : value;
        });
        results.push(enrollment);
      }
    }
    
    return results;
  } catch (error) {
    console.error('Error searching enrollments:', error);
    return [];
  }
}

function debugEnrollment(enrollmentId) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const sheet = ss.getSheetByName('Enrollments');
    if (!sheet) return { success: false, message: 'Enrollments sheet not found' };
    
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === enrollmentId) {
        const enrollment = {};
        headers.forEach((header, index) => {
          enrollment[header] = data[i][index];
        });
        return { success: true, enrollment: enrollment };
      }
    }
    return { success: false, message: 'Enrollment not found' };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

function debugEnrollmentWithPayments(enrollmentId) {
  try {
    console.log('=== DEBUG ENROLLMENT WITH PAYMENTS ===');
    console.log('Enrollment ID:', enrollmentId);
    
    const enrollment = getEnrollmentById(enrollmentId);
    console.log('Enrollment Data:', JSON.stringify(enrollment));
    
    const payments = getPaymentSchedule(enrollmentId);
    console.log('Payment Schedule Count:', payments.length);
    console.log('Payment Schedule:', JSON.stringify(payments));
    
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const paymentsSheet = ss.getSheetByName('Payments');
    if (paymentsSheet) {
      console.log('Payments sheet exists, last row:', paymentsSheet.getLastRow());
      const headers = paymentsSheet.getRange(1, 1, 1, paymentsSheet.getLastColumn()).getValues()[0];
      console.log('Payments sheet headers:', headers);
    } else {
      console.log('Payments sheet does NOT exist');
    }
    
    return {
      success: true,
      enrollment: enrollment,
      paymentsCount: payments.length,
      payments: payments
    };
  } catch (error) {
    console.error('Debug error:', error);
    return { success: false, error: error.toString() };
  }
}