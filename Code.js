// ==================== CONFIGURATION ====================
const SPREADSHEET_ID = '16-4ZRh6lWxjVXJHfhN4nzIUlWL_aHWp3duST62iF-u0';
const SHEET_NAME = 'Contacts';
const CAMPAIGNS_SHEET = 'Campaigns';
const TEMPLATES_SHEET = 'Templates';
const ACTIVITY_LOG_SHEET = 'ActivityLog';
const CONFIG_SHEET = 'Config';
const ADMIN_EMAIL = 'arveharshil@gmail.com';

// ==================== DOGET FUNCTION ====================
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('WhatsApp Bulk Messenger Pro')
    .setFaviconUrl('https://www.whatsapp.com/favicon.ico')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ==================== SHEET INITIALIZATION ====================
function initializeSheets() {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    
    // Contacts Sheet
    let contactSheet = ss.getSheetByName(SHEET_NAME);
    if (!contactSheet) {
      contactSheet = ss.insertSheet(SHEET_NAME);
      contactSheet.getRange(1, 1, 1, 9).setValues([['ID', 'Company Name', 'Phone Number', 'Email', 'City', 'Industry', 'Tags', 'Sent Status', 'Last Sent']]);
      contactSheet.getRange('1:1').setFontWeight('bold');
      contactSheet.setFrozenRows(1);
    }
    
    // Campaigns Sheet
    let campaignSheet = ss.getSheetByName(CAMPAIGNS_SHEET);
    if (!campaignSheet) {
      campaignSheet = ss.insertSheet(CAMPAIGNS_SHEET);
      campaignSheet.getRange(1, 1, 1, 8).setValues([['ID', 'Campaign Name', 'Template Used', 'Sent Date', 'Total Sent', 'Successful', 'Failed', 'Status']]);
      campaignSheet.getRange('1:1').setFontWeight('bold');
    }
    
    // Templates Sheet
    let templateSheet = ss.getSheetByName(TEMPLATES_SHEET);
    if (!templateSheet) {
      templateSheet = ss.insertSheet(TEMPLATES_SHEET);
      templateSheet.getRange(1, 1, 1, 5).setValues([['ID', 'Template Name', 'Message Content', 'Created Date', 'Usage Count']]);
      templateSheet.getRange('1:1').setFontWeight('bold');
      
      const templates = [
        [
          Utilities.getUuid(), 
          'Business Introduction', 
          'Hello {company_name},\n\nThis is {your_name} from {your_company}. I help businesses leverage AI and automation to improve efficiency and growth.\n\nWould you be interested in a quick 5-minute chat to explore how we can add value to your business?\n\nBest regards,\n{your_name}\n{your_phone}',
          new Date().toISOString(),
          0
        ],
        [
          Utilities.getUuid(),
          'Follow Up',
          'Hi {company_name},\n\nFollowing up on my previous message. I would love to connect and discuss how we can help streamline your operations.\n\nWhen would be a good time for a quick call?\n\nThanks,\n{your_name}',
          new Date().toISOString(),
          0
        ],
        [
          Utilities.getUuid(),
          'AI Services Offer',
          'Dear {company_name} team,\n\nI specialize in AI-powered solutions for businesses in the {industry} sector.\n\nMy services include:\n✅ Custom AI Chatbots\n✅ Business Process Automation\n✅ Smart CRM Systems\n✅ AI Calling Agents\n\nI\'ve helped 50+ businesses reduce costs and increase efficiency.\n\nWould you be open to a 10-minute demo?\n\nBest regards,\n{your_name}\n{your_phone}',
          new Date().toISOString(),
          0
        ]
      ];
      
      templates.forEach(template => {
        templateSheet.getRange(templateSheet.getLastRow() + 1, 1, 1, 5).setValues([template]);
      });
    }
    
    // Activity Log Sheet
    let logSheet = ss.getSheetByName(ACTIVITY_LOG_SHEET);
    if (!logSheet) {
      logSheet = ss.insertSheet(ACTIVITY_LOG_SHEET);
      logSheet.getRange(1, 1, 1, 7).setValues([['Timestamp', 'Action', 'User', 'Details', 'Contact ID', 'Campaign ID', 'Email Sent']]);
      logSheet.getRange('1:1').setFontWeight('bold');
    }
    
    // Config Sheet
    let configSheet = ss.getSheetByName(CONFIG_SHEET);
    if (!configSheet) {
      configSheet = ss.insertSheet(CONFIG_SHEET);
      configSheet.getRange(1, 1, 1, 2).setValues([['Setting', 'Value']]);
      configSheet.getRange('1:1').setFontWeight('bold');
      
      const configs = [
        ['Your Name', 'Prashant Bajpai'],
        ['Your Company', 'Tech Solutions'],
        ['Your Phone', '+919026859943'],
        ['Default Country Code', '91'],
        ['Delay Between Messages (ms)', '5000'],
        ['Admin Email', ADMIN_EMAIL],
        ['Low Contact Threshold', '10'],
        ['Send Email Notifications', 'Yes']
      ];
      
      configs.forEach(config => {
        configSheet.getRange(configSheet.getLastRow() + 1, 1, 1, 2).setValues([config]);
      });
    }
    
    sendEmailNotification('✅ System Initialized', 'WhatsApp Bulk Messenger Pro has been initialized successfully!\n\nAll sheets have been created and configured.\n\nYou can now start adding contacts and sending messages.');
    
    return { success: true, message: 'All sheets initialized' };
  } catch (error) {
    sendErrorNotification(error.toString(), 'initializeSheets');
    return { success: false, message: error.toString() };
  }
}

// ==================== EMAIL NOTIFICATIONS ====================
function sendEmailNotification(subject, body, isError = false) {
  try {
    const config = getConfig();
    const adminEmail = config['Admin Email'] || ADMIN_EMAIL;
    const sendEmails = config['Send Email Notifications'] || 'Yes';
    
    if (sendEmails !== 'Yes') {
      return { success: true, message: 'Email notifications disabled' };
    }
    
    const emailBody = `
      ${isError ? '⚠️ ERROR ALERT ⚠️\n\n' : '📊 WhatsApp Messenger Notification\n\n'}
      Time: ${new Date().toLocaleString()}
      
      ${body}
      
      ---
      WhatsApp Bulk Messenger Pro
      Automated Notification System
      ${new Date().toISOString()}
    `;
    
    GmailApp.sendEmail(adminEmail, subject, emailBody);
    logActivity('Email Sent', `Sent: ${subject}`, null, null, true);
    return { success: true };
  } catch (error) {
    console.error('Failed to send email:', error);
    return { success: false, error: error.toString() };
  }
}

function sendCampaignCompleteNotification(campaignName, totalSent, successful, failed) {
  const subject = `✅ Campaign Complete: ${campaignName}`;
  const body = `
    CAMPAIGN COMPLETION REPORT
    =========================
    
    Campaign: ${campaignName}
    Total Messages: ${totalSent}
    Successful: ${successful}
    Failed: ${failed}
    Success Rate: ${((successful/totalSent)*100).toFixed(2)}%
    
    Completed at: ${new Date().toLocaleString()}
    
    ${failed > 0 ? '\n⚠️ Some messages failed to send. Check the activity log for details.' : '\n🎉 All messages sent successfully!'}
  `;
  
  sendEmailNotification(subject, body);
}

function sendCampaignStartNotification(campaignName, totalRecipients, templateName) {
  const subject = `🚀 Campaign Started: ${campaignName}`;
  const body = `
    CAMPAIGN STARTED
    ================
    
    Campaign: ${campaignName}
    Template: ${templateName}
    Total Recipients: ${totalRecipients}
    Started at: ${new Date().toLocaleString()}
    
    You will receive a completion report when the campaign finishes.
  `;
  
  sendEmailNotification(subject, body);
}

function sendErrorNotification(error, context) {
  const subject = `❌ System Error: ${context}`;
  const body = `
    ERROR DETAILS
    =============
    
    Error: ${error}
    Context: ${context}
    Time: ${new Date().toLocaleString()}
    
    Please check the spreadsheet activity log for more details.
    Action may be required to resolve this issue.
  `;
  
  sendEmailNotification(subject, body, true);
}

function sendDailySummaryReport() {
  try {
    const stats = getStats();
    const recentActivity = getActivityLog(50);
    const campaigns = getAllCampaigns();
    
    const today = new Date().toISOString().split('T')[0];
    const todayCampaigns = campaigns.filter(c => c.sentDate && c.sentDate.split('T')[0] === today);
    const totalSentToday = todayCampaigns.reduce((sum, c) => sum + (c.successful || 0), 0);
    
    const subject = `📊 Daily Report - ${today}`;
    const body = `
      DAILY SUMMARY REPORT
      ====================
      
      CONTACT STATISTICS:
      - Total Contacts: ${stats.total}
      - Currently Sent: ${stats.sent}
      - Pending: ${stats.pending}
      
      TODAY'S ACTIVITY:
      - Campaigns Run: ${todayCampaigns.length}
      - Messages Sent: ${totalSentToday}
      
      RECENT ACTIVITY (Last 10 entries):
      ${recentActivity.slice(0, 10).map(log => `- ${log.timestamp.split('T')[0]} ${log.timestamp.split('T')[1]?.split('.')[0] || ''}: ${log.action} - ${log.details}`).join('\n')}
      
      ====================
      Automated daily report from WhatsApp Messenger Pro
    `;
    
    sendEmailNotification(subject, body);
    logActivity('Daily Report', 'Daily summary email sent successfully');
  } catch (error) {
    sendErrorNotification(error.toString(), 'sendDailySummaryReport');
  }
}

function sendWeeklyPerformanceReport() {
  try {
    const stats = getStats();
    const campaigns = getAllCampaigns();
    const templates = getAllTemplates();
    
    const oneWeekAgo = new Date();
    oneWeekAgo.setDate(oneWeekAgo.getDate() - 7);
    
    const recentCampaigns = campaigns.filter(c => new Date(c.sentDate) > oneWeekAgo);
    const totalSent = recentCampaigns.reduce((sum, c) => sum + (c.totalSent || 0), 0);
    const totalSuccessful = recentCampaigns.reduce((sum, c) => sum + (c.successful || 0), 0);
    
    const subject = `📈 Weekly Report - ${new Date().toISOString().split('T')[0]}`;
    const body = `
      WEEKLY PERFORMANCE SUMMARY
      ==========================
      
      Period: Last 7 days
      Date: ${new Date().toLocaleString()}
      
      CAMPAIGN STATISTICS:
      - Campaigns Run: ${recentCampaigns.length}
      - Messages Sent: ${totalSent}
      - Successful: ${totalSuccessful}
      - Failed: ${totalSent - totalSuccessful}
      - Success Rate: ${totalSent > 0 ? ((totalSuccessful/totalSent)*100).toFixed(2) : 0}%
      
      CONTACT DATABASE:
      - Total Contacts: ${stats.total}
      - Sent: ${stats.sent}
      - Pending: ${stats.pending}
      
      TEMPLATE USAGE:
      ${templates.map(t => `- ${t.name}: Used ${t.usageCount || 0} times`).join('\n')}
      
      ==========================
      Automated weekly report from WhatsApp Messenger Pro
    `;
    
    sendEmailNotification(subject, body);
    logActivity('Weekly Report', 'Weekly performance email sent successfully');
  } catch (error) {
    sendErrorNotification(error.toString(), 'sendWeeklyPerformanceReport');
  }
}

function setupDailyReport() {
  try {
    const triggers = ScriptApp.getProjectTriggers();
    triggers.forEach(trigger => {
      if (trigger.getHandlerFunction() === 'sendDailySummaryReport') {
        ScriptApp.deleteTrigger(trigger);
      }
    });
    
    ScriptApp.newTrigger('sendDailySummaryReport')
      .timeBased()
      .atHour(18)
      .everyDays(1)
      .create();
    
    sendEmailNotification('Daily Report Scheduled', 'Daily summary report has been scheduled for 6:00 PM every day.');
    return { success: true, message: 'Daily report scheduled for 6 PM' };
  } catch (error) {
    sendErrorNotification(error.toString(), 'setupDailyReport');
    return { success: false, message: error.toString() };
  }
}

function setupWeeklyReport() {
  try {
    const triggers = ScriptApp.getProjectTriggers();
    triggers.forEach(trigger => {
      if (trigger.getHandlerFunction() === 'sendWeeklyPerformanceReport') {
        ScriptApp.deleteTrigger(trigger);
      }
    });
    
    ScriptApp.newTrigger('sendWeeklyPerformanceReport')
      .timeBased()
      .onWeekDay(ScriptApp.WeekDay.MONDAY)
      .atHour(9)
      .create();
    
    sendEmailNotification('Weekly Report Scheduled', 'Weekly performance report has been scheduled for every Monday at 9:00 AM.');
    return { success: true, message: 'Weekly report scheduled for Monday 9 AM' };
  } catch (error) {
    sendErrorNotification(error.toString(), 'setupWeeklyReport');
    return { success: false, message: error.toString() };
  }
}

function sendTestEmail() {
  const subject = '✅ Test Email - WhatsApp Messenger Pro';
  const body = `
    TEST EMAIL
    ==========
    
    This is a test email to confirm that email notifications are working properly.
    
    Time: ${new Date().toLocaleString()}
    
    If you received this, the email system is configured correctly!
    
    You will receive notifications for:
    - Campaign starts and completions
    - Errors and warnings
    - Daily summaries (if scheduled)
    - Weekly performance reports (if scheduled)
    - Low contact alerts
    - Bulk operations
    
    Reply to this email if you need any assistance.
  `;
  
  return sendEmailNotification(subject, body);
}

function checkAndSendLowContactAlert() {
  const stats = getStats();
  const config = getConfig();
  const threshold = parseInt(config['Low Contact Threshold']) || 10;
  
  if (stats.total < threshold) {
    const subject = `⚠️ Low Contact Alert`;
    const body = `
      LOW CONTACT WARNING
      ===================
      
      Current Contacts: ${stats.total}
      Threshold: ${threshold}
      
      Please add more contacts to continue effective campaigns.
      Current pending messages: ${stats.pending}
    `;
    
    sendEmailNotification(subject, body);
    return { success: true, alertSent: true };
  }
  return { success: true, alertSent: false };
}

// ==================== GET CONFIGURATION ====================
function getConfig() {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(CONFIG_SHEET);
    if (!sheet) return {};
    
    const data = sheet.getDataRange().getValues();
    const config = {};
    
    for (let i = 1; i < data.length; i++) {
      config[data[i][0]] = data[i][1];
    }
    
    return config;
  } catch (error) {
    console.error('Error getting config:', error);
    return {};
  }
}

function updateConfig(setting, value) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(CONFIG_SHEET);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === setting) {
        sheet.getRange(i + 1, 2).setValue(value);
        break;
      }
    }
    
    logActivity('Config Update', `Updated ${setting} to ${value}`);
    return { success: true, message: 'Configuration updated' };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

// ==================== CRUD OPERATIONS ====================
function getAllContacts() {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) return [];
    
    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return [];
    
    const contacts = [];
    for (let i = 1; i < data.length; i++) {
      if (data[i][1] && data[i][2]) {
        contacts.push({
          id: data[i][0],
          companyName: data[i][1],
          phoneNumber: data[i][2],
          email: data[i][3] || '',
          city: data[i][4] || '',
          industry: data[i][5] || '',
          tags: data[i][6] || '',
          sentStatus: data[i][7] || 'Pending',
          lastSent: data[i][8] || ''
        });
      }
    }
    return contacts;
  } catch (error) {
    console.error('Error:', error);
    return [];
  }
}

function addContact(contact) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);
    
    const existingContacts = getAllContacts();
    const duplicate = existingContacts.find(c => c.phoneNumber === contact.phoneNumber);
    if (duplicate) {
      return { success: false, message: 'Duplicate phone number found!' };
    }
    
    const id = Utilities.getUuid();
    const lastRow = sheet.getLastRow() + 1;
    
    sheet.getRange(lastRow, 1, 1, 9).setValues([[
      id,
      contact.companyName,
      contact.phoneNumber,
      contact.email || '',
      contact.city || '',
      contact.industry || '',
      contact.tags || '',
      'Pending',
      ''
    ]]);
    
    logActivity('Add Contact', `Added ${contact.companyName}`, id);
    sendEmailNotification('Contact Added', `New contact added: ${contact.companyName}\nPhone: ${contact.phoneNumber}\nIndustry: ${contact.industry || 'N/A'}`);
    
    return { success: true, message: 'Contact added successfully', id: id };
  } catch (error) {
    sendErrorNotification(error.toString(), 'addContact');
    return { success: false, message: error.toString() };
  }
}

function bulkAddContacts(contacts) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);
    const existingContacts = getAllContacts();
    const existingPhones = new Set(existingContacts.map(c => c.phoneNumber));
    
    let added = 0;
    let duplicate = 0;
    
    for (const contact of contacts) {
      if (contact.companyName && contact.phoneNumber && !existingPhones.has(contact.phoneNumber)) {
        const lastRow = sheet.getLastRow() + 1;
        sheet.getRange(lastRow, 1, 1, 9).setValues([[
          Utilities.getUuid(),
          contact.companyName,
          contact.phoneNumber,
          contact.email || '',
          contact.city || '',
          contact.industry || '',
          contact.tags || '',
          'Pending',
          ''
        ]]);
        added++;
        existingPhones.add(contact.phoneNumber);
      } else if (contact.phoneNumber && existingPhones.has(contact.phoneNumber)) {
        duplicate++;
      }
    }
    
    logActivity('Bulk Import', `Added ${added} contacts, ${duplicate} duplicates skipped`);
    
    if (added > 0) {
      sendEmailNotification('Bulk Import Complete', `Added ${added} new contacts\nDuplicates skipped: ${duplicate}\nTotal contacts now: ${existingContacts.length + added}`);
    }
    
    return { success: true, message: `Added ${added} contacts. Duplicates skipped: ${duplicate}`, added: added };
  } catch (error) {
    sendErrorNotification(error.toString(), 'bulkAddContacts');
    return { success: false, message: error.toString() };
  }
}

function updateContact(contactId, updates) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === contactId) {
        if (updates.companyName) sheet.getRange(i + 1, 2).setValue(updates.companyName);
        if (updates.phoneNumber) sheet.getRange(i + 1, 3).setValue(updates.phoneNumber);
        if (updates.email) sheet.getRange(i + 1, 4).setValue(updates.email);
        if (updates.city) sheet.getRange(i + 1, 5).setValue(updates.city);
        if (updates.industry) sheet.getRange(i + 1, 6).setValue(updates.industry);
        if (updates.tags) sheet.getRange(i + 1, 7).setValue(updates.tags);
        break;
      }
    }
    
    logActivity('Update Contact', `Updated contact ${contactId}`);
    return { success: true, message: 'Contact updated' };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

function updateSentStatus(contactId, status, campaignId = null) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === contactId) {
        sheet.getRange(i + 1, 8).setValue(status);
        sheet.getRange(i + 1, 9).setValue(new Date().toISOString());
        logActivity('Status Update', `Contact marked as ${status}`, contactId);
        break;
      }
    }
    return { success: true, message: 'Status updated' };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

function deleteContact(contactId) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === contactId) {
        sheet.deleteRow(i + 1);
        logActivity('Delete Contact', `Deleted contact`, contactId);
        return { success: true, message: 'Contact deleted' };
      }
    }
    return { success: false, message: 'Contact not found' };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

function deleteAllContacts() {
  try {
    const stats = getStats();
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      sheet.deleteRows(2, lastRow - 1);
      logActivity('Delete All', 'All contacts deleted');
      sendEmailNotification('All Contacts Deleted', `${stats.total} contacts were deleted from the database.\nTime: ${new Date().toLocaleString()}`);
    }
    return { success: true, message: 'All contacts deleted' };
  } catch (error) {
    sendErrorNotification(error.toString(), 'deleteAllContacts');
    return { success: false, message: error.toString() };
  }
}

function resetAllToPending() {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      sheet.getRange(2, 8, lastRow - 1, 1).setValue('Pending');
      sheet.getRange(2, 9, lastRow - 1, 1).setValue('');
      logActivity('Reset All', 'All contacts reset to pending');
      sendEmailNotification('All Contacts Reset', 'All contacts have been reset to pending status.\nReady for new campaign.');
    }
    return { success: true, message: 'All contacts reset to pending' };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

// ==================== TEMPLATE MANAGEMENT ====================
function getAllTemplates() {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(TEMPLATES_SHEET);
    if (!sheet) return [];
    
    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return [];
    
    const templates = [];
    for (let i = 1; i < data.length; i++) {
      templates.push({
        id: data[i][0],
        name: data[i][1],
        content: data[i][2],
        createdDate: data[i][3],
        usageCount: data[i][4] || 0
      });
    }
    return templates;
  } catch (error) {
    return [];
  }
}

function saveTemplate(template) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(TEMPLATES_SHEET);
    const id = Utilities.getUuid();
    const lastRow = sheet.getLastRow() + 1;
    
    sheet.getRange(lastRow, 1, 1, 5).setValues([[
      id,
      template.name,
      template.content,
      new Date().toISOString(),
      0
    ]]);
    
    logActivity('Save Template', `Saved template: ${template.name}`);
    sendEmailNotification('New Template Created', `Template Name: ${template.name}\nCreated: ${new Date().toLocaleString()}`);
    
    return { success: true, message: 'Template saved', id: id };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

function updateTemplateUsage(templateId) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(TEMPLATES_SHEET);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === templateId) {
        const currentCount = parseInt(data[i][4]) || 0;
        sheet.getRange(i + 1, 5).setValue(currentCount + 1);
        break;
      }
    }
  } catch (error) {
    // Silent fail
  }
}

function deleteTemplate(templateId) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(TEMPLATES_SHEET);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === templateId) {
        sheet.deleteRow(i + 1);
        logActivity('Delete Template', `Deleted template`);
        return { success: true, message: 'Template deleted' };
      }
    }
    return { success: false, message: 'Template not found' };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

function getTemplateById(templateId) {
  try {
    const templates = getAllTemplates();
    return templates.find(t => t.id === templateId) || null;
  } catch (error) {
    return null;
  }
}

// ==================== CAMPAIGN MANAGEMENT ====================
function createCampaign(campaign) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(CAMPAIGNS_SHEET);
    const id = Utilities.getUuid();
    const lastRow = sheet.getLastRow() + 1;
    
    sheet.getRange(lastRow, 1, 1, 8).setValues([[
      id,
      campaign.name,
      campaign.templateId,
      new Date().toISOString(),
      campaign.totalSent || 0,
      campaign.successful || 0,
      campaign.failed || 0,
      campaign.status || 'Active'
    ]]);
    
    logActivity('Create Campaign', `Created campaign: ${campaign.name}`);
    return { success: true, message: 'Campaign created', id: id };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

function getAllCampaigns() {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(CAMPAIGNS_SHEET);
    if (!sheet) return [];
    
    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return [];
    
    const campaigns = [];
    for (let i = 1; i < data.length; i++) {
      campaigns.push({
        id: data[i][0],
        name: data[i][1],
        templateId: data[i][2],
        sentDate: data[i][3],
        totalSent: data[i][4],
        successful: data[i][5],
        failed: data[i][6],
        status: data[i][7]
      });
    }
    return campaigns;
  } catch (error) {
    return [];
  }
}

function updateCampaign(campaignId, updates) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(CAMPAIGNS_SHEET);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === campaignId) {
        if (updates.totalSent) sheet.getRange(i + 1, 5).setValue(updates.totalSent);
        if (updates.successful) sheet.getRange(i + 1, 6).setValue(updates.successful);
        if (updates.failed) sheet.getRange(i + 1, 7).setValue(updates.failed);
        if (updates.status) {
          sheet.getRange(i + 1, 8).setValue(updates.status);
          
          if (updates.status === 'Completed') {
            const campaign = {
              name: data[i][1],
              totalSent: updates.totalSent || data[i][4],
              successful: updates.successful || data[i][5],
              failed: updates.failed || data[i][6]
            };
            sendCampaignCompleteNotification(campaign.name, campaign.totalSent, campaign.successful, campaign.failed);
          }
        }
        break;
      }
    }
    return { success: true };
  } catch (error) {
    return { success: false };
  }
}

// ==================== WHATSAPP MESSAGE PREPARATION ====================
function prepareMessages(contactIds, templateId, campaignId = null) {
  try {
    const config = getConfig();
    const contacts = getAllContacts();
    const template = getTemplateById(templateId);
    
    if (!template) {
      sendErrorNotification('Template not found', `Template ID: ${templateId}`);
      return { success: false, message: 'Template not found' };
    }
    
    let targetContacts = contacts;
    if (contactIds && contactIds.length > 0) {
      targetContacts = contacts.filter(c => contactIds.includes(c.id));
    }
    
    const messages = [];
    const yourName = config['Your Name'] || 'Prashant Bajpai';
    const yourCompany = config['Your Company'] || 'Tech Solutions';
    const yourPhone = config['Your Phone'] || '+919026859943';
    
    for (const contact of targetContacts) {
      let personalizedMessage = template.content;
      
      const replacements = {
        '{company_name}': contact.companyName,
        '{company}': contact.companyName,
        '{name}': contact.companyName,
        '{city}': contact.city || '',
        '{industry}': contact.industry || '',
        '{email}': contact.email || '',
        '{your_name}': yourName,
        '{your_company}': yourCompany,
        '{your_phone}': yourPhone,
        '{date}': new Date().toLocaleDateString(),
        '{time}': new Date().toLocaleTimeString()
      };
      
      for (const [key, value] of Object.entries(replacements)) {
        personalizedMessage = personalizedMessage.replace(new RegExp(key, 'gi'), value);
      }
      
      let phoneNumber = contact.phoneNumber.replace(/\D/g, '');
      const defaultCountryCode = config['Default Country Code'] || '91';
      
      if (phoneNumber.length === 10) {
        phoneNumber = defaultCountryCode + phoneNumber;
      }
      
      messages.push({
        contactId: contact.id,
        companyName: contact.companyName,
        phoneNumber: phoneNumber,
        message: personalizedMessage
      });
    }
    
    updateTemplateUsage(templateId);
    
    let finalCampaignId = campaignId;
    if (!finalCampaignId && messages.length > 0) {
      const campaign = {
        name: `Campaign - ${template.name} - ${new Date().toLocaleDateString()}`,
        templateId: templateId,
        totalSent: messages.length,
        successful: 0,
        failed: 0,
        status: 'In Progress'
      };
      const result = createCampaign(campaign);
      if (result.success) {
        finalCampaignId = result.id;
        sendCampaignStartNotification(campaign.name, messages.length, template.name);
      }
    }
    
    logActivity('Prepare Messages', `Prepared ${messages.length} messages for sending`, null, finalCampaignId);
    
    return {
      success: true,
      messages: messages,
      campaignId: finalCampaignId,
      total: messages.length
    };
  } catch (error) {
    sendErrorNotification(error.toString(), 'prepareMessages');
    return { success: false, message: error.toString() };
  }
}

function updateCampaignProgress(campaignId, successful, failed) {
  try {
    const campaigns = getAllCampaigns();
    const campaign = campaigns.find(c => c.id === campaignId);
    if (campaign) {
      updateCampaign(campaignId, {
        successful: successful,
        failed: failed,
        totalSent: successful + failed
      });
    }
  } catch (error) {
    console.error('Error updating campaign progress:', error);
  }
}

// ==================== STATISTICS & REPORTS ====================
function getStats() {
  const contacts = getAllContacts();
  const total = contacts.length;
  const sent = contacts.filter(c => c.sentStatus === 'Sent').length;
  const pending = total - sent;
  
  const industryStats = {};
  contacts.forEach(c => {
    if (c.industry && c.industry.trim()) {
      industryStats[c.industry] = (industryStats[c.industry] || 0) + 1;
    }
  });
  
  const tagStats = {};
  contacts.forEach(c => {
    if (c.tags && c.tags.trim()) {
      const tags = c.tags.split(',').map(t => t.trim());
      tags.forEach(tag => {
        if (tag) tagStats[tag] = (tagStats[tag] || 0) + 1;
      });
    }
  });
  
  const cityStats = {};
  contacts.forEach(c => {
    if (c.city && c.city.trim()) {
      cityStats[c.city] = (cityStats[c.city] || 0) + 1;
    }
  });
  
  return { total, sent, pending, industryStats, tagStats, cityStats };
}

function exportToCSV() {
  try {
    const contacts = getAllContacts();
    const headers = ['ID', 'Company Name', 'Phone Number', 'Email', 'City', 'Industry', 'Tags', 'Sent Status', 'Last Sent'];
    const csvRows = [headers.join(',')];
    
    contacts.forEach(contact => {
      const row = [
        contact.id,
        `"${contact.companyName.replace(/"/g, '""')}"`,
        contact.phoneNumber,
        `"${(contact.email || '').replace(/"/g, '""')}"`,
        `"${(contact.city || '').replace(/"/g, '""')}"`,
        `"${(contact.industry || '').replace(/"/g, '""')}"`,
        `"${(contact.tags || '').replace(/"/g, '""')}"`,
        contact.sentStatus,
        contact.lastSent || ''
      ];
      csvRows.push(row.join(','));
    });
    
    return { success: true, csv: csvRows.join('\n') };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

function importFromCSV(csvData) {
  try {
    const lines = csvData.split('\n');
    if (lines.length < 2) return { success: false, message: 'No data found' };
    
    const contacts = [];
    
    for (let i = 1; i < lines.length; i++) {
      if (!lines[i].trim()) continue;
      
      let line = lines[i];
      let inQuote = false;
      let currentField = '';
      const fields = [];
      
      for (let char of line) {
        if (char === '"') {
          inQuote = !inQuote;
        } else if (char === ',' && !inQuote) {
          fields.push(currentField);
          currentField = '';
        } else {
          currentField += char;
        }
      }
      fields.push(currentField);
      
      if (fields.length >= 3 && fields[1] && fields[2]) {
        contacts.push({
          companyName: fields[1].replace(/^"|"$/g, ''),
          phoneNumber: fields[2].replace(/^"|"$/g, ''),
          email: fields[3] ? fields[3].replace(/^"|"$/g, '') : '',
          city: fields[4] ? fields[4].replace(/^"|"$/g, '') : '',
          industry: fields[5] ? fields[5].replace(/^"|"$/g, '') : '',
          tags: fields[6] ? fields[6].replace(/^"|"$/g, '') : ''
        });
      }
    }
    
    if (contacts.length === 0) {
      return { success: false, message: 'No valid contacts found in CSV' };
    }
    
    return bulkAddContacts(contacts);
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

// ==================== ACTIVITY LOGGING ====================
function logActivity(action, details, contactId = null, campaignId = null, emailSent = false) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(ACTIVITY_LOG_SHEET);
    if (!sheet) return;
    
    const lastRow = sheet.getLastRow() + 1;
    let userEmail = 'System';
    try {
      userEmail = Session.getActiveUser().getEmail() || 'Unknown User';
    } catch(e) {
      userEmail = 'Anonymous';
    }
    
    sheet.getRange(lastRow, 1, 1, 7).setValues([[
      new Date().toISOString(),
      action,
      userEmail,
      details,
      contactId || '',
      campaignId || '',
      emailSent ? 'Yes' : 'No'
    ]]);
  } catch (error) {
    // Silent fail for logging
  }
}

function getActivityLog(limit = 100) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(ACTIVITY_LOG_SHEET);
    if (!sheet) return [];
    
    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return [];
    
    const logs = [];
    const start = Math.max(1, data.length - limit);
    for (let i = start; i < data.length; i++) {
      logs.push({
        timestamp: data[i][0],
        action: data[i][1],
        user: data[i][2],
        details: data[i][3],
        contactId: data[i][4],
        campaignId: data[i][5],
        emailSent: data[i][6]
      });
    }
    return logs.reverse();
  } catch (error) {
    return [];
  }
}

function clearActivityLog() {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(ACTIVITY_LOG_SHEET);
    if (!sheet) return { success: false, message: 'Sheet not found' };
    
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      sheet.deleteRows(2, lastRow - 1);
    }
    
    logActivity('Clear Log', 'Activity log cleared');
    return { success: true, message: 'Activity log cleared' };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

// ==================== DASHBOARD DATA ====================
function getDashboardData() {
  const stats = getStats();
  const recentActivity = getActivityLog(20);
  const templates = getAllTemplates();
  const campaigns = getAllCampaigns();
  const config = getConfig();
  
  return {
    stats: stats,
    recentActivity: recentActivity,
    templates: templates,
    campaigns: campaigns,
    config: config,
    lastUpdated: new Date().toISOString()
  };
}

function getEmailStatus() {
  const triggers = ScriptApp.getProjectTriggers();
  const config = getConfig();
  
  return {
    hasDailyReport: triggers.some(t => t.getHandlerFunction() === 'sendDailySummaryReport'),
    hasWeeklyReport: triggers.some(t => t.getHandlerFunction() === 'sendWeeklyPerformanceReport'),
    adminEmail: config['Admin Email'] || ADMIN_EMAIL,
    sendNotifications: config['Send Email Notifications'] || 'Yes',
    lastUpdated: new Date().toISOString()
  };
}

function removeAllTriggers() {
  try {
    const triggers = ScriptApp.getProjectTriggers();
    triggers.forEach(trigger => {
      if (trigger.getHandlerFunction() === 'sendDailySummaryReport' ||
          trigger.getHandlerFunction() === 'sendWeeklyPerformanceReport') {
        ScriptApp.deleteTrigger(trigger);
      }
    });
    
    sendEmailNotification('Triggers Removed', 'All automated email triggers have been removed.');
    return { success: true, message: 'All triggers removed' };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

// ==================== HELPER FUNCTIONS ====================
function searchContacts(searchTerm) {
  const contacts = getAllContacts();
  if (!searchTerm) return contacts;
  
  const term = searchTerm.toLowerCase();
  return contacts.filter(c => 
    c.companyName.toLowerCase().includes(term) ||
    c.phoneNumber.includes(term) ||
    (c.email && c.email.toLowerCase().includes(term)) ||
    (c.city && c.city.toLowerCase().includes(term)) ||
    (c.industry && c.industry.toLowerCase().includes(term)) ||
    (c.tags && c.tags.toLowerCase().includes(term))
  );
}

function getContactsByTag(tag) {
  const contacts = getAllContacts();
  if (!tag) return contacts;
  
  return contacts.filter(c => 
    c.tags && c.tags.toLowerCase().includes(tag.toLowerCase())
  );
}

function getContactsByStatus(status) {
  const contacts = getAllContacts();
  return contacts.filter(c => c.sentStatus === status);
}

function getUniqueTags() {
  const contacts = getAllContacts();
  const tagsSet = new Set();
  
  contacts.forEach(c => {
    if (c.tags) {
      c.tags.split(',').forEach(tag => {
        const trimmed = tag.trim();
        if (trimmed) tagsSet.add(trimmed);
      });
    }
  });
  
  return Array.from(tagsSet);
}

function getUniqueIndustries() {
  const contacts = getAllContacts();
  const industriesSet = new Set();
  
  contacts.forEach(c => {
    if (c.industry && c.industry.trim()) {
      industriesSet.add(c.industry.trim());
    }
  });
  
  return Array.from(industriesSet);
}

function checkSpreadsheetAccess() {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    ss.getName();
    return { success: true, message: 'Access granted' };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}