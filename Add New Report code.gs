// ==========================================
// BODH Reporting Form - Apps Script Backend
// ==========================================

var MAIN_DRIVE_FOLDER_ID = '1Z6PKvQbNXo2RJ7DGZsCaWgoO1nzZiPgw';
var SHEET_ID = '1OvVqqDI5JwTMJA4svMKXUb2JuOMQUaPgH7Un-UMum14';
var SHEET_TAB_NAME = 'BODH Responses';
var NOTIFICATION_EMAIL = 'bodh@djjs.org';

// Serve the HTML form
function doGet(e) {
  var template = HtmlService.createTemplateFromFile('index');
  var p = (e && e.parameter) ? e.parameter : {};
  template.userEmail = p.email || '';

  var prefill = {
    editMode: p.editMode === '1',
    editLink: p.editLink || '',
    date: p.date || '',
    state: p.state || '',
    branch: p.branch || '',
    venue: p.venue || '',
    male: p.male || '',
    female: p.female || '',
    children: p.children || '',
    theme: p.theme || '',
    executingTeam: '',
    activities: '',
    photos: '',
    videos: '',
    pressRelease: '',
    appreciation: ''
  };

  // Load FULL existing row directly from BODH Responses when editMode=1
  if (prefill.editMode && prefill.editLink) {
    try {
      var ss = SpreadsheetApp.openById(SHEET_ID);
      var sh = ss.getSheetByName(SHEET_TAB_NAME);
      if (sh) {
        var vals = sh.getDataRange().getDisplayValues();
        var headers = vals[0].map(function(h) { return String(h || '').trim(); });
        var targetUrl = String(prefill.editLink).trim();
        for (var r = 1; r < vals.length; r++) {
          if (String(vals[r][45] || '').trim() === targetUrl) {
            for (var c = 0; c < headers.length; c++) {
              var h = headers[c];
              var v = String(vals[r][c] || '').trim();
              if (!v) continue;
              if (h.indexOf('कार्यकारी टीम') > -1 || h.indexOf('Executing Team') > -1) prefill.executingTeam = v;
              else if (h.indexOf('संचालित गतिविधियाँ') > -1) prefill.activities = v;
              else if (h.indexOf('फोटोज़') > -1 || h.indexOf('फोटोज़') > -1 || h.indexOf('Photos') > -1 || h.indexOf('Photographs') > -1) prefill.photos = v;
              else if (h.indexOf('वीडियो') > -1 || h.indexOf('Videos') > -1) prefill.videos = v;
              else if (h.indexOf('प्रैस विज्ञप्ति') > -1 || h.indexOf('Press Release') > -1 || h.indexOf('Press Coverage') > -1) prefill.pressRelease = v;
              else if (h.indexOf('प्रशंसा पत्र') > -1 || h.indexOf('Appreciation Letter') > -1) prefill.appreciation = v;
              else if (h.indexOf('आयोजक / Organizer') > -1) prefill.organizer = v;
              else if (h.indexOf('भागीदार / प्रायोजक') > -1) prefill.partner = v;
              else if (h.indexOf('कोई विशेष जानकारी') > -1) prefill.observation = v;
              else if (h.indexOf('प्रचार माध्यम') > -1) prefill.publicity = v;
              else if (h.indexOf('ज्ञान दीक्षा') > -1) prefill.initiatedCount = v;
              else if (h.indexOf('फीडबैक') > -1) prefill.feedback = v;
            }
            break;
          }
        }
      }
    } catch (err) {
      console.error('prefill load error:', err);
    }
  }

  template.prefillJson = JSON.stringify(prefill);
  return template.evaluate()
      .setTitle('BODH Event Reporting Form')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// ==========================================
// Helper: Get or Create a subfolder by name
// ==========================================
function getOrCreateFolder(parentFolder, folderName) {
  var folders = parentFolder.getFoldersByName(folderName);
  if (folders.hasNext()) {
    return folders.next();
  }
  return parentFolder.createFolder(folderName);
}

// ==========================================
// Auto Folder & Doc Creation
// ==========================================
// ----------------------------------------------------------------------
// DYNAMIC FOLDER CREATION
// ----------------------------------------------------------------------

function getPathToDateFolder(formData) {
  var state = formData.state; var branch = formData.branch; var dateStr = formData.date;
  if (!state || !branch || !dateStr) throw new Error('State, Branch, and Date are required.');

  var d = new Date(dateStr + 'T00:00:00'); var year = d.getFullYear().toString();
  var fullMonths = ['January','February','March','April','May','June','July','August','September','October','November','December'];
  var shortMonths = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];

  var monthName = fullMonths[d.getMonth()];
  var day = d.getDate();
  var dayStr = (day < 10 ? '0' : '') + day;
  
  var baseName = dayStr + '-' + shortMonths[d.getMonth()] + '-' + year;
  var safeVenue = formData.venue ? formData.venue.trim().replace(/[\\/:*?"<>|]/g, '') : 'NoVenue';

  var mainDrive = DriveApp.getFolderById(MAIN_DRIVE_FOLDER_ID);
  var eventsFolder = getOrCreateFolder(mainDrive, '2 - Events Reports - Year Wise');
  var stateFolder = getOrCreateFolder(eventsFolder, state);
  var branchFolder = getOrCreateFolder(stateFolder, branch);
  var yearFolder = getOrCreateFolder(branchFolder, year);
  var monthFolder = getOrCreateFolder(yearFolder, monthName);
  
  // Smart Venue Collision + Auto-Numbering Logic
  function resolveAvailableFolder(candidateBaseName) {
    var iter = monthFolder.getFoldersByName(candidateBaseName);
    if (!iter.hasNext()) {
      var created = monthFolder.createFolder(candidateBaseName);
      created.setDescription(safeVenue);
      return created;
    }
    var f = iter.next();
    var dsc = String(f.getDescription() || '').trim();
    if (!dsc) {
      f.setDescription(safeVenue);
      return f;
    }
    if (dsc === safeVenue) {
      return f; // Active unsubmitted session for this venue
    }
    if (dsc === safeVenue + ' [SUBMITTED]') {
      // Already submitted for this date + venue -> find/create (2), (3), ...
      var num = 2;
      while (num < 100) {
        var nextName = candidateBaseName + ' (' + num + ')';
        var nextIter = monthFolder.getFoldersByName(nextName);
        if (!nextIter.hasNext()) {
          var nf = monthFolder.createFolder(nextName);
          nf.setDescription(safeVenue);
          return nf;
        }
        var existingNext = nextIter.next();
        var nextDsc = String(existingNext.getDescription() || '').trim();
        if (!nextDsc || nextDsc === safeVenue) {
          if (!nextDsc) existingNext.setDescription(safeVenue);
          return existingNext;
        }
        num++;
      }
    }
    return null; // Belongs to a different venue
  }

  var targetFolder = resolveAvailableFolder(baseName);
  if (!targetFolder) {
    // Belongs to a different venue -> use date + venue (and auto-number if needed)
    var suffixedName = baseName + ' ' + safeVenue;
    targetFolder = resolveAvailableFolder(suffixedName);
    if (!targetFolder) {
      targetFolder = getOrCreateFolder(monthFolder, suffixedName);
      targetFolder.setDescription(safeVenue);
    }
  }
  
  return targetFolder;
}

// Called real-time when user clicks "Yes" for a specific media type
function createSpecificMediaFolder(formData, typeName) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000); // Prevent duplicate folders from concurrent clicks
    var dateFolder = getPathToDateFolder(formData);
    var rawFolder = getOrCreateFolder(dateFolder, 'Raw');
    var specificFolder = getOrCreateFolder(rawFolder, typeName);
    return { success: true, url: specificFolder.getUrl() };
  } catch (e) {
    return { error: e.message };
  } finally {
    lock.releaseLock();
  }
}

// Called during final submit to ensure core structure and docs exist
function finalizeFolderStructure(formData) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    var dateFolder = getPathToDateFolder(formData);
    
    var rawFolder = getOrCreateFolder(dateFolder, 'Raw');
    
    // Create Thumbnail under Photos if Photos folder exists
    var photosIter = rawFolder.getFoldersByName('Photos');
    if (photosIter.hasNext()) {
      getOrCreateFolder(photosIter.next(), 'Thumbnail');
    }
    
    getOrCreateFolder(dateFolder, 'Selected');
    var selectedEditedFolder = getOrCreateFolder(dateFolder, 'Selected (Edited)');
    getOrCreateFolder(selectedEditedFolder, 'Edited Thumbnail');

    var docNames = ['Writing', 'Editing', 'Proofreading', 'Crosscheck'];
    var existingFiles = dateFolder.getFilesByType(MimeType.GOOGLE_DOCS);
    var foundDocs = {};
    while (existingFiles.hasNext()) foundDocs[existingFiles.next().getName()] = true;
    
    for (var i = 0; i < docNames.length; i++) {
      if (!foundDocs[docNames[i]]) {
        var newDoc = DocumentApp.create(docNames[i]);
        DriveApp.getFileById(newDoc.getId()).moveTo(dateFolder);
      }
    }
    // Mark folder as submitted so subsequent reports on same date + venue get (2), (3), etc.
    var curDesc = String(dateFolder.getDescription() || '').trim();
    if (curDesc.indexOf('[SUBMITTED]') === -1) {
      dateFolder.setDescription((curDesc ? curDesc + ' ' : '') + '[SUBMITTED]');
    }
    return dateFolder.getUrl();
  } catch (e) {
    console.error(e);
    return '';
  } finally {
    lock.releaseLock();
  }
}

// Called real-time when user changes from "Yes" to "No"
function deleteSpecificMediaFolder(formData, typeName) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var dateFolder = getPathToDateFolder(formData);
    if (!dateFolder) return { success: true };
    var rawIter = dateFolder.getFoldersByName('Raw');
    if (!rawIter.hasNext()) return { success: true };
    var rawFolder = rawIter.next();
    
    var specIter = rawFolder.getFoldersByName(typeName);
    if (specIter.hasNext()) {
      specIter.next().setTrashed(true);
    }
    return { success: true };
  } catch (e) {
    return { error: e.message };
  } finally {
    lock.releaseLock();
  }
}

// ==========================================
// Submit Report -> Append to Google Sheet
// ==========================================
function submitReport(formData) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);

    // Beneficiaries validation: Total must be > 0 (blank individual fields default to 0)
    var m = parseInt(formData.male, 10) || 0;
    var f = parseInt(formData.female, 10) || 0;
    var c = parseInt(formData.children, 10) || 0;
    if ((m + f + c) <= 0) {
      lock.releaseLock();
      return { error: "Beneficiary count cannot be 0. Please enter at least 1 participant under Male, Female, or Children." };
    }
    
    var isEditMode = !!formData.editMode && !!formData.editLink;
    var folderLink = '';

    if (isEditMode) {
      // Reuse existing Drive folder link — no re-upload or duplicate folder creation needed
      folderLink = formData.editLink;
    } else {
      // Check file limits before creating core structure or writing to sheet
      var dateFolderForCheck = getPathToDateFolder(formData);
      
      var rawIter = dateFolderForCheck.getFoldersByName('Raw');
      var rawFolder = rawIter.hasNext() ? rawIter.next() : null;
      
      var limitErrors = [];
      
      function checkLimit(fName, min, isSelected) {
         var count = 0;
         var zipFiles = [];
         if (rawFolder) {
           var iter = rawFolder.getFoldersByName(fName);
           if (iter.hasNext()) {
              var mediaFolder = iter.next();
              // Count files
              var files = mediaFolder.getFiles();
              while(files.hasNext()) {
                var f = files.next();
                var fNameLower = String(f.getName() || '').toLowerCase();
                var fMime = String(f.getMimeType() || '').toLowerCase();
                var isArchive = /\.(zip|rar|7z|tar|gz)$/i.test(fNameLower) || fMime.indexOf('zip') > -1 || fMime.indexOf('rar') > -1 || fMime.indexOf('7z') > -1;
                if (isArchive) {
                  zipFiles.push(f.getName());
                } else {
                  count++;
                }
              }
              // Count subfolders
              var folders = mediaFolder.getFolders();
              while(folders.hasNext()) { folders.next(); count++; }
           }
         }
         if (zipFiles.length > 0) {
           limitErrors.push(fName + ": ZIP/archive files are not allowed (" + zipFiles.join(', ') + "). Please remove the ZIP file and upload individual files only.");
         }
         if (isSelected === 'Yes') {
           if (count < min) limitErrors.push(fName + ": You must upload at least " + min + " file(s) or folder(s).");
         }
      }
      
      checkLimit('Photos', 1, formData.photos);
      checkLimit('Videos', 0, formData.videos);
      checkLimit('Press Release', 0, formData.pressRelease);
      checkLimit('Appreciation', 0, formData.appreciation);
      
      if (limitErrors.length > 0) {
        lock.releaseLock();
        return { error: "FILE_LIMIT_ERROR", messages: limitErrors.join('\n') };
      }

      // 1. Finalize Folder Structure silently
      folderLink = finalizeFolderStructure(formData);
    }

    // 2. Save to Sheet
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sheet = ss.getSheetByName(SHEET_TAB_NAME);
    if (!sheet) throw new Error('Sheet tab "' + SHEET_TAB_NAME + '" not found.');

    var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

    // Read email passed from frontend and remove any JSON stringify quotes
    var autoEmail = '';
    if (formData.email) {
      autoEmail = formData.email.replace(/^"|"$/g, '');
    }

    // Format time range
    var timeString = formatTimeRange(formData.timeFrom, formData.timeTo);

    // Build list of dates (supports multi-day events from Date From to Date To)
    var datesList = [];
    if (formData.date) {
      var startD = new Date(formData.date + 'T00:00:00');
      var endD = formData.dateTo ? new Date(formData.dateTo + 'T00:00:00') : startD;
      if (isNaN(endD.getTime()) || endD < startD) endD = startD;
      var curD = new Date(startD.getTime());
      var guard = 0;
      while (curD <= endD && guard < 60) {
        var yy = curD.getFullYear();
        var mm = String(curD.getMonth() + 1);
        if (mm.length < 2) mm = '0' + mm;
        var dd = String(curD.getDate());
        if (dd.length < 2) dd = '0' + dd;
        datesList.push(yy + '-' + mm + '-' + dd);
        curD.setDate(curD.getDate() + 1);
        guard++;
      }
    }
    if (datesList.length === 0) datesList.push(formData.date || '');

    for (var dIdx = 0; dIdx < datesList.length; dIdx++) {
      var currentDateStr = datesList[dIdx];
      var rowData = [];
      for (var i = 0; i < headers.length; i++) {
        var h = headers[i].toString().trim();

        if (h === 'Timestamp') {
          rowData.push(new Date());
        }
        else if (h === 'Email Address') {
          rowData.push(autoEmail);
        }
        else if (h.indexOf('कार्यकारी टीम') > -1 || h.indexOf('Executing Team') > -1) {
          rowData.push(formData.executingTeam || '');
        }
        else if (h === 'राज्य | State') {
          rowData.push(formData.state || '');
        }
        // Match the correct state-specific branch column (handles optional "(IN)", case, and extra spaces)
        else if (h.indexOf('शाखा | Branch') > -1) {
          var stClean = String(formData.state || '').replace(/\s*\(IN\)\s*/i, '').trim().toLowerCase();
          var hClean = h.toLowerCase();
          if (h.indexOf('(' + formData.state + ')') > -1 || (stClean && hClean.indexOf('(' + stClean) > -1) || (stClean.indexOf('chhattisgarh') > -1 && hClean.indexOf('chhat') > -1)) {
            rowData.push(formData.branch || '');
          } else {
            rowData.push('');
          }
        }
        else if (h.indexOf('स्थान | Venue') > -1) {
          rowData.push(formData.venue || '');
        }
        else if (h.indexOf('विषय / थीम') > -1) {
          rowData.push(formData.theme || '');
        }
        else if (h.indexOf('दिनांक / Date') > -1) {
          rowData.push(currentDateStr);
        }
      else if (h.indexOf('समय / Timings') > -1) {
        rowData.push(timeString || '');
      }
      else if (h.indexOf('पुरुष / Male') > -1) {
        rowData.push(m);
      }
      else if (h.indexOf('महिलाएं / Female') > -1) {
        rowData.push(f);
      }
      else if (h.indexOf('बच्चे') > -1) {
        rowData.push(c);
      }
      else if (h.indexOf('आयोजक / Organizer') > -1) {
        rowData.push(formData.organizer || '');
      }
      else if (h.indexOf('भागीदार / प्रायोजक') > -1) {
        rowData.push(formData.partner || '');
      }
      else if (h.indexOf('अतिथि / वक्ता') > -1) {
        rowData.push(''); // Left blank since we mapped to Name
      }
      else if (h === 'नाम | Name') {
        rowData.push(formData.guestName || '');
      }
      else if (h.indexOf('पद / Designation') > -1) {
        rowData.push(formData.guestDesignation || '');
      }
      else if (h.indexOf('सहयोगी संगठन') > -1) {
        rowData.push(formData.guestOrg || '');
      }
      else if (h.indexOf('संचालित गतिविधियाँ') > -1) {
        rowData.push(formData.activities || '');
      }
      else if (h.indexOf('कोई विशेष जानकारी') > -1) {
        rowData.push(formData.observation || '');
      }
      else if (h.indexOf('फोटोज़') > -1 || h.indexOf('फोटोज़') > -1 || h.indexOf('Photos') > -1 || h.indexOf('Photographs') > -1) {
        rowData.push(formData.photos || '');
      }
      else if (h.indexOf('वीडियो') > -1 || h.indexOf('Videos') > -1) {
        rowData.push(formData.videos || '');
      }
      else if (h.indexOf('प्रैस विज्ञप्ति') > -1 || h.indexOf('Press Release') > -1 || h.indexOf('Press Coverage') > -1) {
        rowData.push(formData.pressRelease || '');
      }
      else if (h.indexOf('प्रशंसा पत्र') > -1 || h.indexOf('Appreciation Letter') > -1) {
        rowData.push(formData.appreciation || '');
      }
      else if (h.indexOf('प्रचार माध्यम') > -1) {
        rowData.push(formData.publicity || '');
      }
      else if (h.indexOf('ज्ञान दीक्षा') > -1) {
        rowData.push(formData.initiatedCount || '');
      }
      else if (h.indexOf('फीडबैक') > -1) {
        rowData.push(formData.feedback || '');
      }
      else if (h === 'Link') {
        rowData.push(folderLink || '');
      }
      else {
        rowData.push('');
      }
    }

      if (isEditMode && dIdx === 0) {
        // Update the existing row in place instead of creating a duplicate
        var allVals = sheet.getDataRange().getDisplayValues();
        var updatedRow = -1;
        for (var rr = 1; rr < allVals.length; rr++) {
          if (String(allVals[rr][45] || '').trim() === String(folderLink).trim()) {
            updatedRow = rr + 1;
            break;
          }
        }
        if (updatedRow > 0) {
          sheet.getRange(updatedRow, 1, 1, rowData.length).setValues([rowData]);
        } else {
          sheet.appendRow(rowData);
        }
      } else {
        sheet.appendRow(rowData);
      }
    }

    // 3. Send Email Notification to Bodh Mail ID
    try {
      sendReportNotificationEmail(formData, folderLink, autoEmail, timeString);
    } catch(mailErr) {
      console.error('Email notification failed: ' + mailErr.toString());
      // Keep going so submission succeeds even if email fails
    }

    return { success: true };
  } catch(e) {
    return { error: e.message };
  } finally {
    lock.releaseLock();
  }
}

function sendReportNotificationEmail(formData, folderLink, userEmail, timeString) {
  if (!NOTIFICATION_EMAIL) return;

  var branch = formData.branch || 'Unknown Branch';
  var state = formData.state || 'Unknown State';
  var date = formData.date || 'N/A';
  var theme = formData.theme || 'BODH Event';
  var venue = formData.venue || 'N/A';
  var executingTeam = formData.executingTeam || 'N/A';
  var male = formData.male || 0;
  var female = formData.female || 0;
  var children = formData.children || 0;
  var totalBeneficiaries = (parseInt(male, 10) || 0) + (parseInt(female, 10) || 0) + (parseInt(children, 10) || 0);
  var activities = formData.activities || 'None specified';
  var guestName = formData.guestName || 'None';
  var guestDesig = formData.guestDesignation ? ' (' + formData.guestDesignation + ')' : '';

  var subject = '🚀 New BODH Event Report: ' + branch + ' (' + state + ') - ' + date;

  var htmlBody = 
    '<div style="font-family: Arial, sans-serif; max-width: 650px; margin: 0 auto; background: #ffffff; border: 1px solid #e2e8f0; border-radius: 12px; overflow: hidden; box-shadow: 0 4px 12px rgba(0,0,0,0.08);">' +
      '<div style="background: linear-gradient(135deg, #FF6B35 0%, #1a1a5e 100%); color: #ffffff; padding: 22px 26px; text-align: center;">' +
        '<h2 style="margin: 0; font-size: 20px; font-weight: 700; letter-spacing: 0.5px;">BODH Event Reporting Portal</h2>' +
        '<p style="margin: 6px 0 0; font-size: 13px; opacity: 0.9;">New Report Submission Recorded</p>' +
      '</div>' +
      '<div style="padding: 24px 28px;">' +
        '<p style="font-size: 14px; color: #334155; margin-top: 0;">Hari Om, a new event report has just been submitted through the BODH Reporting Form.</p>' +
        '<table style="width: 100%; border-collapse: collapse; margin: 18px 0; font-size: 13.5px;">' +
          '<tr style="background: #f8fafc; border-bottom: 1px solid #e2e8f0;"><td style="padding: 10px 14px; font-weight: bold; color: #475569; width: 35%;">Branch & State:</td><td style="padding: 10px 14px; color: #0f172a; font-weight: 600;">' + branch + ' (' + state + ')</td></tr>' +
          '<tr style="border-bottom: 1px solid #e2e8f0;"><td style="padding: 10px 14px; font-weight: bold; color: #475569;">Event Date:</td><td style="padding: 10px 14px; color: #0f172a;">' + date + (timeString ? ' (' + timeString + ')' : '') + '</td></tr>' +
          '<tr style="background: #f8fafc; border-bottom: 1px solid #e2e8f0;"><td style="padding: 10px 14px; font-weight: bold; color: #475569;">Venue / Location:</td><td style="padding: 10px 14px; color: #0f172a;">' + venue + '</td></tr>' +
          '<tr style="border-bottom: 1px solid #e2e8f0;"><td style="padding: 10px 14px; font-weight: bold; color: #475569;">Theme / Subject:</td><td style="padding: 10px 14px; color: #0f172a;">' + theme + '</td></tr>' +
          '<tr style="background: #f8fafc; border-bottom: 1px solid #e2e8f0;"><td style="padding: 10px 14px; font-weight: bold; color: #475569;">Executing Team:</td><td style="padding: 10px 14px; color: #0f172a;">' + executingTeam + '</td></tr>' +
          '<tr style="border-bottom: 1px solid #e2e8f0;"><td style="padding: 10px 14px; font-weight: bold; color: #475569;">Beneficiaries:</td><td style="padding: 10px 14px; color: #0f172a;"><b>' + totalBeneficiaries + ' Total</b> (Male: ' + male + ', Female: ' + female + ', Children: ' + children + ')</td></tr>' +
          '<tr style="background: #f8fafc; border-bottom: 1px solid #e2e8f0;"><td style="padding: 10px 14px; font-weight: bold; color: #475569;">Activities Conducted:</td><td style="padding: 10px 14px; color: #0f172a;">' + activities + '</td></tr>' +
          '<tr style="border-bottom: 1px solid #e2e8f0;"><td style="padding: 10px 14px; font-weight: bold; color: #475569;">Special Guest:</td><td style="padding: 10px 14px; color: #0f172a;">' + guestName + guestDesig + '</td></tr>' +
          '<tr style="background: #f8fafc;"><td style="padding: 10px 14px; font-weight: bold; color: #475569;">Submitted By:</td><td style="padding: 10px 14px; color: #0f172a;">' + (userEmail || 'N/A') + '</td></tr>' +
        '</table>' +
        (folderLink ? 
          '<div style="text-align: center; margin: 26px 0 10px;">' +
            '<a href="' + folderLink + '" target="_blank" style="display: inline-block; background: #FF6B35; color: #ffffff; text-decoration: none; padding: 12px 24px; border-radius: 8px; font-weight: bold; font-size: 14px; box-shadow: 0 4px 10px rgba(255,107,53,0.3);">' +
              '📂 View Drive Event Folder' +
            '</a>' +
          '</div>' : '') +
      '</div>' +
      '<div style="background: #f1f5f9; padding: 12px; text-align: center; font-size: 11.5px; color: #64748b; border-top: 1px solid #e2e8f0;">' +
        'This is an automated notification from BODH Event Reporting System.' +
      '</div>' +
    '</div>';

  MailApp.sendEmail({
    to: NOTIFICATION_EMAIL,
    subject: subject,
    htmlBody: htmlBody
  });
}

function formatTimeRange(start, end) {
  if (!start && !end) return '';
  function toAmPm(time24) {
    if (!time24) return '';
    var parts = time24.split(':');
    var h = parseInt(parts[0], 10);
    var m = parts[1];
    var ampm = h >= 12 ? 'pm' : 'am';
    h = h % 12;
    h = h ? h : 12;
    return h + ':' + m + ' ' + ampm;
  }
  var s = toAmPm(start);
  var e = toAmPm(end);
  if (s && e) return s + ' to ' + e;
  return s || e;
}
