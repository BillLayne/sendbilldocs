const APP_CONFIG = Object.freeze({
  agencyName: 'Bill Layne Insurance Agency',
  officePhone: '(336) 835-1993',
  officeWebsite: 'https://www.billlayneinsurance.com',
  emailLogoUrl: 'https://www.sendbilldocs.com/assets/bill-layne-logo.png',
  emailHeroImageUrl: 'https://www.sendbilldocs.com/assets/email-hero-2026.jpg',
  defaultTimeZone: 'America/New_York',
  maxEmailAttachmentBytes: 18 * 1024 * 1024,
  maxSingleAttachmentBytes: 7 * 1024 * 1024
});

function doGet(e) {
  const payload = {
    ok: true,
    app: 'sendbilldocs',
    version: '2026-04-01',
    timestamp: new Date().toISOString()
  };

  const callback = e && e.parameter ? e.parameter.callback : '';
  if (callback) {
    return ContentService
      .createTextOutput(callback + '(' + JSON.stringify(payload) + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }

  return jsonResponse_(payload);
}

function doPost(e) {
  try {
    const runtime = getRuntimeConfig_();
    const submission = normalizeSubmission_(parseRequestBody_(e));
    const folder = createSubmissionFolder_(runtime.rootFolder, submission);
    const savedFiles = saveFiles_(folder, submission.files);

    const officeEmail = sendOfficeNotification_(runtime, submission, folder, savedFiles);
    const customerEmail = sendCustomerConfirmation_(runtime, submission, folder, savedFiles);

    return jsonResponse_({
      ok: true,
      confirmationNumber: submission.confirmationNumber,
      driveFolderUrl: folder.getUrl(),
      fileCount: savedFiles.length,
      officeEmailSent: officeEmail.sent,
      customerEmailSent: customerEmail.sent
    });
  } catch (error) {
    console.error('SendBillDocs backend failure: ' + (error && error.stack ? error.stack : error));
    return jsonResponse_({
      ok: false,
      error: error && error.message ? error.message : String(error)
    });
  }
}

function parseRequestBody_(e) {
  const contents = e && e.postData && e.postData.contents ? e.postData.contents : '';
  if (!contents) {
    throw new Error('Missing POST body.');
  }

  try {
    return JSON.parse(contents);
  } catch (error) {
    throw new Error('Could not parse JSON payload.');
  }
}

function normalizeSubmission_(payload) {
  if (!payload || typeof payload !== 'object') {
    throw new Error('Payload must be an object.');
  }

  const files = Array.isArray(payload.files) ? payload.files : [];
  if (!files.length) {
    throw new Error('At least one file is required.');
  }

  const submission = {
    name: cleanText_(payload.name) || 'Unknown Customer',
    email: cleanText_(payload.email),
    phone: cleanText_(payload.phone),
    docType: cleanText_(payload.docType) || 'Unspecified',
    notes: cleanText_(payload.notes),
    confirmationNumber: cleanText_(payload.confirmationNumber) || generateFallbackConfirmation_(),
    timestamp: cleanText_(payload.timestamp) || new Date().toISOString(),
    files: []
  };

  if (!submission.email) {
    throw new Error('Customer email address is required.');
  }

  submission.files = files.map(function(file, index) {
    if (!file || !file.data) {
      throw new Error('File #' + (index + 1) + ' is missing base64 data.');
    }

    const fileName = sanitizeFileName_(cleanText_(file.name) || ('upload-' + (index + 1)));
    const mimeType = inferMimeType_(cleanText_(file.type), fileName);
    const byteSize = Number(file.size) > 0 ? Number(file.size) : estimateByteSize_(file.data);

    return {
      name: fileName,
      mimeType: mimeType,
      sizeBytes: byteSize,
      base64Data: String(file.data)
    };
  });

  return submission;
}

function getRuntimeConfig_() {
  const props = PropertiesService.getScriptProperties();
  const rootFolderId = cleanText_(props.getProperty('UPLOADS_ROOT_FOLDER_ID'));
  if (!rootFolderId) {
    throw new Error('Missing script property: UPLOADS_ROOT_FOLDER_ID');
  }

  const officeEmails = String(props.getProperty('OFFICE_EMAILS') || 'docs@billlayneinsurance.com')
    .split(',')
    .map(function(value) { return cleanText_(value); })
    .filter(Boolean);

  if (!officeEmails.length) {
    throw new Error('Missing script property: OFFICE_EMAILS');
  }

  return {
    rootFolder: DriveApp.getFolderById(rootFolderId),
    officeEmails: officeEmails,
    fromName: cleanText_(props.getProperty('FROM_NAME')) || APP_CONFIG.agencyName,
    customerReplyTo: cleanText_(props.getProperty('CUSTOMER_REPLY_TO')) || officeEmails[0],
    timeZone: cleanText_(props.getProperty('TIMEZONE')) || Session.getScriptTimeZone() || APP_CONFIG.defaultTimeZone
  };
}

function createSubmissionFolder_(rootFolder, submission) {
  const submissionDate = new Date(submission.timestamp);
  const safeDate = isNaN(submissionDate.getTime()) ? new Date() : submissionDate;
  const yearMonth = Utilities.formatDate(safeDate, APP_CONFIG.defaultTimeZone, 'yyyy-MM');
  const day = Utilities.formatDate(safeDate, APP_CONFIG.defaultTimeZone, 'yyyy-MM-dd');

  const monthFolder = findOrCreateFolder_(rootFolder, yearMonth);
  const dayFolder = findOrCreateFolder_(monthFolder, day);

  const folderName = [
    submission.confirmationNumber,
    sanitizeFileName_(submission.name).replace(/\.[^.]+$/, '')
  ].join(' - ');

  return dayFolder.createFolder(folderName);
}

function saveFiles_(folder, files) {
  return files.map(function(file) {
    const bytes = Utilities.base64Decode(file.base64Data);
    const blob = Utilities.newBlob(bytes, file.mimeType, file.name);
    const driveFile = folder.createFile(blob);

    return {
      name: file.name,
      mimeType: file.mimeType,
      sizeBytes: file.sizeBytes || bytes.length,
      blob: blob,
      driveFile: driveFile,
      url: driveFile.getUrl()
    };
  });
}

function sendOfficeNotification_(runtime, submission, folder, savedFiles) {
  const attachmentPlan = buildAttachmentPlan_(savedFiles);
  const subject = '[SendBillDocs] ' + submission.docType + ' from ' + submission.name + ' (' + submission.confirmationNumber + ')';
  const htmlBody = buildOfficeHtmlBody_(runtime, submission, folder, savedFiles, attachmentPlan.skipped);
  const plainBody = buildOfficePlainBody_(submission, folder, savedFiles, attachmentPlan.skipped);

  MailApp.sendEmail({
    to: runtime.officeEmails[0],
    cc: runtime.officeEmails.slice(1).join(','),
    subject: subject,
    name: runtime.fromName,
    replyTo: submission.email,
    htmlBody: htmlBody,
    body: plainBody,
    attachments: attachmentPlan.attachments
  });

  return { sent: true };
}

function sendCustomerConfirmation_(runtime, submission, folder, savedFiles) {
  var subject = buildCustomerSubject_(submission);
  var htmlBody = buildCustomerHtmlBody_(runtime, submission, savedFiles);
  var plainBody = buildCustomerPlainBody_(runtime, submission, savedFiles);

  MailApp.sendEmail({
    to: submission.email,
    subject: subject,
    name: runtime.fromName,
    replyTo: runtime.customerReplyTo,
    htmlBody: htmlBody,
    body: plainBody
  });

  return { sent: true };
}

function buildAttachmentPlan_(savedFiles) {
  let runningBytes = 0;
  const attachments = [];
  const skipped = [];

  savedFiles.forEach(function(file) {
    const tooLargeForSingleAttachment = file.sizeBytes > APP_CONFIG.maxSingleAttachmentBytes;
    const tooLargeForRunningTotal = runningBytes + file.sizeBytes > APP_CONFIG.maxEmailAttachmentBytes;

    if (tooLargeForSingleAttachment || tooLargeForRunningTotal) {
      skipped.push(file);
      return;
    }

    attachments.push(file.blob.copyBlob().setName(file.name));
    runningBytes += file.sizeBytes;
  });

  return {
    attachments: attachments,
    skipped: skipped
  };
}

function buildOfficeHtmlBody_(runtime, submission, folder, savedFiles, skippedFiles) {
  const fileItems = savedFiles.map(function(file) {
    return '<li><a href="' + htmlEscape_(file.url) + '">' + htmlEscape_(file.name) + '</a> (' + htmlEscape_(formatFileSize_(file.sizeBytes)) + ')</li>';
  }).join('');

  const skippedNote = skippedFiles.length
    ? '<p><strong>Note:</strong> ' + skippedFiles.length + ' file(s) were too large to attach to the email, but all uploads are saved in Drive.</p>'
    : '';

  return [
    '<div style="font-family:Arial,sans-serif;color:#1f2937;line-height:1.6;">',
    '<h2 style="margin:0 0 12px;">New SendBillDocs Upload</h2>',
    '<p><strong>Confirmation #:</strong> ' + htmlEscape_(submission.confirmationNumber) + '<br>',
    '<strong>Name:</strong> ' + htmlEscape_(submission.name) + '<br>',
    '<strong>Email:</strong> <a href="mailto:' + htmlEscape_(submission.email) + '">' + htmlEscape_(submission.email) + '</a><br>',
    '<strong>Phone:</strong> ' + htmlEscape_(submission.phone || 'Not provided') + '<br>',
    '<strong>Document Type:</strong> ' + htmlEscape_(submission.docType) + '<br>',
    '<strong>Submitted:</strong> ' + htmlEscape_(submission.timestamp) + '</p>',
    '<p><strong>Notes:</strong><br>' + htmlEscape_(submission.notes || 'None') + '</p>',
    '<p><strong>Drive Folder:</strong> <a href="' + htmlEscape_(folder.getUrl()) + '">' + htmlEscape_(folder.getUrl()) + '</a></p>',
    skippedNote,
    '<p><strong>Files:</strong></p>',
    '<ul>' + fileItems + '</ul>',
    '</div>'
  ].join('');
}

function buildOfficePlainBody_(submission, folder, savedFiles, skippedFiles) {
  const fileLines = savedFiles.map(function(file) {
    return '- ' + file.name + ' (' + formatFileSize_(file.sizeBytes) + '): ' + file.url;
  }).join('\n');

  const skippedNote = skippedFiles.length
    ? '\n\nNote: ' + skippedFiles.length + ' file(s) were too large to attach to the email, but all uploads are saved in Drive.'
    : '';

  return [
    'New SendBillDocs upload',
    '',
    'Confirmation #: ' + submission.confirmationNumber,
    'Name: ' + submission.name,
    'Email: ' + submission.email,
    'Phone: ' + (submission.phone || 'Not provided'),
    'Document Type: ' + submission.docType,
    'Submitted: ' + submission.timestamp,
    '',
    'Notes:',
    submission.notes || 'None',
    '',
    'Drive Folder:',
    folder.getUrl(),
    '',
    'Files:',
    fileLines,
    skippedNote
  ].join('\n');
}

// ============================================================================
// CUSTOMER CONFIRMATION EMAIL - GMAIL WHITE ("Speedee White Elite"), 2026-11-28
// Built from the locked Gmail White shell (bli-gmail-template-designer
// resources/gmail-white/shell.js): spacer div first, 1px 600-wide image second,
// preheader, Outlook ghost, fluid 600 white card on #EEF2F6, clean white header
// with the agency logo + "Here when you need us.", Speedee hero with the
// confirmation badge, meta strip, body, warm-gold Next-step band, white footer.
// Wording follows the document type: "tow bill" (the /towing/ page), "photos", or
// "documents". Non-ASCII stays entity-encoded. Replaces the black Gold Elite v2
// version of 2026-09-18.
// ============================================================================
var GW_FONT = "'Plus Jakarta Sans','Google Sans','Product Sans',-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif";
var GW_LOGO = 'https://img.billlayneinsurance.com/i/2026/08/bli-agency-logo-4jqj2j.png';
var GW_SPACER_PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=';

function gwT_(extra) {
  return 'font-family:' + GW_FONT + ';-webkit-text-size-adjust:100%;' + extra;
}

function submissionNoun_(submission) {
  var docType = String(submission.docType || '');
  if (/tow/i.test(docType)) return { noun: 'tow bill', plural: false, label: 'Tow bill' };
  if (/photo/i.test(docType)) return { noun: 'photos', plural: true, label: 'Photos' };
  return { noun: 'documents', plural: true, label: 'Documents' };
}

function gwHeader_() {
  return '<!-- SECTION 1 - CLEAN WHITE BRAND HEADER (LOCKED) -->' +
    '<tr><td bgcolor="#FFFFFF" style="background-color:#FFFFFF;padding:20px 26px 18px 26px;border-bottom:1px solid #E8EEF5">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr>' +
    '<td width="54%" align="left" valign="middle" style="width:54%">' +
    '<a href="https://www.billlayneinsurance.com" target="_blank" rel="noopener" style="display:inline-block;text-decoration:none"><img class="lg-agency" src="' + GW_LOGO + '" alt="Bill Layne Insurance Agency" width="164" style="width:164px;max-width:164px;height:auto;display:block;border:0"></a>' +
    '</td>' +
    '<td width="46%" align="right" valign="middle" style="width:46%;text-align:right">' +
    '<div style="' + gwT_('font-size:15px;font-weight:800;color:#0B1F3A;letter-spacing:-0.3px;line-height:1.2') + '">Here when you need us.</div>' +
    '<div style="' + gwT_('font-size:12.5px;font-weight:600;color:#64748B;margin-top:2px;line-height:1.2') + '">Your local NC agency</div>' +
    '</td>' +
    '</tr></table>' +
    '</td></tr>';
}

function gwFooter_(disclosure) {
  return '<!-- SECTION 7 - CLEAN WHITE AGENCY FOOTER (LOCKED) -->' +
    '<tr><td bgcolor="#FFFFFF" align="center" style="background-color:#FFFFFF;padding:24px 26px 28px 26px;text-align:center">' +
    '<img src="' + GW_LOGO + '" alt="Bill Layne Insurance Agency" width="140" style="width:140px;max-width:140px;height:auto;display:inline-block;border:0">' +
    '<div style="' + gwT_('font-size:14px;font-weight:800;color:#0B1F3A;letter-spacing:-0.2px;margin-top:10px;line-height:1.4') + '">Bill Layne Insurance Agency</div>' +
    '<div style="' + gwT_('font-size:12.5px;font-weight:600;color:#64748B;margin-top:3px;line-height:1.6') + '">1283 N Bridge St, Elkin, NC 28621 &middot; <a href="tel:+13368351993" style="color:#003F87;font-weight:800;text-decoration:none">(336) 835-1993</a> &middot; <a href="mailto:Save&#64;BillLayneInsurance&#46;com" style="color:#003F87;font-weight:800;text-decoration:none">Save&#64;BillLayneInsurance&#46;com</a></div>' +
    '<div style="' + gwT_('font-size:12.5px;font-weight:600;margin-top:2px;line-height:1.6') + '"><a href="https://www.billlayneinsurance.com" target="_blank" rel="noopener" style="color:#003F87;font-weight:800;text-decoration:none">www.BillLayneInsurance.com</a></div>' +
    '<div style="' + gwT_('font-size:11px;font-weight:500;color:#94A3B8;margin-top:12px;line-height:1.5') + '">' + disclosure + '</div>' +
    '</td></tr>';
}

function gwSectionHead_(pill, heading) {
  return '<div style="margin-bottom:6px"><span style="' + gwT_('display:inline-block;background-color:#FFC72C;color:#0B1F3A;font-size:12px;font-weight:900;letter-spacing:0.9px;text-transform:uppercase;padding:3px 10px;border-radius:999px;line-height:1.4') + '">' + pill + '</span></div>' +
    '<h2 style="' + gwT_('font-size:22px;font-weight:900;letter-spacing:-0.6px;color:#0B1F3A;margin:0 0 14px 0;padding:0;line-height:1.2') + '">' + heading + '</h2>';
}

function gwTableOpen_(subheader) {
  return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="border:1.5px solid #E2E8F0;border-radius:16px;overflow:hidden;border-collapse:separate">' +
    '<tr><td bgcolor="#F8FAFC" style="' + gwT_('background-color:#F8FAFC;padding:10px 18px;border-bottom:1px solid #E2E8F0;font-size:12.5px;font-weight:800;letter-spacing:0.9px;text-transform:uppercase;color:#64748B;line-height:1.3') + '">' + subheader + '</td></tr>';
}

function gwBadge_(text) {
  return '<div style="' + gwT_('width:38px;height:38px;border-radius:10px;background-color:#EFF6FF;border:1px solid #DBEAFE;color:#003F87;font-size:' + (text.length > 2 ? '12px' : '16.5px') + ';font-weight:900;text-align:center;line-height:38px') + '">' + text + '</div>';
}

function gwStepRow_(num, title, value, detail, last) {
  return '<tr><td bgcolor="#FFFFFF" style="background-color:#FFFFFF;padding:16px 18px;' + (last ? '' : 'border-bottom:1px solid #EEF2F6') + '">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr>' +
    '<td width="44" valign="top" style="width:44px;padding-right:6px">' + gwBadge_(num) + '</td>' +
    '<td valign="top">' +
    '<div style="' + gwT_('font-size:18.5px;font-weight:800;color:#0B1F3A;letter-spacing:-0.3px;line-height:26px') + '">' + title + '</div>' +
    '<div style="' + gwT_('font-size:18px;font-weight:800;color:#0052B4;letter-spacing:-0.2px;margin-top:2px;line-height:25px') + '">' + value + '</div>' +
    '<div style="' + gwT_('font-size:15px;font-weight:500;color:#64748B;margin-top:3px;line-height:21px') + '">' + detail + '</div>' +
    '</td>' +
    '</tr></table>' +
    '</td></tr>';
}

function gwFileRow_(file, last) {
  var lower = String(file.name || '').toLowerCase();
  var tag = /\.(jpg|jpeg|png|gif|webp|heic|heif|bmp|tif|tiff)$/.test(lower) ? 'IMG' : /\.pdf$/.test(lower) ? 'PDF' : 'DOC';
  return '<tr><td bgcolor="#FFFFFF" style="background-color:#FFFFFF;padding:12px 18px;' + (last ? '' : 'border-bottom:1px solid #EEF2F6') + '">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr>' +
    '<td width="44" valign="middle" style="width:44px;padding-right:6px">' + gwBadge_(tag) + '</td>' +
    '<td valign="middle">' +
    '<div style="' + gwT_('font-size:16.5px;font-weight:800;color:#0B1F3A;letter-spacing:-0.2px;line-height:23px;word-break:break-word') + '">' + htmlEscape_(file.name) + '</div>' +
    '<div style="' + gwT_('font-size:15px;font-weight:500;color:#64748B;margin-top:2px;line-height:21px') + '">' + htmlEscape_(formatFileSize_(file.sizeBytes)) + ' &middot; saved securely</div>' +
    '</td>' +
    '</tr></table>' +
    '</td></tr>';
}

function buildCustomerHtmlBody_(runtime, submission, savedFiles) {
  var kind = submissionNoun_(submission);
  var isTow = kind.noun === 'tow bill';
  var firstName = htmlEscape_((submission.name || 'there').split(' ')[0]);
  var ref = htmlEscape_(submission.confirmationNumber);
  var tz = runtime.timeZone || APP_CONFIG.defaultTimeZone;
  var receivedDate = '';
  var receivedTime = '';
  try {
    var d = new Date(submission.timestamp);
    if (isNaN(d.getTime())) d = new Date();
    receivedDate = Utilities.formatDate(d, tz, 'MMM d, yyyy');
    receivedTime = Utilities.formatDate(d, tz, 'h:mm a');
  } catch (e) {
    receivedDate = htmlEscape_(submission.timestamp);
  }
  var fileCount = savedFiles.length;
  var isAre = kind.plural ? 'are' : 'is';
  var itThem = kind.plural ? 'them' : 'it';

  var preheader = 'We received your ' + kind.noun + ' (confirmation ' + ref + '). ' + (kind.plural ? 'They are' : 'It is') + ' saved securely with your file.';
  var subhead = 'Your ' + kind.noun + ' ' + isAre + ' saved securely with your file. Our team will review ' + itThem + ' and follow up if anything else is needed.';
  var body1 = isTow
    ? 'Thank you for sending your tow bill. Our team will review it and work on the towing reimbursement with your insurance company. There is nothing else you need to do right now.'
    : 'Thank you for sending these to us. Our team will review what you sent and add it to your account. There is nothing else you need to do right now.';
  var nextSubject = encodeURIComponent(isTow ? 'Tow bill upload' : (kind.label + ' upload'));

  var hero =
    '<!-- SECTION 2 - SPEEDEE HERO BANNER -->' +
    '<tr><td bgcolor="#FFFFFF" class="hero-pad" style="background:linear-gradient(180deg,#FFFFFF 0%,#F8FAFC 76%,#EFF4FA 100%);background-color:#FFFFFF;padding:26px 26px 24px 26px;border-bottom:1px solid #E2E8F0">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr>' +
    '<td align="left" valign="middle"><div style="' + gwT_('font-size:13px;font-weight:800;letter-spacing:1.2px;text-transform:uppercase;color:#9A6700;line-height:1.3') + '">' + kind.label + ' received</div></td>' +
    '<td align="right" valign="middle">' +
    '<table role="presentation" cellpadding="0" cellspacing="0" border="0" align="right"><tr>' +
    '<td bgcolor="#FFFFFF" style="background-color:#FFFFFF;border:1px solid #E2E8F0;border-radius:12px;padding:6px 12px;text-align:right">' +
    '<div style="' + gwT_('font-size:11px;font-weight:800;letter-spacing:0.9px;text-transform:uppercase;color:#64748B;line-height:1.3') + '">Confirmation #</div>' +
    '<div style="' + gwT_('font-size:14px;font-weight:900;color:#003F87;line-height:1.3') + '">' + ref + '</div>' +
    '</td>' +
    '</tr></table>' +
    '</td>' +
    '</tr></table>' +
    '<h1 class="hero-headline" style="' + gwT_('font-size:35px;font-weight:900;line-height:1.06;letter-spacing:-1.1px;color:#0B1F3A;margin:18px 0 0 0;padding:0') + '">Thank you, ' + firstName + '.</h1>' +
    '<p style="' + gwT_('font-size:16.5px;font-weight:600;line-height:1.45;color:#334155;margin:8px 0 0 0;padding:0') + '">' + subhead + '</p>' +
    '<table role="presentation" cellpadding="0" cellspacing="0" border="0" style="margin-top:14px;border:1px solid #CBD5E1;border-radius:999px;background-color:#FFFFFF"><tr>' +
    '<td style="padding:3px">' +
    '<table role="presentation" cellpadding="0" cellspacing="0" border="0"><tr>' +
    '<td bgcolor="#FFC72C" style="' + gwT_('background-color:#FFC72C;border-radius:999px;padding:6px 12px;font-size:12px;font-weight:900;letter-spacing:0.9px;text-transform:uppercase;color:#0B1F3A;line-height:1.2') + '">Received</td>' +
    '<td style="' + gwT_('padding:6px 12px 6px 10px;font-size:14.5px;font-weight:800;color:#0B1F3A;line-height:1.2') + '">' + fileCount + ' file' + (fileCount === 1 ? '' : 's') + ' &middot; ' + receivedDate + '</td>' +
    '</tr></table>' +
    '</td>' +
    '</tr></table>' +
    '</td></tr>';

  var metaCell = function(width, label, value, pad) {
    return '<td width="' + width + '%" valign="top" style="width:' + width + '%;' + pad + '">' +
      '<div style="' + gwT_('font-size:13px;font-weight:700;color:#64748B;line-height:1.3') + '">' + label + '</div>' +
      '<div style="' + gwT_('font-size:16.5px;font-weight:900;color:#0B1F3A;letter-spacing:-0.3px;margin-top:2px;line-height:1.3') + '">' + value + '</div>' +
      '</td>';
  };
  var meta =
    '<!-- SECTION 3 - THREE-COLUMN METADATA STRIP -->' +
    '<tr><td bgcolor="#FFFFFF" style="background-color:#FFFFFF;padding:16px 26px;border-bottom:1px solid #E8EEF5">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr>' +
    metaCell(34, 'What you sent', htmlEscape_(submission.docType || kind.label), 'padding-right:8px') +
    metaCell(36, 'Received', receivedDate + (receivedTime ? '<br>' + receivedTime : ''), 'padding-right:8px') +
    metaCell(30, 'Name', htmlEscape_(submission.name || ''), '') +
    '</tr></table>' +
    '</td></tr>';

  var files = '';
  savedFiles.forEach(function(file, index) {
    files += gwFileRow_(file, index === savedFiles.length - 1);
  });

  var towBox = isTow
    ? '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" bgcolor="#F8FAFC" style="margin-top:20px;background-color:#F8FAFC;border:1.5px solid #E2E8F0;border-radius:16px;border-collapse:separate">' +
      '<tr><td style="padding:18px">' +
      '<div style="' + gwT_('font-size:12.5px;font-weight:800;letter-spacing:1.1px;text-transform:uppercase;color:#9A6700;line-height:1.3') + '">Quick check</div>' +
      '<div style="' + gwT_('font-size:18.5px;font-weight:900;color:#0B1F3A;letter-spacing:-0.3px;margin-top:3px;line-height:1.3') + '">Your tow receipt should show</div>' +
      '<div style="' + gwT_('font-size:16.5px;font-weight:500;color:#334155;margin-top:8px;line-height:1.6') + '">' +
      '&bull;&nbsp; Policyholder&rsquo;s full name and address<br>' +
      '&bull;&nbsp; Vehicle year, make and full VIN<br>' +
      '&bull;&nbsp; Date the vehicle was towed<br>' +
      '&bull;&nbsp; Where it was towed from and to<br>' +
      '&bull;&nbsp; Total towing amount' +
      '</div>' +
      '<div style="' + gwT_('font-size:15px;font-weight:500;color:#64748B;margin-top:8px;line-height:21px') + '">Missing something? Reply to this email with the details, or ask the towing company for an itemized bill. Send it anyway and we will help.</div>' +
      '</td></tr>' +
      '</table>'
    : '';

  var body =
    '<!-- SECTION 4 - BODY -->' +
    '<tr><td bgcolor="#FFFFFF" class="card-pad" style="background-color:#FFFFFF;padding:24px 26px 14px 26px">' +
    '<div style="' + gwT_('font-size:19px;font-weight:800;color:#0B1F3A;letter-spacing:-0.3px;margin:0 0 10px 0;line-height:1.3') + '">Hi ' + firstName + ',</div>' +
    '<p style="' + gwT_('font-size:17px;font-weight:500;line-height:1.65;color:#334155;margin:0 0 20px 0;padding:0') + '">' + body1 + '</p>' +
    gwSectionHead_('Files received', 'What we received') +
    gwTableOpen_(fileCount + ' file' + (fileCount === 1 ? '' : 's') + ' &middot; confirmation ' + ref) +
    files +
    '</table>' +
    towBox +
    '<div style="height:22px;line-height:22px;font-size:0">&nbsp;</div>' +
    gwSectionHead_('Next steps', 'What happens next') +
    gwTableOpen_('How our team handles your upload') +
    gwStepRow_('1', 'Saved securely', 'Filed with your account', 'Your ' + kind.noun + ' ' + isAre + ' stored safely with your file. Keep your original' + (isTow ? ' receipt' : 's') + ' for your records.', false) +
    gwStepRow_('2', 'We take it from here', isTow ? 'Tow reimbursement with your carrier' : 'Reviewed by our team', isTow ? 'We review your tow bill and send it to your insurance company for the towing reimbursement.' : 'Our team reviews what you sent and handles the next step with your insurance company if one is needed.', false) +
    gwStepRow_('3', 'We follow up', 'Usually within 1 business day', 'We only reach out if anything else is needed. No news means you are all set.', true) +
    '</table>' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:20px">' +
    '<tr><td style="border-top:1px solid #E8EEF5;padding-top:18px;padding-bottom:6px">' +
    '<div style="' + gwT_('font-size:18.5px;font-weight:800;color:#0B1F3A;letter-spacing:-0.3px;line-height:1.3') + '">Questions? We&rsquo;re here to help.</div>' +
    '<div style="' + gwT_('font-size:16.5px;font-weight:500;line-height:1.6;color:#334155;margin-top:4px') + '">Reply to this email or call <a href="tel:+13368351993" style="color:#003F87;font-weight:800;text-decoration:none">336-835-1993</a>.</div>' +
    '<div style="' + gwT_('font-size:16.5px;font-weight:800;color:#0B1F3A;margin-top:10px;line-height:1.4') + '">Bill Layne Insurance Team</div>' +
    '</td></tr>' +
    '</table>' +
    '</td></tr>';

  var nextStep =
    '<!-- SECTION 6 - NEXT STEP BAND (warm gold) -->' +
    '<tr><td bgcolor="#FFFBEB" style="background-color:#FFFBEB;border-top:1.5px solid #FDE68A;border-bottom:1.5px solid #FDE68A;padding:22px 26px 24px 26px">' +
    '<div style="' + gwT_('font-size:12.5px;font-weight:800;letter-spacing:1px;text-transform:uppercase;color:#9A6700;line-height:1.3') + '">Something to add?</div>' +
    '<div style="' + gwT_('font-size:19.5px;font-weight:900;color:#0B1F3A;letter-spacing:-0.4px;margin-top:2px;line-height:1.25') + '">Forgot a page or have a question?</div>' +
    '<div style="' + gwT_('font-size:15px;font-weight:600;color:#475569;margin-top:3px;line-height:1.45') + '">Reply to this email with anything else, or text our office at (336) 827-9065. You can also send us a note with the button below.</div>' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:14px"><tr><td align="center" style="text-align:center">' +
    '<a href="https://quote-template-studio.pages.dev/gmail-response?subject=' + nextSubject + '" target="_blank" rel="noopener" style="' + gwT_('display:inline-block;background-color:#FFC72C;color:#0B1F3A;font-size:15.5px;font-weight:900;letter-spacing:-0.2px;line-height:22px;text-decoration:none;padding:13px 24px;border-radius:999px;border:1.5px solid #E5B022;text-align:center') + '">Send us a question or change &rarr;</a>' +
    '</td></tr></table>' +
    '</td></tr>';

  var disclosure = 'This confirms we received your upload. It does not amend, extend or alter the coverage afforded by your policy. Your policy documents govern.';

  return '<!DOCTYPE html>' +
    '<html lang="en" xmlns="http://www.w3.org/1999/xhtml" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">' +
    '<head>' +
    '<meta charset="UTF-8">' +
    '<meta name="viewport" content="width=device-width,initial-scale=1.0">' +
    '<meta http-equiv="X-UA-Compatible" content="IE=edge">' +
    '<meta name="x-apple-disable-message-reformatting">' +
    '<meta name="color-scheme" content="light only">' +
    '<meta name="supported-color-schemes" content="light">' +
    '<title>' + kind.label + ' received &mdash; ' + ref + ' | Bill Layne Insurance</title>' +
    '<link href="https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@500;600;700;800;900&display=swap" rel="stylesheet">' +
    '<!--[if mso]><noscript><xml><o:OfficeDocumentSettings><o:AllowPNG/><o:PixelsPerInch>96</o:PixelsPerInch></o:OfficeDocumentSettings></xml></noscript><style>table{border-collapse:collapse} td,p,a,div,h1,h2{font-family:Arial,Helvetica,sans-serif!important}</style><![endif]-->' +
    '<style>' +
    ':root{color-scheme:light only;supported-color-schemes:light only}' +
    'body,table,td,a{-webkit-text-size-adjust:100%;-ms-text-size-adjust:100%}' +
    'table,td{mso-table-lspace:0;mso-table-rspace:0}' +
    'img{-ms-interpolation-mode:bicubic;border:0;height:auto;line-height:100%;outline:none;text-decoration:none}' +
    'body{margin:0;padding:0;width:100%!important;background-color:#EEF2F6}' +
    '@media only screen and (max-width:620px){' +
    '.email-container{width:100%!important;padding:0 8px!important}' +
    '.card-pad{padding:20px 18px!important}' +
    '.hero-pad{padding:22px 18px!important}' +
    '.hero-headline{font-size:30px!important;line-height:1.08!important}' +
    '.mobile-stack{display:block!important;width:100%!important;max-width:100%!important;padding-left:0!important;padding-right:0!important}' +
    '.full-btn{display:block!important;text-align:center!important}' +
    '.lg-agency{width:140px!important}' +
    '}' +
    '</style>' +
    '</head>' +
    '<body style="margin:0;padding:0;background-color:#EEF2F6;font-family:' + GW_FONT + '">' +
    '<div id="gmail-email-content">' +
    '<div style="display:none;white-space:nowrap;font:15px courier;color:#EEF2F6;line-height:0;width:600px!important;min-width:600px!important;max-width:600px!important">' + new Array(31).join('&nbsp;') + '</div>' +
    '<img src="' + GW_SPACER_PNG + '" width="600" height="1" alt="" style="display:block;width:600px!important;min-width:600px!important;max-width:600px!important;height:1px!important;line-height:1px;font-size:0;border:0;">' +
    '<div style="display:none;max-height:0;overflow:hidden;font-size:1px;line-height:1px;color:#EEF2F6;mso-hide:all">' + preheader + '&#847;&#847;&#847;&#847;&#847;&#847;</div>' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" bgcolor="#EEF2F6" style="background-color:#EEF2F6">' +
    '<tr><td align="center" style="padding:20px 0 36px 0">' +
    '<!--[if mso]><table role="presentation" width="600" cellpadding="0" cellspacing="0" border="0" align="center"><tr><td><![endif]-->' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" class="email-container" style="max-width:600px;margin:0 auto;background-color:#FFFFFF;border-radius:20px;overflow:hidden;border:1px solid #DCE4EE;box-shadow:0 10px 28px rgba(11,31,58,0.07)">' +
    gwHeader_() +
    hero +
    meta +
    body +
    nextStep +
    gwFooter_(disclosure) +
    '</table>' +
    '<!--[if mso]></td></tr></table><![endif]-->' +
    '</td></tr>' +
    '</table>' +
    '</div>' +
    '</body></html>';
}

function buildCustomerSubject_(submission) {
  var kind = submissionNoun_(submission);
  var label = kind.label.split(' ').map(function(w) { return w.charAt(0).toUpperCase() + w.slice(1); }).join(' ');
  return label + ' Received - ' + submission.confirmationNumber + ' | Bill Layne Insurance';
}

function buildCustomerPlainBody_(runtime, submission, savedFiles) {
  var fileLines = savedFiles.map(function(file) {
    return '  - ' + file.name + ' (' + formatFileSize_(file.sizeBytes) + ')';
  }).join('\n');

  var localTime = '';
  try {
    var d = new Date(submission.timestamp);
    localTime = Utilities.formatDate(d, runtime.timeZone || APP_CONFIG.defaultTimeZone, "MMMM d, yyyy 'at' h:mm a");
  } catch(e) {
    localTime = submission.timestamp;
  }

  return [
    'Hi ' + submission.name.split(' ')[0] + ',',
    '',
    'We received your ' + submissionNoun_(submission).noun + '. Our team will review and follow up, usually within 1 business day, if anything else is needed.',
    '',
    '--- CONFIRMATION DETAILS ---',
    'Confirmation #: ' + submission.confirmationNumber,
    'Document Type: ' + submission.docType,
    'Received: ' + localTime,
    '',
    '--- FILES RECEIVED (' + savedFiles.length + ') ---',
    fileLines,
    '',
    (submissionNoun_(submission).noun === 'tow bill' ? '--- YOUR RECEIPT SHOULD SHOW ---\n  - Policyholder full name and address\n  - Vehicle year, make and full VIN\n  - Date towed\n  - Towed from / to\n  - Total towing amount\nMissing something? Reply with the details.\n' : ''),
    '--- WHAT HAPPENS NEXT ---',
    '  1. Your ' + submissionNoun_(submission).noun + ' ' + (submissionNoun_(submission).plural ? 'are' : 'is') + ' securely stored',
    '  2. Our team will review your submission',
    '  3. We\'ll contact you if anything else is needed',
    '',
    'Questions? Call us at (336) 835-1993',
    'Or visit https://www.billlayneinsurance.com',
    '',
    'Bill Layne Insurance Agency',
    '1283 N Bridge St, Elkin, NC 28621',
    '(336) 835-1993',
    'Save@BillLayneInsurance.com'
  ].join('\n');
}




function findOrCreateFolder_(parentFolder, childName) {
  const matches = parentFolder.getFoldersByName(childName);
  return matches.hasNext() ? matches.next() : parentFolder.createFolder(childName);
}

function sanitizeFileName_(name) {
  return String(name || 'upload')
    .replace(/[\\/:*?"<>|#%&{}$!'@+=`]/g, '-')
    .replace(/\s+/g, ' ')
    .trim();
}

function inferMimeType_(declaredType, fileName) {
  if (declaredType) {
    return declaredType;
  }

  const lowerName = String(fileName || '').toLowerCase();
  const extension = lowerName.indexOf('.') > -1 ? lowerName.split('.').pop() : '';
  const mimeTypes = {
    pdf: 'application/pdf',
    jpg: 'image/jpeg',
    jpeg: 'image/jpeg',
    png: 'image/png',
    gif: 'image/gif',
    bmp: 'image/bmp',
    tif: 'image/tiff',
    tiff: 'image/tiff',
    webp: 'image/webp',
    heic: 'image/heic',
    heif: 'image/heif',
    doc: 'application/msword',
    docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
  };

  return mimeTypes[extension] || 'application/octet-stream';
}

function estimateByteSize_(base64Data) {
  const normalized = String(base64Data || '').replace(/\s/g, '');
  const padding = normalized.endsWith('==') ? 2 : normalized.endsWith('=') ? 1 : 0;
  return Math.max(0, Math.floor((normalized.length * 3) / 4) - padding);
}

function formatFileSize_(bytes) {
  if (!bytes || bytes < 1024) return bytes + ' B';
  if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + ' KB';
  return (bytes / (1024 * 1024)).toFixed(1) + ' MB';
}

function cleanText_(value) {
  return String(value || '').trim();
}

function generateFallbackConfirmation_() {
  const now = new Date();
  const datePart = Utilities.formatDate(now, APP_CONFIG.defaultTimeZone, 'yyMMdd');
  const randomPart = Math.random().toString(36).slice(2, 6).toUpperCase();
  return 'BL-' + datePart + '-' + randomPart;
}

function htmlEscape_(value) {
  return String(value || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function jsonResponse_(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}
