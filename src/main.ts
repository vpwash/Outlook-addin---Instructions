/// <reference types="office-js" />
import './style.css';
import { jsPDF } from 'jspdf';

// --- UI Elements ---
const inputName = document.getElementById('inputName') as HTMLInputElement;
const inputEmail = document.getElementById('inputEmail') as HTMLInputElement;
const inputDate = document.getElementById('inputDate') as HTMLInputElement;
const inputTime = document.getElementById('inputTime') as HTMLSelectElement;
const inputProcedure = document.getElementById('inputProcedure') as HTMLSelectElement;
const inputPrep = document.getElementById('inputPrep') as HTMLSelectElement;

const templateToggle = document.getElementById('templateToggle') as HTMLElement;
const templateContent = document.getElementById('templateContent') as HTMLElement;
const templateChevron = document.getElementById('templateChevron') as HTMLElement;
const emailTemplate = document.getElementById('emailTemplate') as HTMLTextAreaElement;
const pdfTemplate = document.getElementById('pdfTemplate') as HTMLTextAreaElement;

const generateBtn = document.getElementById('generateBtn') as HTMLButtonElement;
const saveTemplatesBtn = document.getElementById('saveTemplatesBtn') as HTMLButtonElement;
const statusMessage = document.getElementById('statusMessage') as HTMLDivElement;

// --- Initialize Office ---
Office.onReady((info) => {
  if (info.host === Office.HostType.Outlook) {
    // Add-in is ready
    loadTemplates();
    setupEventListeners();
  }
});

// For local testing outside of Outlook
if (typeof Office === 'undefined' || !Office.context) {
  console.warn("Office context not found. Running in browser mode.");
  setupEventListeners();
}

function setupEventListeners() {
  // Accordion toggle
  templateToggle.addEventListener('click', () => {
    const isHidden = templateContent.style.display === 'none';
    templateContent.style.display = isHidden ? 'block' : 'none';
    templateChevron.classList.toggle('open', isHidden);
  });

  // Procedure change logic
  inputProcedure.addEventListener('change', () => {
    if (inputProcedure.value === 'Upper Endoscopy') {
      inputPrep.disabled = true;
    } else {
      inputPrep.disabled = false;
    }
  });

  // Trigger initial state
  inputProcedure.dispatchEvent(new Event('change'));

  // Save templates locally
  saveTemplatesBtn.addEventListener('click', () => {
    localStorage.setItem('emailTemplate', emailTemplate.value);
    localStorage.setItem('pdfTemplate', pdfTemplate.value);
    showStatus('Templates saved successfully!', 'success');
  });

  // Generate and Attach
  generateBtn.addEventListener('click', async () => {
    try {
      generateBtn.disabled = true;
      generateBtn.textContent = 'Generating...';

      const data = {
        name: inputName.value || '[Name]',
        email: inputEmail.value || '',
        date: inputDate.value || '[Date]',
        time: inputTime.value || '[Time]',
        procedure: inputProcedure.value || '[Procedure]',
        prep: inputPrep.disabled ? 'N/A' : (inputPrep.value || '[Prep]')
      };

      const emailHtml = replaceVariables(emailTemplate.value, data);
      const pdfText = replaceVariables(pdfTemplate.value, data);

      const base64Pdf = generatePdfBase64(pdfText);

      if (typeof Office !== 'undefined' && Office.context && Office.context.mailbox) {
        await populateOutlookEmail(data.email, emailHtml, base64Pdf, `${data.procedure}_Instructions.pdf`);
        showStatus('Draft populated successfully!', 'success');
      } else {
        showStatus('Generated! (Office context missing)', 'success');
      }
    } catch (error: any) {
      console.error(error);
      showStatus(`Error: ${error.message}`, 'error');
    } finally {
      generateBtn.disabled = false;
      generateBtn.textContent = 'Generate & Attach';
    }
  });
}

function loadTemplates() {
  const savedEmail = localStorage.getItem('emailTemplate');
  const savedPdf = localStorage.getItem('pdfTemplate');
  
  if (savedEmail) emailTemplate.value = savedEmail;
  if (savedPdf) pdfTemplate.value = savedPdf;
}

function replaceVariables(template: string, data: Record<string, string>): string {
  let result = template;
  for (const [key, value] of Object.entries(data)) {
    const regex = new RegExp(`{{${key}}}`, 'g');
    result = result.replace(regex, value);
  }
  return result;
}

function generatePdfBase64(text: string): string {
  const doc = new jsPDF();
  
  // Basic PDF styling
  doc.setFont("helvetica", "normal");
  doc.setFontSize(12);
  
  // Split text into lines to fit page width
  const splitText = doc.splitTextToSize(text, 180);
  doc.text(splitText, 15, 20);
  
  // Output as data URI and extract the base64 part
  const dataUri = doc.output('datauristring');
  const base64 = dataUri.split(',')[1];
  return base64;
}

function populateOutlookEmail(toEmail: string, htmlBody: string, base64Attachment: string, attachmentName: string): Promise<void> {
  return new Promise((resolve, reject) => {
    const item = Office.context.mailbox.item;
    
    if (!item) {
      reject(new Error('No active email item found.'));
      return;
    }

    let completedTasks = 0;
    let errors: string[] = [];

    const checkCompletion = () => {
      completedTasks++;
      if (completedTasks === 3) {
        if (errors.length > 0) reject(new Error(errors.join(' | ')));
        else resolve();
      }
    };

    // 1. Set TO Address
    if (toEmail) {
      item.to.setAsync([toEmail], (result: Office.AsyncResult<void>) => {
        if (result.status === Office.AsyncResultStatus.Failed) errors.push('Failed to set TO address.');
        checkCompletion();
      });
    } else {
      checkCompletion(); // Skip if no email provided
    }

    // 2. Set HTML Body (Prepend to existing body to keep signature)
    item.body.prependAsync(htmlBody, { coercionType: Office.CoercionType.Html }, (result: Office.AsyncResult<void>) => {
      if (result.status === Office.AsyncResultStatus.Failed) errors.push('Failed to set body.');
      checkCompletion();
    });

    // 3. Add Attachment
    item.addFileAttachmentFromBase64Async(base64Attachment, attachmentName, { isInline: false }, (result: Office.AsyncResult<string>) => {
      if (result.status === Office.AsyncResultStatus.Failed) errors.push(`Failed to attach file: ${result.error.message}`);
      checkCompletion();
    });
  });
}

function showStatus(message: string, type: 'success' | 'error') {
  statusMessage.textContent = message;
  statusMessage.className = `status-message ${type}`;
  setTimeout(() => {
    statusMessage.className = 'status-message';
    statusMessage.textContent = '';
  }, 5000);
}
