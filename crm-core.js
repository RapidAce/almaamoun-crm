/* Al-Maamoun CRM core: schema, workbook read/write, derived fields, brain-dump changesets.
   Works in the browser (window.CRM) and in Node (module.exports). Needs ExcelJS passed in. */
(function (root) {
  'use strict';

  const VERSION = '1.0';

  // ---------- Dropdown lists (stored in the "Lists" sheet; editable there) ----------
  const DEFAULT_LISTS = {
    Department: ['Trading', 'HVAC', 'Sheet Metal & Welding'],
    Sector: ['Oil & Gas', 'Petrochemical', 'Power & Water', 'Government', 'Infrastructure', 'Commercial', 'Residential', 'Industrial', 'Healthcare', 'Education', 'Other'],
    AccountType: ['End User', 'Main Contractor / EPC', 'Subcontractor', 'Consultant', 'Trader / Stockist', 'Partner', 'Competitor', 'Other'],
    Relationship: ['New', 'Cold', 'Warm', 'Hot', 'Active Customer', 'Dormant'],
    Priority: ['A - Key', 'B - Target', 'C - Watch'],
    PrequalStatus: ['Not Started', 'In Progress', 'Submitted', 'Approved', 'Rejected', 'Expired', 'Not Required'],
    BuyingRole: ['Decision Maker', 'Procurement', 'Technical / Engineering', 'Projects / Site', 'Management', 'Influencer', 'Gatekeeper'],
    ActivityType: ['Office Visit', 'Site Visit', 'Meeting', 'Call', 'WhatsApp', 'Email', 'Exhibition / Event', 'Other'],
    ActivityStatus: ['Open', 'Done', 'Cancelled'],
    OppType: ['RFQ', 'Tender', 'Budgetary Enquiry', 'Direct Order', 'Subcontract', 'Supply & Install', 'Service / Maintenance', 'Project Lead'],
    Channel: ['KPC Portal (KOC/KNPC/KIPIC)', 'KJO Portal', 'JO Portal', 'MEW Portal', 'CAPT', 'PAHW', 'Email RFQ', 'Direct / Visit', 'Referral', 'Other'],
    Stage: ['Lead', 'RFQ Received', 'Sourcing', 'Pricing', 'Submitted', 'Clarification / TBE', 'Negotiation', 'Won', 'Lost', 'No Bid', 'Cancelled', 'On Hold'],
    QuoteStatus: ['To Send', 'Sent', 'Received', 'Revising', 'Declined', 'No Response', 'Selected', 'Rejected'],
    Compliance: ['Not Checked', 'Compliant', 'Minor Deviations', 'Major Deviations'],
    ContractStatus: ['Awarded', 'PO to Principal', 'In Production / Execution', 'Shipped / Ready', 'Delivered / Completed', 'Invoiced', 'Paid', 'Closed', 'Cancelled'],
    AgencyStatus: ['None', 'Prospect', 'In Negotiation', 'Non-Exclusive Agent', 'Exclusive Agent', 'Distributor'],
    IntelStatus: ['Planning / Design', 'Upcoming', 'Open Tender', 'Closed', 'Awarded', 'Cancelled'],
    Currency: ['KWD', 'USD', 'EUR', 'GBP', 'CNY', 'INR', 'AED', 'SAR', 'JPY', 'KRW'],
    UoM: ['EA', 'SET', 'M', 'KG', 'TON', 'M2', 'LTR', 'LOT', 'LS'],
    Incoterm: ['EXW', 'FCA', 'FOB', 'CFR', 'CIF', 'DAP', 'DDP'],
    YesNo: ['Yes', 'No'],
    Team: ['Abdullah', 'Ehab', 'Outsourced', 'Sari (legacy)'],
    DocType: ['Research', 'Company Profile', 'Proposal / Offer', 'Datasheet / Catalogue', 'Meeting Notes', 'Other'],
  };

  // Default win probability by stage (used when Probability is blank)
  const STAGE_PROB = { 'Lead': 5, 'RFQ Received': 10, 'Sourcing': 15, 'Pricing': 20, 'Submitted': 30, 'Clarification / TBE': 40, 'Negotiation': 60, 'Won': 100, 'Lost': 0, 'No Bid': 0, 'Cancelled': 0, 'On Hold': 10 };
  const CLOSED_STAGES = ['Won', 'Lost', 'No Bid', 'Cancelled'];
  const DEPT_CODE = { 'Trading': 'TR', 'HVAC': 'HV', 'Sheet Metal & Welding': 'SM' };

  // ---------- Schema ----------
  // t: id | text | long | date | num | money | pct | list | multi | ref | email | phone | url
  // calc: computed by the app (read-only in forms)
  const F = (k, label, t, o) => Object.assign({ k, label, t }, o || {});
  const SCHEMA = [
    { name: 'Accounts', prefix: 'ACC', icon: '🏢', label: 'Accounts', singular: 'Account', title: 'Name', sub: ['Type', 'Area'],
      help: 'Clients, contractors, consultants and competitors (one row per company).',
      fields: [
        F('AccountID', 'ID', 'id'), F('Name', 'Company name', 'text', { req: 1, w: 40 }), F('ShortName', 'Short name', 'text'),
        F('Type', 'Type', 'list', { list: 'AccountType' }), F('Departments', 'Departments', 'multi', { list: 'Department' }),
        F('Sector', 'Sector', 'list', { list: 'Sector' }), F('Area', 'Area', 'text'), F('Address', 'Address', 'long', { w: 40 }),
        F('Phone', 'Main phone', 'phone'), F('Email', 'Main email', 'email'), F('Website', 'Website', 'url'),
        F('Priority', 'Priority', 'list', { list: 'Priority' }), F('Relationship', 'Relationship', 'list', { list: 'Relationship' }),
        F('PrequalStatus', 'Our prequal with them', 'list', { list: 'PrequalStatus' }), F('VendorCode', 'Our vendor code', 'text'),
        F('Owner', 'Owner', 'list', { list: 'Team' }), F('Source', 'Source', 'text'), F('Notes', 'Notes', 'long', { w: 50 }),
        F('Active', 'Active', 'list', { list: 'YesNo' }), F('Created', 'Created', 'date', { calc: 1 }), F('Updated', 'Updated', 'date', { calc: 1 }),
      ] },
    { name: 'Contacts', prefix: 'CON', icon: '👤', label: 'Contacts', singular: 'Contact', title: 'FullName', sub: ['Title', 'AccountName'],
      help: 'People at clients (procurement, engineers, managers).',
      fields: [
        F('ContactID', 'ID', 'id'), F('FullName', 'Full name', 'text', { req: 1, w: 26 }), F('AccountID', 'Account', 'ref', { ref: 'Accounts', req: 1 }),
        F('AccountName', 'Account name', 'text', { calc: 1, w: 30 }), F('Title', 'Job title', 'text', { w: 26 }), F('Dept', 'Department', 'text'),
        F('BuyingRole', 'Buying role', 'list', { list: 'BuyingRole' }), F('Mobile', 'Mobile', 'phone'), F('Phone', 'Office phone', 'phone'),
        F('Email', 'Email', 'email', { w: 30 }), F('LinkedIn', 'LinkedIn', 'url'), F('Relationship', 'Relationship', 'list', { list: 'Relationship' }),
        F('LastContact', 'Last contact', 'date', { calc: 1 }), F('NextFollowUp', 'Next follow-up', 'date'), F('Notes', 'Notes', 'long', { w: 50 }),
        F('Active', 'Active', 'list', { list: 'YesNo' }), F('Created', 'Created', 'date', { calc: 1 }), F('Updated', 'Updated', 'date', { calc: 1 }),
      ] },
    { name: 'Interactions', prefix: 'ACT', icon: '📝', label: 'Visits & Activity', singular: 'Activity', title: 'Summary', sub: ['Date', 'AccountName', 'Type'],
      help: 'Every visit, call, meeting or email worth remembering, with the next action.',
      fields: [
        F('ActivityID', 'ID', 'id'), F('Date', 'Date', 'date', { req: 1 }), F('Type', 'Type', 'list', { list: 'ActivityType' }),
        F('AccountID', 'Account', 'ref', { ref: 'Accounts' }), F('AccountName', 'Account name', 'text', { calc: 1, w: 28 }),
        F('ContactIDs', 'Contacts', 'refs', { ref: 'Contacts' }), F('ContactNames', 'Contact names', 'text', { calc: 1, w: 26 }),
        F('PrincipalID', 'Principal', 'ref', { ref: 'Principals' }), F('OppID', 'Opportunity', 'ref', { ref: 'Opportunities' }),
        F('Department', 'Department', 'list', { list: 'Department' }), F('By', 'By', 'list', { list: 'Team' }),
        F('Summary', 'Summary / discussion', 'long', { req: 1, w: 60 }), F('Outcome', 'Outcome', 'long', { w: 40 }),
        F('NextAction', 'Next action', 'text', { w: 40 }), F('NextActionDate', 'Next action date', 'date'),
        F('Status', 'Status', 'list', { list: 'ActivityStatus' }), F('Created', 'Created', 'date', { calc: 1 }),
      ] },
    { name: 'Opportunities', prefix: 'OPP', icon: '🎯', label: 'RFQs & Tenders', singular: 'Opportunity', title: 'Title', sub: ['ClientRef', 'ClientName', 'Stage'],
      help: 'One row per RFQ, tender, enquiry or project lead. Line items and principal quotes hang under it.',
      fields: [
        F('OppID', 'ID', 'id'), F('ClientRef', 'Client RFQ / tender no.', 'text', { w: 22 }), F('Title', 'Title', 'text', { req: 1, w: 50 }),
        F('Department', 'Department', 'list', { list: 'Department', req: 1 }), F('Type', 'Type', 'list', { list: 'OppType' }),
        F('Sector', 'Sector', 'list', { list: 'Sector' }), F('ClientID', 'Client (who we quote)', 'ref', { ref: 'Accounts' }),
        F('ClientName', 'Client name', 'text', { calc: 1, w: 28 }), F('EndUser', 'End user', 'text'), F('Project', 'Project', 'text', { w: 30 }),
        F('Channel', 'Channel / portal', 'list', { list: 'Channel' }), F('ReceivedDate', 'Received', 'date'), F('ClosingDate', 'Closing', 'date'),
        F('Stage', 'Stage', 'list', { list: 'Stage', req: 1 }), F('Priority', 'Priority', 'list', { list: 'Priority' }),
        F('Probability', 'Win probability %', 'pct'), F('Currency', 'Quote currency', 'list', { list: 'Currency' }),
        F('ValueKWD', 'Sell value (KWD)', 'money'), F('CostKWD', 'Cost (KWD)', 'money'), F('MarginPct', 'Margin %', 'pct', { calc: 1 }),
        F('WeightedKWD', 'Weighted value (KWD)', 'money', { calc: 1 }), F('OfferRef', 'Our offer ref', 'text'), F('SubmittedDate', 'Submitted', 'date'),
        F('BondRequired', 'Bid bond / IBG', 'text'), F('Competitors', 'Competitors', 'text'), F('Owner', 'Owner', 'list', { list: 'Team' }),
        F('NextAction', 'Next action', 'text', { w: 40 }), F('NextActionDate', 'Next action date', 'date'), F('LostReason', 'Lost / no-bid reason', 'text'),
        F('LegacyRef', 'Legacy ref', 'text'), F('Archived', 'Archived', 'list', { list: 'YesNo' }), F('Notes', 'Notes', 'long', { w: 50 }),
        F('Created', 'Created', 'date', { calc: 1 }), F('Updated', 'Updated', 'date', { calc: 1 }),
      ] },
    { name: 'Items', prefix: 'ITM', icon: '📦', label: 'Line Items', singular: 'Line item', title: 'Description', sub: ['OppID', 'PrincipalName'], child: 'OppID',
      help: 'What the client asked for, with the chosen principal, cost and our sell price.',
      fields: [
        F('ItemID', 'ID', 'id'), F('OppID', 'Opportunity', 'ref', { ref: 'Opportunities', req: 1 }), F('Line', 'Line', 'num'),
        F('Description', 'Description', 'text', { req: 1, w: 40 }), F('Spec', 'Spec / material / standard', 'long', { w: 30 }),
        F('Qty', 'Qty', 'num'), F('UoM', 'UoM', 'list', { list: 'UoM' }), F('PrincipalID', 'Selected principal', 'ref', { ref: 'Principals' }),
        F('PrincipalName', 'Principal name', 'text', { calc: 1, w: 24 }), F('Origin', 'Origin', 'text'), F('Currency', 'Cost currency', 'list', { list: 'Currency' }),
        F('UnitCost', 'Unit cost (currency)', 'num'), F('FX', 'FX to KWD', 'num', { calc: 1 }), F('UnitCostKWD', 'Unit cost KWD', 'money', { calc: 1 }),
        F('MarkupPct', 'Markup %', 'pct'), F('UnitSellKWD', 'Unit sell KWD', 'money'), F('TotalSellKWD', 'Total sell KWD', 'money', { calc: 1 }),
        F('TotalCostKWD', 'Total cost KWD', 'money', { calc: 1 }), F('LeadTime', 'Lead time', 'text'), F('Status', 'Status', 'list', { list: 'QuoteStatus' }),
        F('Notes', 'Notes', 'long', { w: 40 }),
      ] },
    { name: 'SupplierQuotes', prefix: 'SQ', icon: '📨', label: 'Principal Quotes', singular: 'Principal quote', title: 'PrincipalName', sub: ['OppID', 'Status'], child: 'OppID',
      help: 'Every enquiry you send to a principal for an opportunity, and what came back.',
      fields: [
        F('QuoteID', 'ID', 'id'), F('OppID', 'Opportunity', 'ref', { ref: 'Opportunities', req: 1 }), F('PrincipalID', 'Principal', 'ref', { ref: 'Principals', req: 1 }),
        F('PrincipalName', 'Principal name', 'text', { calc: 1, w: 26 }), F('Scope', 'Scope / items', 'text', { w: 30 }), F('SentTo', 'Sent to (email)', 'email', { w: 28 }),
        F('SentDate', 'Sent', 'date'), F('Status', 'Status', 'list', { list: 'QuoteStatus', req: 1 }), F('QuoteRef', 'Their quote ref', 'text'),
        F('ReceivedDate', 'Received', 'date'), F('Currency', 'Currency', 'list', { list: 'Currency' }), F('Amount', 'Amount (currency)', 'num'),
        F('AmountKWD', 'Amount KWD', 'money', { calc: 1 }), F('Incoterm', 'Incoterm', 'list', { list: 'Incoterm' }), F('LeadTime', 'Lead time', 'text'),
        F('ValidUntil', 'Valid until', 'date'), F('Compliance', 'Compliance', 'list', { list: 'Compliance' }), F('Notes', 'Notes', 'long', { w: 40 }),
      ] },
    { name: 'Principals', prefix: 'PRN', icon: '🏭', label: 'Principals', singular: 'Principal', title: 'Name', sub: ['Country', 'Products'],
      help: 'Manufacturers and suppliers you source from, and agency status.',
      fields: [
        F('PrincipalID', 'ID', 'id'), F('Name', 'Name', 'text', { req: 1, w: 30 }), F('Country', 'Country', 'text'), F('Products', 'Products / categories', 'long', { w: 40 }),
        F('Departments', 'Departments', 'multi', { list: 'Department' }), F('Brands', 'Brands', 'text'), F('AgencyStatus', 'Agency status', 'list', { list: 'AgencyStatus' }),
        F('Approvals', 'Approved by (KOC/KNPC/…)', 'text', { w: 24 }), F('ContactName', 'Contact person', 'text'), F('Email', 'Email', 'email', { w: 30 }),
        F('Phone', 'Phone / WhatsApp', 'phone'), F('Website', 'Website', 'url'), F('PaymentTerms', 'Payment terms', 'text'),
        F('Rating', 'Rating 1-5', 'num'), F('Notes', 'Notes', 'long', { w: 50 }), F('Active', 'Active', 'list', { list: 'YesNo' }),
        F('Created', 'Created', 'date', { calc: 1 }), F('Updated', 'Updated', 'date', { calc: 1 }),
      ] },
    { name: 'Contracts', prefix: 'CTR', icon: '📑', label: 'Orders & Contracts', singular: 'Contract', title: 'Title', sub: ['ClientPO', 'ClientName', 'Status'],
      help: 'Won work: client PO/contract, principal PO, delivery or execution, invoicing and payment.',
      fields: [
        F('ContractID', 'ID', 'id'), F('OppID', 'Opportunity', 'ref', { ref: 'Opportunities' }), F('ClientPO', 'Client PO / contract no.', 'text', { w: 22 }),
        F('Title', 'Title', 'text', { req: 1, w: 40 }), F('Department', 'Department', 'list', { list: 'Department', req: 1 }),
        F('ClientID', 'Client', 'ref', { ref: 'Accounts' }), F('ClientName', 'Client name', 'text', { calc: 1, w: 26 }),
        F('AwardDate', 'Award date', 'date'), F('ValueKWD', 'Contract value KWD', 'money'), F('CostKWD', 'Cost KWD', 'money'),
        F('MarginKWD', 'Margin KWD', 'money', { calc: 1 }), F('PrincipalID', 'Principal / subcontractor', 'ref', { ref: 'Principals' }),
        F('PrincipalName', 'Principal name', 'text', { calc: 1 }), F('PrincipalPO', 'Our PO to principal', 'text'), F('Incoterm', 'Incoterm', 'list', { list: 'Incoterm' }),
        F('DeliveryDue', 'Delivery / completion due', 'date'), F('ETD', 'ETD', 'date'), F('ETA', 'ETA', 'date'), F('ProgressPct', 'Progress %', 'pct'),
        F('Status', 'Status', 'list', { list: 'ContractStatus', req: 1 }), F('InvoiceNo', 'Invoice no.', 'text'), F('InvoiceDate', 'Invoice date', 'date'),
        F('PaymentDue', 'Payment due', 'date'), F('PaidKWD', 'Paid KWD', 'money'), F('Retention', 'Retention / bonds', 'text'),
        F('NextAction', 'Next action', 'text', { w: 36 }), F('NextActionDate', 'Next action date', 'date'), F('Notes', 'Notes', 'long', { w: 50 }),
        F('Created', 'Created', 'date', { calc: 1 }), F('Updated', 'Updated', 'date', { calc: 1 }),
      ] },
    { name: 'Prequal', prefix: 'REG', icon: '✅', label: 'Prequal & Vendor Reg.', singular: 'Registration', title: 'Authority', sub: ['Category', 'Status'],
      help: 'Vendor registrations and prequalifications (KOC, KNPC, KIPIC, KJO, MEW, CAPT, contractors).',
      fields: [
        F('RegID', 'ID', 'id'), F('Authority', 'Authority / company', 'text', { req: 1, w: 26 }), F('AccountID', 'Linked account', 'ref', { ref: 'Accounts' }),
        F('Department', 'Department', 'list', { list: 'Department' }), F('Category', 'Category / product codes', 'text', { w: 30 }),
        F('Portal', 'Portal / URL', 'url'), F('Status', 'Status', 'list', { list: 'PrequalStatus', req: 1 }), F('SubmittedDate', 'Submitted', 'date'),
        F('ApprovedDate', 'Approved', 'date'), F('ExpiryDate', 'Expiry', 'date'), F('VendorCode', 'Vendor code', 'text'),
        F('PendingDocs', 'Pending documents', 'long', { w: 40 }), F('NextAction', 'Next action', 'text', { w: 30 }), F('NextActionDate', 'Next action date', 'date'),
        F('Notes', 'Notes', 'long', { w: 40 }), F('Updated', 'Updated', 'date', { calc: 1 }),
      ] },
    { name: 'References', prefix: 'PRJ', icon: '🏗️', label: 'Track Record', singular: 'Reference project', title: 'ProjectName', sub: ['Department', 'Year'],
      help: 'Completed projects for the company profile and prequalification (sheet metal, HVAC, trading).',
      fields: [
        F('RefID', 'ID', 'id'), F('ProjectName', 'Project', 'text', { req: 1, w: 36 }), F('Department', 'Department', 'list', { list: 'Department', req: 1 }),
        F('Client', 'Client / owner', 'text', { w: 24 }), F('MainContractor', 'Main contractor', 'text'), F('Location', 'Location', 'text'),
        F('Year', 'Year', 'num'), F('Scope', 'Scope of work', 'long', { w: 50 }), F('ValueKWD', 'Value KWD', 'money'),
        F('CompletionCert', 'Completion certificate', 'list', { list: 'YesNo' }), F('Photos', 'Photos / docs link', 'url'), F('Notes', 'Notes', 'long', { w: 40 }),
      ] },
    { name: 'MarketIntel', prefix: 'MI', icon: '📊', label: 'Market Intel', singular: 'Tender intel', title: 'Title', sub: ['Authority', 'AwardedTo'],
      help: 'Public tenders and awards: who is building what. Use it to pick targets for each department.',
      fields: [
        F('IntelID', 'ID', 'id'), F('TenderNo', 'Tender no.', 'text', { w: 20 }), F('Title', 'Title', 'long', { req: 1, w: 50 }),
        F('Authority', 'Authority / owner', 'text', { w: 18 }), F('Location', 'Location', 'text'), F('Sector', 'Sector', 'list', { list: 'Sector' }),
        F('PublishedDate', 'Published', 'date'), F('ClosingDate', 'Closing', 'date'), F('Status', 'Status', 'list', { list: 'IntelStatus' }),
        F('ValueKWD', 'Value KWD', 'money'), F('AwardedTo', 'Awarded to / bidders', 'text', { w: 30 }), F('AwardedAccountID', 'Winner account', 'ref', { ref: 'Accounts' }),
        F('OurAngle', 'Our angle (what we can sell)', 'long', { w: 40 }), F('Departments', 'Relevant departments', 'multi', { list: 'Department' }),
        F('Source', 'Source', 'text'), F('Notes', 'Notes', 'long', { w: 50 }),
      ] },
    { name: 'Documents', prefix: 'DOC', icon: '📄', label: 'Documents', singular: 'Document', title: 'Title', sub: ['Type', 'Created'],
      help: 'Research reports, proposals and links. Files live in OneDrive (Al-Maamoun CRM/Documents) and open inside the app.',
      fields: [
        F('DocID', 'ID', 'id'), F('Title', 'Title', 'text', { req: 1, w: 50 }), F('Type', 'Type', 'list', { list: 'DocType' }),
        F('Links', 'Linked records (Table:ID; …)', 'text', { w: 40 }), F('Summary', 'Summary', 'long', { w: 60 }),
        F('FilePath', 'OneDrive file path', 'text', { w: 40 }), F('URL', 'Link / web URL', 'url', { w: 40 }),
        F('Created', 'Created', 'date', { calc: 1 }), F('Updated', 'Updated', 'date', { calc: 1 }),
      ] },
    { name: 'FX', prefix: '', icon: '💱', label: 'FX Rates', singular: 'Rate', title: 'Currency', sub: ['KWDPerUnit'], system: 1,
      help: 'KWD value of 1 unit of each currency. Update when rates move.',
      fields: [F('Currency', 'Currency', 'text', { req: 1 }), F('KWDPerUnit', 'KWD per 1 unit', 'num', { req: 1 }), F('UpdatedOn', 'Updated on', 'date')] },
    { name: 'Log', prefix: '', icon: '🧾', label: 'Change Log', singular: 'Log entry', title: 'Summary', sub: ['Timestamp', 'Source'], system: 1, readonly: 1,
      help: 'Automatic history of changes made through the app and brain dumps.',
      fields: [F('Timestamp', 'Timestamp', 'text', { w: 20 }), F('Source', 'Source', 'text'), F('Table', 'Table', 'text'), F('RecordID', 'Record', 'text'), F('Action', 'Action', 'text'), F('Summary', 'Summary', 'long', { w: 70 })] },
  ];
  const T = {}; SCHEMA.forEach(s => { T[s.name] = s; s.idKey = s.fields[0].t === 'id' ? s.fields[0].k : null; s.fmap = {}; s.fields.forEach(f => s.fmap[f.k] = f); });

  const DEFAULT_FX = [['KWD', 1], ['USD', 0.307], ['EUR', 0.335], ['GBP', 0.39], ['CNY', 0.0425], ['INR', 0.00355], ['AED', 0.0836], ['SAR', 0.0818], ['JPY', 0.00205], ['KRW', 0.00022]];

  // ---------- helpers ----------
  const pad = (n, w) => String(n).padStart(w, '0');
  function todayISO() { const d = new Date(); return d.getFullYear() + '-' + pad(d.getMonth() + 1, 2) + '-' + pad(d.getDate(), 2); }
  function nowStamp() { const d = new Date(); return todayISO() + ' ' + pad(d.getHours(), 2) + ':' + pad(d.getMinutes(), 2); }
  function isBlank(v) { return v === null || v === undefined || (typeof v === 'string' && v.trim() === ''); }
  function num(v) { if (isBlank(v)) return null; if (typeof v === 'number') return v; const n = parseFloat(String(v).replace(/[^0-9.\-]/g, '')); return isNaN(n) ? null : n; }
  function round(n, d) { if (n === null || n === undefined || isNaN(n)) return null; const p = Math.pow(10, d); return Math.round(n * p) / p; }

  function toISO(v) {
    if (isBlank(v)) return '';
    if (v instanceof Date) { if (isNaN(v)) return ''; return v.getUTCFullYear() + '-' + pad(v.getUTCMonth() + 1, 2) + '-' + pad(v.getUTCDate(), 2); }
    if (typeof v === 'number') { const d = new Date(Math.round((v - 25569) * 86400000)); return toISO(d); }
    const s = String(v).trim();
    let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/); if (m) return m[1] + '-' + pad(m[2], 2) + '-' + pad(m[3], 2);
    m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})/); if (m) { let y = +m[3]; if (y < 100) y += 2000; return y + '-' + pad(m[2], 2) + '-' + pad(m[1], 2); }
    const d = new Date(s); if (!isNaN(d)) return d.getFullYear() + '-' + pad(d.getMonth() + 1, 2) + '-' + pad(d.getDate(), 2);
    return s;
  }
  function isoToDate(s) { const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})$/); return m ? new Date(Date.UTC(+m[1], +m[2] - 1, +m[3])) : null; }
  function daysFromToday(iso) { const d = isoToDate(iso); if (!d) return null; const t = isoToDate(todayISO()); return Math.round((d - t) / 86400000); }

  // Normalise company/person names for matching ("Al-Ghanim Int'l Co. W.L.L" ~ "alghanim intl")
  const STOP = ['co', 'company', 'llc', 'wll', 'w', 'l', 'kscc', 'kscp', 'ksc', 'k', 's', 'c', 'est', 'group', 'general', 'trading', 'contracting', 'and', 'for', 'the', 'ltd', 'limited', 'closed', 'joint', 'stock', 'inc', 'corp', 'corporation', 'international', 'intl', 'construction', 'engineering', 'projects', 'sae', 'pjsc', 'kuwait', 'al'];
  function norm(s) { return String(s || '').toLowerCase().replace(/&/g, ' and ').replace(/[^a-z0-9؀-ۿ ]+/g, ' ').replace(/\s+/g, ' ').trim(); }
  function normName(s) { const w = norm(s).split(' ').filter(x => x && !STOP.includes(x)); return w.length ? w.join(' ') : norm(s); }

  function emptyModel() {
    const m = { tables: {}, lists: JSON.parse(JSON.stringify(DEFAULT_LISTS)), meta: { version: VERSION } };
    SCHEMA.forEach(s => m.tables[s.name] = []);
    m.tables.FX = DEFAULT_FX.map(([c, r]) => ({ Currency: c, KWDPerUnit: r, UpdatedOn: todayISO() }));
    return m;
  }

  function nextId(model, table) {
    const s = T[table]; if (!s.idKey) return '';
    let max = 0; const re = new RegExp('^' + s.prefix + '-(\\d+)$');
    model.tables[table].forEach(r => { const m = String(r[s.idKey] || '').match(re); if (m) max = Math.max(max, +m[1]); });
    return s.prefix + '-' + pad(max + 1, 4);
  }
  function byId(model, table, id) { const s = T[table]; if (!id) return null; return model.tables[table].find(r => r[s.idKey] === id) || null; }
  function labelOf(model, table, id) { const r = byId(model, table, id); if (!r) return id || ''; return r[T[table].title] || id; }
  function splitIds(v) { return String(v || '').split(/[;,]/).map(x => x.trim()).filter(Boolean); }

  // ---------- derived fields ----------
  function fxRate(model, cur) { if (!cur || cur === 'KWD') return 1; const r = model.tables.FX.find(x => x.Currency === cur); return r ? num(r.KWDPerUnit) : null; }

  function recompute(model) {
    const tb = model.tables;
    const nm = (t, id) => { const r = byId(model, t, id); return r ? (r[T[t].title] || '') : ''; };
    tb.Contacts.forEach(c => { if (c.AccountID) c.AccountName = nm('Accounts', c.AccountID) || c.AccountName; });
    tb.Interactions.forEach(a => {
      if (a.AccountID) a.AccountName = nm('Accounts', a.AccountID) || a.AccountName;
      const ids = splitIds(a.ContactIDs); if (ids.length) a.ContactNames = ids.map(i => nm('Contacts', i) || i).join('; ');
    });
    // last contact per contact
    const last = {};
    tb.Interactions.forEach(a => { if (!a.Date || a.Status === 'Cancelled') return; splitIds(a.ContactIDs).forEach(i => { if (!last[i] || a.Date > last[i]) last[i] = a.Date; }); });
    tb.Contacts.forEach(c => { if (last[c.ContactID]) c.LastContact = last[c.ContactID]; });
    tb.Items.forEach(it => {
      if (it.PrincipalID) it.PrincipalName = nm('Principals', it.PrincipalID) || it.PrincipalName;
      const fx = fxRate(model, it.Currency || 'KWD'); it.FX = fx;
      const uc = num(it.UnitCost); it.UnitCostKWD = (uc !== null && fx) ? round(uc * fx, 3) : null;
      if (it.UnitCostKWD !== null && num(it.MarkupPct) !== null) it.UnitSellKWD = round(it.UnitCostKWD * (1 + num(it.MarkupPct) / 100), 3);
      const q = num(it.Qty) || 0;
      it.TotalSellKWD = num(it.UnitSellKWD) !== null ? round(num(it.UnitSellKWD) * q, 3) : null;
      it.TotalCostKWD = it.UnitCostKWD !== null ? round(it.UnitCostKWD * q, 3) : null;
    });
    tb.SupplierQuotes.forEach(q => {
      if (q.PrincipalID) q.PrincipalName = nm('Principals', q.PrincipalID) || q.PrincipalName;
      const fx = fxRate(model, q.Currency || 'KWD'); const a = num(q.Amount); q.AmountKWD = (a !== null && fx) ? round(a * fx, 3) : null;
    });
    tb.Opportunities.forEach(o => {
      if (o.ClientID) o.ClientName = nm('Accounts', o.ClientID) || o.ClientName;
      const items = tb.Items.filter(i => i.OppID === o.OppID);
      const sell = items.reduce((s, i) => s + (num(i.TotalSellKWD) || 0), 0), cost = items.reduce((s, i) => s + (num(i.TotalCostKWD) || 0), 0);
      if (items.length && sell) o.ValueKWD = round(sell, 3);
      if (items.length && cost) o.CostKWD = round(cost, 3);
      const v = num(o.ValueKWD), c = num(o.CostKWD);
      o.MarginPct = (v && c !== null) ? round((v - c) / v * 100, 1) : null;
      const p = isBlank(o.Probability) ? (STAGE_PROB[o.Stage] ?? null) : num(o.Probability);
      o.WeightedKWD = (v !== null && p !== null) ? round(v * p / 100, 3) : null;
      if (isBlank(o.Archived)) o.Archived = 'No';
    });
    tb.Contracts.forEach(k => {
      if (k.ClientID) k.ClientName = nm('Accounts', k.ClientID) || k.ClientName;
      if (k.PrincipalID) k.PrincipalName = nm('Principals', k.PrincipalID) || k.PrincipalName;
      const v = num(k.ValueKWD), c = num(k.CostKWD); k.MarginKWD = (v !== null && c !== null) ? round(v - c, 3) : null;
    });
    return model;
  }

  function suggestOfferRef(model, dept) {
    const code = DEPT_CODE[dept] || 'GN'; const yy = String(new Date().getFullYear()).slice(2);
    const re = new RegExp('^AMG-' + code + '-' + yy + '-(\\d+)$'); let max = 0;
    model.tables.Opportunities.forEach(o => { const m = String(o.OfferRef || '').match(re); if (m) max = Math.max(max, +m[1]); });
    return 'AMG-' + code + '-' + yy + '-' + pad(max + 1, 3);
  }

  // ---------- record operations ----------
  function cleanValue(f, v) {
    if (v === undefined) return undefined;
    if (isBlank(v)) return '';
    switch (f.t) {
      case 'date': return toISO(v);
      case 'num': case 'money': case 'pct': { const n = num(v); return n === null ? '' : n; }
      default: return typeof v === 'string' ? v.trim() : v;
    }
  }
  function addLog(model, source, table, id, action, summary) {
    model.tables.Log.push({ Timestamp: nowStamp(), Source: source, Table: table, RecordID: id, Action: action, Summary: String(summary || '').slice(0, 500) });
  }
  function insertRecord(model, table, data, source) {
    const s = T[table]; const r = {};
    s.fields.forEach(f => { const v = cleanValue(f, data[f.k]); r[f.k] = v === undefined ? '' : v; });
    if (s.idKey && !r[s.idKey]) r[s.idKey] = nextId(model, table);
    const t = todayISO(); if (s.fmap.Created && !r.Created) r.Created = t; if (s.fmap.Updated) r.Updated = t;
    if (s.fmap.Active && !r.Active) r.Active = 'Yes';
    if (table === 'Interactions' && !r.Status) r.Status = r.NextAction ? 'Open' : 'Done';
    if (table === 'Opportunities' && !r.Archived) r.Archived = 'No';
    model.tables[table].push(r);
    addLog(model, source || 'App', table, s.idKey ? r[s.idKey] : r[s.title], 'Insert', r[s.title]);
    return r;
  }
  function updateRecord(model, table, row, data, source) {
    const s = T[table]; const changes = [];
    Object.keys(data).forEach(k => {
      let append = false, key = k; if (k.endsWith('+')) { append = true; key = k.slice(0, -1); }
      const f = s.fmap[key]; if (!f || f.t === 'id') return;
      let v = cleanValue(f, data[k]);
      if (append) { if (isBlank(v)) return; v = (isBlank(row[key]) ? '' : row[key] + '\n') + '[' + todayISO() + '] ' + v; }
      if (String(row[key] ?? '') !== String(v ?? '')) { changes.push(key); row[key] = v; }
    });
    if (changes.length) {
      if (s.fmap.Updated) row.Updated = todayISO();
      addLog(model, source || 'App', table, s.idKey ? row[s.idKey] : row[s.title], 'Update', changes.join(', '));
    }
    return changes;
  }

  // ---------- Brain-dump changesets ----------
  // { "crm_changeset": 1, "source": "...", "ops": [ { op: insert|update|upsert, table, key?, match?, data } ] }
  // data values may reference earlier ops by "@key" (resolved to that record's ID). "Notes+" appends a dated line.
  const ACR_SKIP = ['llc', 'wll', 'w', 'l', 'kscc', 'ksc', 'kscp', 'al', 'and', 'the', 'for', 'of', 'el'];
  function acronymMatch(r, want) {
    const w = norm(want).replace(/ /g, ''); if (!w || w.length < 2 || w.length > 7) return false;
    if (norm(r.ShortName).replace(/ /g, '') === w) return true;
    const ini = norm(r.Name).split(' ').filter(x => x && !ACR_SKIP.includes(x)).map(x => x[0]).join('');
    const ini2 = norm(r.Name).split(' ').filter(x => x && !ACR_SKIP.includes(x) && !['co', 'company'].includes(x)).map(x => x[0]).join('');
    return ini === w || ini2 === w || norm(r.Name).split(' ').includes(w);
  }
  function findMatches(model, table, match) {
    const rows = model.tables[table]; const keys = Object.keys(match || {});
    if (!keys.length) return [];
    return rows.filter(r => keys.every(k => {
      const want = match[k], have = r[k];
      if (isBlank(want)) return isBlank(have);
      const f = T[table].fmap[k];
      if (f && (f.t === 'id' || f.t === 'ref')) return String(have || '').toUpperCase() === String(want).toUpperCase();
      if (k === 'Name' && T[table].fmap.ShortName && acronymMatch(r, want)) return true;
      if (k === 'FullName' || k === 'ContactName') { // people: exact match only (ignoring case, spaces, punctuation)
        const ca = String(have || '').toLowerCase().replace(/[^a-z0-9\u0600-\u06ff]/g, ''), cb = String(want || '').toLowerCase().replace(/[^a-z0-9\u0600-\u06ff]/g, '');
        return !!ca && ca === cb;
      }
      if (['Name', 'ClientName', 'AccountName', 'Authority', 'PrincipalName', 'ShortName', 'ProjectName'].includes(k)) {
        const ca = String(have || '').toLowerCase().replace(/[^a-z0-9\u0600-\u06ff]/g, ''), cb = String(want || '').toLowerCase().replace(/[^a-z0-9\u0600-\u06ff]/g, '');
        if (ca && ca === cb) return true;
        const a = normName(have), b = normName(want); if (!a || !b) return false;
        return a === b || (Math.min(a.length, b.length) >= 5 && (a.includes(b) || b.includes(a)));
      }
      return norm(have) === norm(want);
    }));
  }

  function planChangeset(model, cs) {
    if (typeof cs === 'string') { cs = JSON.parse(cs.replace(/^```(json)?/m, '').replace(/```\s*$/m, '')); }
    if (!cs || !Array.isArray(cs.ops)) throw new Error('Not a CRM changeset: missing "ops" array.');
    const work = JSON.parse(JSON.stringify(model)); // dry run on a copy
    SCHEMA.forEach(t => { if (!work.tables[t.name]) work.tables[t.name] = []; });
    Object.keys(DEFAULT_LISTS).forEach(k => { if (!work.lists[k]) work.lists[k] = DEFAULT_LISTS[k].slice(); });
    const keyMap = {}; const plan = [];
    const resolve = (v) => {
      if (typeof v !== 'string' || !v.includes('@')) return v;
      return v.split(/\s*[;,]\s*/).map(p => p.startsWith('@') ? (keyMap[p.slice(1)] || p) : p).join('; ');
    };
    cs.ops.forEach((op, i) => {
      const item = { i, op: op.op, table: op.table, key: op.key, status: 'ok', action: '', id: '', title: '', changes: [], error: '' };
      try {
        const s = T[op.table]; if (!s || s.readonly) throw new Error('Unknown table "' + op.table + '"');
        const data = {}; Object.keys(op.data || {}).forEach(k => {
          data[k] = (k === 'Links' || k === 'Links+') && typeof op.data[k] === 'string' ? op.data[k].replace(/@([A-Za-z0-9_]+)/g, (m0, kk) => keyMap[kk] || m0) : resolve(op.data[k]);
        });
        if (op.table === 'Documents' && typeof op.content === 'string') item.content = op.content;
        const match = {}; Object.keys(op.match || {}).forEach(k => { match[k] = resolve(op.match[k]); });
        const unknown = Object.keys(data).map(k => k.replace(/\+$/, '')).filter(k => !s.fmap[k]);
        if (unknown.length) item.warn = 'Ignored unknown fields: ' + unknown.join(', ');
        Object.values(data).concat(Object.values(match)).forEach(v => { if (typeof v === 'string' && /(^|; |:)@\w/.test(v)) throw new Error('Unresolved reference ' + v); });
        let row = null;
        if (op.op === 'delete') {
          const m = findMatches(work, op.table, match);
          if (m.length !== 1) throw new Error(m.length ? m.length + ' records match ' + JSON.stringify(match) + '; delete needs exactly one' : 'No record matches ' + JSON.stringify(match));
          row = m[0]; const id = s.idKey ? row[s.idKey] : '';
          // repoint references (merge) or refuse if still referenced
          const target = op.reassignTo ? resolve(op.reassignTo) : '';
          if (target && !byId(work, op.table, target)) throw new Error('reassignTo ' + target + ' not found');
          let refs = 0;
          if (id) SCHEMA.forEach(t2 => t2.fields.forEach(f => {
            if (f.ref !== op.table) return;
            work.tables[t2.name].forEach(r2 => {
              if (f.t === 'ref' && r2[f.k] === id) { refs++; if (target) r2[f.k] = target; }
              if (f.t === 'refs' && splitIds(r2[f.k]).includes(id)) { refs++; if (target) r2[f.k] = splitIds(r2[f.k]).map(x => x === id ? target : x).filter((x, i, a) => a.indexOf(x) === i).join('; '); }
            });
          }));
          if (refs && !target) throw new Error(id + ' is linked from ' + refs + ' record(s). Add "reassignTo":"<kept ID>" to merge them into the record you keep.');
          const arr = work.tables[op.table]; arr.splice(arr.indexOf(row), 1);
          addLog(work, 'Brain dump', op.table, id, 'Delete', (row[s.title] || '') + (target ? ' (merged into ' + target + ', ' + refs + ' links moved)' : ''));
          item.action = 'delete'; item.id = id; item.title = row[s.title] || '';
          item.changes = target ? [{ field: 'merged into', from: '', to: target + ' (' + refs + ' links moved)' }] : [];
          if (op.key) keyMap[op.key] = target || id;
          plan.push(item); return;
        }
        if (op.op === 'update' || op.op === 'upsert') {
          const m = findMatches(work, op.table, match);
          if (m.length > 1) throw new Error(m.length + ' records match ' + JSON.stringify(match) + ': ' + m.slice(0, 4).map(r => r[s.idKey] + ' ' + r[s.title]).join(' | '));
          if (m.length === 1) row = m[0];
          else if (op.op === 'update') throw new Error('No record matches ' + JSON.stringify(match));
        } else if (op.op !== 'insert') throw new Error('Unknown op "' + op.op + '"');
        if (row) {
          const before = JSON.parse(JSON.stringify(row));
          const ch = updateRecord(work, op.table, row, data, 'Brain dump');
          item.action = ch.length ? 'update' : 'no change';
          item.changes = ch.map(k => ({ field: k, from: before[k], to: row[k] }));
        } else {
          if (op.table === 'Contacts' && match.FullName) {
            const first = norm(match.FullName).split(' ').filter(w => !['eng', 'mr', 'dr', 'ms', 'mrs'].includes(w))[0];
            const sim = first ? work.tables.Contacts.filter(c => norm(c.FullName).split(' ').includes(first)) : [];
            if (sim.length) item.warn = (item.warn ? item.warn + ' · ' : '') + 'Similar existing contact: ' + sim.slice(0, 3).map(c => c.ContactID + ' ' + c.FullName + (c.AccountName ? ' (' + c.AccountName + ')' : '')).join(', ') + '. Creating a new one; untick if it is the same person.';
          }
          const ins = Object.assign({}, match, data);
          s.fields.filter(f => f.req && f.t !== 'id' && isBlank(ins[f.k])).forEach(f => { if (!(op.table === 'Opportunities' && f.k === 'Stage')) throw new Error('Missing required field ' + f.k); });
          if (op.table === 'Opportunities' && isBlank(ins.Stage)) ins.Stage = 'RFQ Received';
          if (op.table === 'SupplierQuotes' && isBlank(ins.Status)) ins.Status = 'Sent';
          if (op.table === 'Contracts' && isBlank(ins.Status)) ins.Status = 'Awarded';
          if (op.table === 'Prequal' && isBlank(ins.Status)) ins.Status = 'In Progress';
          row = insertRecord(work, op.table, ins, 'Brain dump');
          item.action = 'insert';
          item.changes = Object.keys(ins).filter(k => !isBlank(row[k.replace(/\+$/, '')])).map(k => ({ field: k, from: '', to: row[k.replace(/\+$/, '')] }));
        }
        item.id = s.idKey ? row[s.idKey] : ''; item.title = row[s.title] || '';
        if (op.key) keyMap[op.key] = item.id;
      } catch (e) { item.status = 'error'; item.error = e.message; }
      plan.push(item);
    });
    recompute(work);
    return { source: cs.source || 'Brain dump', plan, result: work, errors: plan.filter(p => p.status === 'error').length };
  }

  // ---------- Snapshot for Claude (so brain dumps match existing records) ----------
  function snapshot(model) {
    const tb = model.tables, pick = (rows, f) => rows.map(f);
    return JSON.stringify({
      crm_snapshot: 1, date: todayISO(),
      accounts: pick(tb.Accounts.filter(a => a.Active !== 'No'), a => [a.AccountID, a.Name, a.ShortName || ''].filter(Boolean).join(' | ')),
      contacts: pick(tb.Contacts.filter(c => c.Active !== 'No'), c => [c.ContactID, c.FullName, c.AccountName, c.Title].filter(Boolean).join(' | ')),
      principals: pick(tb.Principals, p => [p.PrincipalID, p.Name, p.Country].filter(Boolean).join(' | ')),
      open_opportunities: pick(tb.Opportunities.filter(o => o.Archived !== 'Yes' && !CLOSED_STAGES.includes(o.Stage)), o => [o.OppID, o.ClientRef, o.Title, o.ClientName, o.Stage].filter(Boolean).join(' | ')),
      open_contracts: pick(tb.Contracts.filter(k => !['Paid', 'Closed', 'Cancelled'].includes(k.Status)), k => [k.ContractID, k.ClientPO, k.Title, k.Status].filter(Boolean).join(' | ')),
      prequal: pick(tb.Prequal, r => [r.RegID, r.Authority, r.Category, r.Status].filter(Boolean).join(' | ')),
    });
  }

  // ---------- Excel read ----------
  function cellVal(cell) {
    let v = cell.value;
    if (v === null || v === undefined) return '';
    if (v instanceof Date) return v;
    if (typeof v === 'object') {
      if (v.richText) return v.richText.map(t => t.text).join('');
      if (v.text !== undefined) return typeof v.text === 'object' && v.text.richText ? v.text.richText.map(t => t.text).join('') : v.text; // hyperlink
      if (v.result !== undefined) return v.result; // formula
      if (v.error) return '';
      return String(v);
    }
    return v;
  }

  async function readWorkbook(ExcelJS, buffer) {
    const wb = new ExcelJS.Workbook(); await wb.xlsx.load(buffer);
    const model = emptyModel(); model.tables.FX = [];
    const listWs = wb.getWorksheet('Lists');
    if (listWs) {
      const hdr = listWs.getRow(1); const lists = {};
      hdr.eachCell((c, col) => { const name = String(cellVal(c)).trim(); if (!name) return; const vals = []; for (let r = 2; r <= listWs.rowCount; r++) { const v = cellVal(listWs.getCell(r, col)); if (!isBlank(v)) vals.push(String(v).trim()); } lists[name] = vals; });
      Object.keys(lists).forEach(k => { if (lists[k].length) model.lists[k] = lists[k]; });
    }
    SCHEMA.forEach(s => {
      const ws = wb.getWorksheet(s.name); if (!ws) { if (s.name === 'FX') model.tables.FX = emptyModel().tables.FX; return; }
      const colOf = {}; ws.getRow(1).eachCell((c, col) => { const h = String(cellVal(c)).trim(); const f = s.fields.find(x => x.k === h || x.label === h); if (f) colOf[f.k] = col; });
      const rows = [];
      for (let r = 2; r <= ws.rowCount; r++) {
        const row = {}; let any = false;
        s.fields.forEach(f => {
          const col = colOf[f.k]; let v = col ? cellVal(ws.getCell(r, col)) : '';
          if (f.t === 'date') v = toISO(v); else if (['num', 'money', 'pct'].includes(f.t)) { const n = num(v); v = n === null ? (isBlank(v) ? '' : v) : n; } else if (v instanceof Date) v = toISO(v); else v = isBlank(v) ? '' : String(v);
          if (!isBlank(v)) any = true; row[f.k] = v;
        });
        if (any) rows.push(row);
      }
      model.tables[s.name] = rows;
    });
    if (!model.tables.FX.length) model.tables.FX = emptyModel().tables.FX;
    return recompute(model);
  }

  // ---------- Excel write ----------
  const COLORS = { navy: 'FF1F3A5F', teal: 'FF0F766E', light: 'FFF1F5F9', white: 'FFFFFFFF', amber: 'FFFEF3C7', red: 'FFFEE2E2', green: 'FFDCFCE7', grey: 'FF64748B' };
  const colLetter = (n) => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };

  async function writeWorkbook(ExcelJS, model) {
    recompute(model);
    const wb = new ExcelJS.Workbook();
    wb.creator = 'Al-Maamoun CRM'; wb.created = new Date(); wb.calcProperties.fullCalcOnLoad = true;

    // Lists sheet first so validations can reference it
    const listNames = Object.keys(model.lists);
    const listRef = {};
    const dash = wb.addWorksheet('Dashboard', { properties: { tabColor: { argb: COLORS.teal } } });

    SCHEMA.forEach(s => {
      const ws = wb.addWorksheet(s.name, { properties: { tabColor: { argb: s.system ? COLORS.grey : COLORS.navy } }, views: [{ state: 'frozen', xSplit: 1, ySplit: 1 }] });
      const rows = model.tables[s.name];
      const cols = s.fields.map(f => ({ name: f.k, filterButton: true }));
      const data = rows.map(r => s.fields.map(f => {
        const v = r[f.k];
        if (isBlank(v)) return null;
        if (f.t === 'date') return isoToDate(v) || v;
        if (['num', 'money', 'pct'].includes(f.t)) { const n = num(v); return n === null ? String(v) : n; }
        return String(v);
      }));
      if (!data.length) data.push(s.fields.map(() => null));
      ws.addTable({ name: 'tbl' + s.name, ref: 'A1', headerRow: true, totalsRow: false, style: { theme: 'TableStyleMedium2', showRowStripes: true }, columns: cols, rows: data });
      s.fields.forEach((f, i) => {
        const col = ws.getColumn(i + 1);
        col.width = f.w || (f.t === 'id' ? 11 : f.t === 'date' ? 12 : ['money', 'num', 'pct'].includes(f.t) ? 13 : f.t === 'long' ? 40 : 18);
        if (f.t === 'date') col.numFmt = 'dd-mmm-yyyy';
        if (f.t === 'money') col.numFmt = '#,##0.000';
        if (f.t === 'pct') col.numFmt = '0.0';
        if (f.t === 'long') col.alignment = { wrapText: true, vertical: 'top' };
        const hc = ws.getCell(1, i + 1); hc.note = f.label + (f.calc ? ' (calculated by the app)' : '') + (f.list ? ' — list: ' + f.list : '') + (f.ref ? ' — ID from ' + f.ref : '');
      });
      ws.getRow(1).height = 22;
    });

    const lws = wb.addWorksheet('Lists', { properties: { tabColor: { argb: COLORS.grey } } });
    listNames.forEach((name, i) => {
      const col = i + 1; lws.getCell(1, col).value = name; lws.getCell(1, col).font = { bold: true, color: { argb: COLORS.white } };
      lws.getCell(1, col).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.navy } };
      model.lists[name].forEach((v, j) => { lws.getCell(j + 2, col).value = v; });
      lws.getColumn(col).width = Math.max(14, name.length + 4, ...model.lists[name].map(v => v.length + 2));
      listRef[name] = 'Lists!$' + colLetter(col) + '$2:$' + colLetter(col) + '$' + (model.lists[name].length + 1 + 20); // +20 spare rows for new values
    });
    lws.getCell(1, listNames.length + 2).value = 'Add new dropdown values under any column (no blank gaps). The app and the sheets pick them up.';

    // Data validation (dropdowns) on list columns, for the data rows plus room to grow
    SCHEMA.forEach(s => {
      const ws = wb.getWorksheet(s.name); const last = Math.max(model.tables[s.name].length + 1, 2) + 300;
      s.fields.forEach((f, i) => {
        if (f.t === 'list' && listRef[f.list]) {
          const L = colLetter(i + 1);
          for (let r = 2; r <= last; r++) ws.getCell(L + r).dataValidation = { type: 'list', allowBlank: true, formulae: [listRef[f.list]], showErrorMessage: false };
        }
      });
    });

    // Dashboard (live Excel formulas over the tables)
    const col = (t, k) => { const i = T[t].fields.findIndex(f => f.k === k); return t + '!$' + colLetter(i + 1) + ':$' + colLetter(i + 1); };
    dash.getColumn(1).width = 34; for (let c = 2; c <= 6; c++) dash.getColumn(c).width = 18;
    dash.mergeCells('A1:F1'); const t1 = dash.getCell('A1'); t1.value = 'Al Maamoun Al Khalijia — BD, Sales & Trading CRM';
    t1.font = { size: 16, bold: true, color: { argb: COLORS.white } }; t1.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.navy } }; dash.getRow(1).height = 30;
    dash.getCell('A2').value = 'Live summary. Edit data in the app or in the sheets. Columns with IDs link records together; do not rename sheet names or header cells.';
    dash.getCell('A2').font = { italic: true, color: { argb: COLORS.grey } };
    const hdr = (r, vals) => vals.forEach((v, i) => { const c = dash.getCell(r, i + 1); c.value = v; c.font = { bold: true, color: { argb: COLORS.white } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.teal } }; });
    const depts = model.lists.Department;
    hdr(4, ['Pipeline by department'].concat(depts).concat(['Total']));
    const open = '"<>Won",' ; // helper not used directly
    const stageC = col('Opportunities', 'Stage'), deptC = col('Opportunities', 'Department'), archC = col('Opportunities', 'Archived'), valC = col('Opportunities', 'ValueKWD'), wC = col('Opportunities', 'WeightedKWD');
    const notClosed = `${stageC},"<>Won",${stageC},"<>Lost",${stageC},"<>No Bid",${stageC},"<>Cancelled",${archC},"<>Yes"`;
    const rowsDef = [
      ['Open opportunities (count)', d => `COUNTIFS(${deptC},"${d}",${notClosed})`, '0'],
      ['Open pipeline value (KWD)', d => `SUMIFS(${valC},${deptC},"${d}",${notClosed})`, '#,##0'],
      ['Weighted pipeline (KWD)', d => `SUMIFS(${wC},${deptC},"${d}",${notClosed})`, '#,##0'],
      ['Won (count)', d => `COUNTIFS(${deptC},"${d}",${stageC},"Won")`, '0'],
      ['Lost / no bid (count)', d => `COUNTIFS(${deptC},"${d}",${stageC},"Lost")+COUNTIFS(${deptC},"${d}",${stageC},"No Bid")`, '0'],
      ['Contract value (KWD)', d => `SUMIFS(${col('Contracts', 'ValueKWD')},${col('Contracts', 'Department')},"${d}")`, '#,##0'],
      ['Contract margin (KWD)', d => `SUMIFS(${col('Contracts', 'MarginKWD')},${col('Contracts', 'Department')},"${d}")`, '#,##0'],
    ];
    rowsDef.forEach((rd, i) => {
      const r = 5 + i; dash.getCell(r, 1).value = rd[0];
      depts.forEach((d, j) => { const c = dash.getCell(r, 2 + j); c.value = { formula: rd[1](d) }; c.numFmt = rd[2]; });
      const tc = dash.getCell(r, 2 + depts.length); tc.value = { formula: `SUM(${colLetter(2)}${r}:${colLetter(1 + depts.length)}${r})` }; tc.numFmt = rd[2]; tc.font = { bold: true };
      if (i % 2) for (let c = 1; c <= 2 + depts.length; c++) dash.getCell(r, c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.light } };
    });
    let r0 = 5 + rowsDef.length + 2;
    hdr(r0, ['Pipeline by stage', 'Count', 'Value (KWD)']);
    model.lists.Stage.forEach((st, i) => {
      const r = r0 + 1 + i; dash.getCell(r, 1).value = st;
      dash.getCell(r, 2).value = { formula: `COUNTIFS(${stageC},"${st}",${archC},"<>Yes")` };
      dash.getCell(r, 3).value = { formula: `SUMIFS(${valC},${stageC},"${st}",${archC},"<>Yes")` }; dash.getCell(r, 3).numFmt = '#,##0';
    });
    r0 = r0 + model.lists.Stage.length + 3;
    hdr(r0, ['Records', 'Count']);
    ['Accounts', 'Contacts', 'Principals', 'Interactions', 'Opportunities', 'Contracts', 'Prequal', 'References', 'MarketIntel'].forEach((t, i) => {
      const r = r0 + 1 + i; dash.getCell(r, 1).value = T[t].label; dash.getCell(r, 2).value = model.tables[t].length;
    });
    dash.getCell(r0 + 12, 1).value = 'Last saved: ' + nowStamp() + '  ·  CRM v' + VERSION;
    dash.getCell(r0 + 12, 1).font = { italic: true, color: { argb: COLORS.grey } };

    return wb.xlsx.writeBuffer();
  }

  function docsFor(model, table, id) { const tag = (table + ':' + id).toLowerCase(); return (model.tables.Documents || []).filter(d => String(d.Links || '').toLowerCase().split(/\s*;\s*/).includes(tag)); }
  const CRM = { docsFor, VERSION, SCHEMA, T, DEFAULT_LISTS, STAGE_PROB, CLOSED_STAGES, DEPT_CODE, emptyModel, readWorkbook, writeWorkbook, recompute, insertRecord, updateRecord,
    planChangeset, snapshot, nextId, byId, labelOf, splitIds, suggestOfferRef, fxRate, todayISO, nowStamp, toISO, daysFromToday, isBlank, num, norm, normName, findMatches, addLog };
  if (typeof module !== 'undefined' && module.exports) module.exports = CRM; else root.CRM = CRM;
})(typeof window !== 'undefined' ? window : globalThis);
