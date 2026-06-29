import React, { useState, useEffect, useRef } from 'react';
import {
  Shield, KeyRound, Fingerprint, Network, TerminalSquare, Bot, FolderLock,
  ServerCog, Cpu, GitBranch, CheckCircle2, XCircle, Clock, ArrowRight,
  Upload, Trash2, Send, ChevronRight, Lock, Unlock, Zap, ScrollText,
  UserCog, Workflow, FileCheck2, Settings2, AlertTriangle,
  Gauge, Activity, Download, Search, Grid3x3, Users, LayoutDashboard, Command,
  Waypoints, History, RotateCcw, Save, FileClock, Eye, UserPlus, Building2, BadgeCheck,
  Database, FileSpreadsheet, ArrowDownToLine, ArrowLeftRight,
  ShieldAlert, Radar, Siren, Crosshair, ShieldCheck, ChevronDown, Copy
} from 'lucide-react';
import { BarChart, Bar, PieChart, Pie, Cell, XAxis, YAxis, Tooltip, ResponsiveContainer, AreaChart, Area } from 'recharts';
import Papa from 'papaparse';
import * as XLSX from 'xlsx';

// ==========================================================
// CONFIG / SEED DATA
// ==========================================================
const INITIAL_DOCUMENTS = [
  { id: "doc-1", name: "omni.pdf", size: "2.4 MB", type: "application/pdf", uploadedAt: "4 months ago", chunks: 142, status: "Indexed", retentionDays: 90, confidentiality: "Restricted", summary: "Primary overview of the OmniBrain cognitive framework. Covers memory architecture, vector alignment, and real-time inference routing." },
  { id: "doc-2", name: "sample_ai_basics.pdf", size: "1.1 MB", type: "application/pdf", uploadedAt: "4 months ago", chunks: 58, status: "Indexed", retentionDays: 180, confidentiality: "Internal", summary: "Introductory documentation on neural networks, Transformer mechanisms, and attention score vectors." },
  { id: "doc-3", name: "sample_faq.pdf", size: "620 KB", type: "text/plain", uploadedAt: "4 months ago", chunks: 24, status: "Indexed", retentionDays: 30, confidentiality: "Public", summary: "FAQ on context window optimization, rate limiting strategies, and cache warming." },
  { id: "doc-4", name: "sample_omnibrain.pdf", size: "3.2 MB", type: "application/pdf", uploadedAt: "4 months ago", chunks: 210, status: "Indexed", retentionDays: 120, confidentiality: "Restricted", summary: "Detailed product spec, roadmap, and core feature listing for the OmniBrain agentic workspace." },
  { id: "doc-5", name: "test.txt", size: "15 KB", type: "text/plain", uploadedAt: "4 months ago", chunks: 4, status: "Indexed", retentionDays: 14, confidentiality: "Internal", summary: "Validation sentences, sample system triggers, and credential-formatting tests." }
];

const ENTERPRISE_ROLES = [
  { id: "ROLE_ADMIN", name: "System Administrator", scopes: ["read", "query", "write", "delete", "iam_configure", "bypass_sod"] },
  { id: "ROLE_COMPLIANCE", name: "Chief Compliance Officer", scopes: ["read", "query", "iam_configure", "audit_logs"] },
  { id: "ROLE_DATA_ENGINEER", name: "Lead Data Engineer", scopes: ["read", "query", "write", "generate_embeddings"] },
  { id: "ROLE_ANALYST", name: "Business Analyst", scopes: ["read", "query"] },
  { id: "ROLE_GUEST", name: "Guest Developer", scopes: [] }
];

const INITIAL_IAM_POLICY = `{
  "Version": "2026-06-24",
  "Statement": [
    {
      "Sid": "ReadAccessForAllRegistered",
      "Effect": "Allow",
      "Action": ["document:read", "document:query"],
      "Resource": ["*"],
      "Principal": { "Scopes": ["read"] }
    },
    {
      "Sid": "IngestionPrivileges",
      "Effect": "Allow",
      "Action": ["document:write", "document:generate_embeddings"],
      "Resource": ["*"],
      "Principal": { "Scopes": ["write", "generate_embeddings"] }
    },
    {
      "Sid": "DestructiveActionEnforcement",
      "Effect": "Allow",
      "Action": ["document:delete"],
      "Resource": ["doc-4", "doc-5"],
      "Principal": { "Scopes": ["delete"] }
    },
    {
      "Sid": "ExplicitDenyForGuest",
      "Effect": "Deny",
      "Action": ["document:delete", "document:write"],
      "Resource": ["*"],
      "Principal": { "Roles": ["ROLE_GUEST"] }
    }
  ]
}`;

const DEMO_ACCOUNTS = [
  { email: 'admin@omnibrain.net', password: 'omnibrain', name: 'S. Harsha · Platform Admin', roles: ['ROLE_ADMIN'] },
  { email: 'compliance@omnibrain.net', password: 'omnibrain', name: 'Alice Vance · Compliance', roles: ['ROLE_COMPLIANCE'] },
  { email: 'engineer@omnibrain.net', password: 'omnibrain', name: 'Bob Miller · Data Engineer', roles: ['ROLE_DATA_ENGINEER'] },
  { email: 'analyst@omnibrain.net', password: 'omnibrain', name: 'Gina Park · Analyst', roles: ['ROLE_ANALYST'] }
];

const SOD_RULES = [
  { id: "sod-1", title: "Engineer / Compliance conflict", roleA: "ROLE_DATA_ENGINEER", roleB: "ROLE_COMPLIANCE", severity: "High", desc: "One identity cannot modify content (Data Engineer) while holding audit clearance (Compliance) over the same pipeline." },
  { id: "sod-2", title: "Admin / Analyst segregation", roleA: "ROLE_ADMIN", roleB: "ROLE_ANALYST", severity: "Medium", desc: "Admin credentials should not be bundled onto daily read-only analyst runtimes." }
];

const ONBOARD_TEMPLATES = {
  'Engineering': { role: 'ROLE_DATA_ENGINEER', group: 'Lead Data Engineers', desc: 'Ingestion, embeddings, vector repo write access.' },
  'Compliance': { role: 'ROLE_COMPLIANCE', group: 'Compliance Officers', desc: 'Audit clearance and IAM policy review.' },
  'Analytics': { role: 'ROLE_ANALYST', group: 'Business Analysts', desc: 'Read-only access to cognitive outputs.' },
  'Security Admin': { role: 'ROLE_ADMIN', group: 'Platform Admins', desc: 'Full sovereign privileges (requires extra approval).' },
  'Contractor': { role: 'ROLE_GUEST', group: 'External Contractors', desc: 'Sandboxed, unauthenticated context.' }
};

const ONBOARD_STEPS_PER_TOOL = {
  okta: (e) => `Account provisioned · ${e}`,
  entra: (e) => `Hybrid directory synced · UPN ${e}`,
  sailpoint: (e, r) => `Birthright entitlements assigned · ${r}`,
  saviynt: () => `Risk baseline created · posture clean`,
  ping: () => `Federation profile registered`,
  forgerock: () => `Workforce join — CIAM step skipped`,
  cyberark: () => `Vault access scoped to role safe`
};

const IMPORT_SCHEMAS = {
  users: { label: 'Users / Lifecycle', icon: 'Users', fields: [
    { key: 'firstName', syn: ['firstname', 'first', 'givenname', 'fname'], req: true },
    { key: 'lastName', syn: ['lastname', 'last', 'surname', 'lname'], req: true },
    { key: 'email', syn: ['email', 'mail', 'login', 'upn', 'username'], req: false },
    { key: 'department', syn: ['department', 'dept', 'team', 'division', 'jobcode'], req: true },
    { key: 'role', syn: ['role', 'title', 'accessrole'], req: false },
    { key: 'status', syn: ['status', 'lifecycle', 'event', 'jmlstate', 'state'], req: false }
  ], sample: [['Jane', 'Doe', 'jane.doe@omnibrain.net', 'Engineering', 'ROLE_DATA_ENGINEER', 'Joiner'], ['Raj', 'Patel', 'raj.patel@omnibrain.net', 'Compliance', 'ROLE_COMPLIANCE', 'Active'], ['Sam', 'Lee', 'sam.lee@omnibrain.net', 'Contractor', 'ROLE_GUEST', 'Leaver']] },
  roles: { label: 'Roles', icon: 'Shield', fields: [
    { key: 'id', syn: ['id', 'roleid', 'role', 'name'], req: true },
    { key: 'name', syn: ['name', 'displayname', 'label', 'title'], req: false },
    { key: 'scopes', syn: ['scopes', 'scope', 'permissions', 'privileges', 'entitlements'], req: false }
  ], sample: [['ROLE_AUDITOR', 'Security Auditor', 'read query audit_logs'], ['ROLE_DEVOPS', 'Platform DevOps', 'read query write generate_embeddings']] },
  entitlements: { label: 'Entitlements', icon: 'BadgeCheck', fields: [
    { key: 'role', syn: ['role', 'roleid'], req: true },
    { key: 'scope', syn: ['scope', 'entitlement', 'permission', 'privilege'], req: true }
  ], sample: [['ROLE_AUDITOR', 'iam_configure'], ['ROLE_DEVOPS', 'delete']] },
  policies: { label: 'Provisioning policies', icon: 'FileCheck2', fields: [
    { key: 'sid', syn: ['sid', 'id', 'name', 'statement'], req: false },
    { key: 'effect', syn: ['effect', 'decision'], req: true },
    { key: 'action', syn: ['action', 'actions', 'operation'], req: true },
    { key: 'resource', syn: ['resource', 'resources', 'target', 'object'], req: true },
    { key: 'scopes', syn: ['scopes', 'scope'], req: false },
    { key: 'roles', syn: ['roles', 'principal', 'role'], req: false }
  ], sample: [['ImportedAuditRead', 'Allow', 'document:read', '*', 'audit_logs', ''], ['ImportedDenyContractorWrite', 'Deny', 'document:write|document:delete', '*', '', 'ROLE_GUEST']] },
  birthright: { label: 'Birthright rules', icon: 'Workflow', fields: [
    { key: 'department', syn: ['department', 'dept', 'jobcode', 'team'], req: true },
    { key: 'role', syn: ['role', 'roleid', 'grant'], req: true },
    { key: 'group', syn: ['group', 'adgroup', 'memberof'], req: false },
    { key: 'desc', syn: ['desc', 'description', 'notes'], req: false }
  ], sample: [['Data Science', 'ROLE_DATA_ENGINEER', 'Data Scientists', 'Model + embeddings access'], ['Audit', 'ROLE_COMPLIANCE', 'Auditors', 'Read-only audit clearance']] }
};

const normHeader = (h) => String(h || '').toLowerCase().replace(/[^a-z0-9]/g, '');
const autoMapColumns = (cols, target) => {
  const schema = IMPORT_SCHEMAS[target];
  const map = {};
  schema.fields.forEach(f => {
    const hit = cols.find(c => { const n = normHeader(c); return n === normHeader(f.key) || f.syn.includes(n) || f.syn.some(s => n.includes(s)); });
    map[f.key] = hit || '';
  });
  return map;
};
const normStatus = (s) => {
  const v = String(s || '').toLowerCase();
  if (/term|leav|offboard|disable|revoke/.test(v)) return 'Leaver';
  if (/mov|transfer|change/.test(v)) return 'Mover';
  if (/activ|enabled/.test(v)) return 'Active';
  return 'Joiner';
};
const splitMulti = (v) => String(v || '').split(/[\s,;|]+/).map(x => x.trim()).filter(Boolean);

const SUGGESTED_QUERIES = [
  "What is the core architecture of OmniBrain?",
  "Summarize key aspects of sample_ai_basics.pdf",
  "How are context windows optimized in the FAQ?",
  "Tell me how to integrate the Java Spring Boot LLM class"
];

const MOCK_KB = {
  "default": "OmniBrain parses documents (PDF, DOCX, TXT) in a Java Spring Boot backend, chunks them into semantic nodes, converts those to embeddings, and stores them in a vector index. On query it retrieves the most relevant chunks and grounds the language model's answer in them.",
  "what is the core architecture of omnibrain?": "OmniBrain's core is a Retrieval-Augmented Generation (RAG) system. In `omnibrain-backend`, documents are loaded, parsed, and embedded. The frontend queries the Spring Boot service (`LLM.java`), which retrieves the relevant chunks and feeds them into the model's context window to produce grounded answers.",
  "summarize key aspects of sample_ai_basics.pdf": "`sample_ai_basics.pdf` covers the foundations of modern AI: 1) neural network layers and backpropagation, 2) the Transformer architecture replacing RNNs, 3) scaled dot-product attention, and 4) how self-attention maps contextual weightings across tokens concurrently.",
  "how are context windows optimized in the faq?": "Per `sample_faq.pdf`, context windows use dynamic sliding-window chunking. Instead of whole documents, OmniBrain retrieves up to 5 relevant 500-character chunks. That keeps token costs down and avoids the 'lost-in-the-middle' degradation.",
  "tell me how to integrate the java spring boot llm class": "To wire `LLM.java` into your Spring Boot service: 1) put credentials in `application.yml`, 2) use `RestTemplate` or the Spring AI client to format the chat request with your context and question, 3) parse the response with `ObjectMapper`. The backend then acts as a secured, authenticated proxy between users and the model."
};

const IAM_TOOLS_CATALOG = [
  { id: "okta", name: "Okta Identity Cloud", category: "SSO & Access Management", tone: "amber", actions: [
    { id: "okta-provision", name: "Provision user", endpoint: "/api/v1/users", defaultPayload: '{\n  "profile": {\n    "firstName": "John",\n    "lastName": "Doe",\n    "email": "j.doe@company.com",\n    "login": "j.doe@company.com"\n  }\n}' },
    { id: "okta-mfa", name: "Push MFA challenge", endpoint: "/api/v1/users/{id}/factors/verify", defaultPayload: '{\n  "factorType": "push",\n  "message": "Auth request for ingestion server"\n}' },
    { id: "okta-revoke", name: "Revoke sessions", endpoint: "/api/v1/users/{id}/sessions", defaultPayload: '{\n  "allDevices": true\n}' }
  ]},
  { id: "entra", name: "Microsoft Entra ID", category: "Cloud Directory & Hybrid ID", tone: "sky", actions: [
    { id: "entra-hybrid", name: "AD Connect sync", endpoint: "/api/v1/directory/sync", defaultPayload: '{\n  "syncType": "Delta",\n  "sourceAnchor": "on-prem-ad-connector"\n}' },
    { id: "entra-reset", name: "Force SSPR", endpoint: "/api/v1/users/{id}/passwordReset", defaultPayload: '{\n  "requireChangeAtNextLogin": true,\n  "temporaryPassword": "TempPassword99!"\n}' },
    { id: "entra-nested", name: "Audit nested groups", endpoint: "/api/v1/groups/{id}/members/nested", defaultPayload: '{\n  "depthLimit": 5,\n  "excludeGuests": true\n}' }
  ]},
  { id: "sailpoint", name: "SailPoint IdentityIQ", category: "Governance & IGA", tone: "emerald", actions: [
    { id: "sp-certify", name: "Approve entitlement cert", endpoint: "/api/v2/certifications", defaultPayload: '{\n  "certificationId": "cert-92582",\n  "decision": "Approved",\n  "remediationRequired": false\n}' },
    { id: "sp-sod", name: "Evaluate SoD matrix", endpoint: "/api/v2/compliance/sod-check", defaultPayload: '{\n  "identity": "ROLE_DATA_ENGINEER",\n  "requestedAdd": "ROLE_COMPLIANCE"\n}' },
    { id: "sp-campaign", name: "Start access review", endpoint: "/api/v2/campaigns/start", defaultPayload: '{\n  "campaignName": "Q3 Cognitive Core Review",\n  "ownerGroup": "IAM-Compliance-Admins"\n}' }
  ]},
  { id: "saviynt", name: "Saviynt Enterprise IGA", category: "IGA & Cloud PAM", tone: "emerald", actions: [
    { id: "saviynt-risk", name: "Run risk scan", endpoint: "/api/v1/governance/riskAnalysis", defaultPayload: '{\n  "targetScope": "omnibrain-backend-k8s",\n  "scanDeepLevel": "Deep"\n}' },
    { id: "saviynt-birthright", name: "Audit birthright rules", endpoint: "/api/v1/rules/birthright/verify", defaultPayload: '{\n  "jobCode": "LEAD_DATA_ENGINEER",\n  "targetDirectory": "ROLE_DATA_ENGINEER"\n}' }
  ]},
  { id: "ping", name: "Ping Identity", category: "Federated Protocols & CIAM", tone: "rose", actions: [
    { id: "ping-metadata", name: "Export SAML metadata", endpoint: "/api/v1/federation/saml/metadata", defaultPayload: '{\n  "signingAlgorithm": "RSA-SHA256",\n  "entityId": "https://ping.omnibrain.com/idp"\n}' },
    { id: "ping-risk", name: "Risk-engine eval", endpoint: "/api/v1/risk/evaluate", defaultPayload: '{\n  "userId": "msharsha.omnibrain",\n  "ipAddress": "192.168.1.99",\n  "deviceFingerprint": "dev_fp_9205"\n}' }
  ]},
  { id: "cyberark", name: "CyberArk Privilege Cloud", category: "PAM & Secrets Vaulting", tone: "amber", actions: [
    { id: "cyberark-safe", name: "Create safe", endpoint: "/api/v1/vault/safes", defaultPayload: '{\n  "safeName": "OMNI_DATA_ENGINEERING_SAFE",\n  "cpmName": "CPM_Core_01",\n  "retentionDays": 180\n}' },
    { id: "cyberark-checkout", name: "Checkout API keys", endpoint: "/api/v1/vault/checkout", defaultPayload: '{\n  "safeName": "OMNI_DATA_ENGINEERING_SAFE",\n  "reason": "Emergency vector store cleanup"\n}' },
    { id: "cyberark-rotate", name: "Rotate vault keys", endpoint: "/api/v1/vault/rotate", defaultPayload: '{\n  "targetAccountId": "root-k8s-service-account"\n}' }
  ]}
];

// ==========================================================
// PURE LOGIC — POLICY ENGINE
// ==========================================================
function aggregateScopes(roles) {
  return Array.from(new Set(roles.flatMap(r => ENTERPRISE_ROLES.find(x => x.id === r)?.scopes || [])));
}

function evaluatePolicy(action, resource, roles, policyText) {
  const trace = [];
  let parsed;
  try { parsed = JSON.parse(policyText); }
  catch { return { effect: 'Deny', ruleSid: 'PolicyParseError', trace: ['Policy JSON failed to parse — denied by default.'] }; }

  const userScopes = aggregateScopes(roles);
  const statements = parsed.Statement || [];
  let allow = null, deny = null;

  for (const s of statements) {
    const actions = s.Action || [];
    const resources = s.Resource || [];
    const actionMatch = actions.includes(action) || actions.includes('*') || actions.includes(`${action.split(':')[0]}:*`);
    const resourceMatch = resources.includes(resource) || resources.includes('*') || (resource === '*' && resources.length > 0);
    const p = s.Principal || {};
    const roleMatch = Array.isArray(p.Roles) && p.Roles.some(r => roles.includes(r));
    const scopeMatch = Array.isArray(p.Scopes) && p.Scopes.some(sc => userScopes.includes(sc));
    const principalMatch = roleMatch || scopeMatch;

    if (actionMatch && resourceMatch && principalMatch) {
      trace.push(`${s.Effect === 'Deny' ? '⛔' : '✓'} ${s.Sid} → ${s.Effect}`);
      if (s.Effect === 'Deny') deny = s.Sid;
      else if (s.Effect === 'Allow' && !allow) allow = s.Sid;
    }
  }

  if (deny) return { effect: 'Deny', ruleSid: deny, trace: [...trace, 'Explicit Deny overrides — blocked.'] };
  if (allow) return { effect: 'Allow', ruleSid: allow, trace: [...trace, 'Matched Allow, no Deny — granted.'] };
  return { effect: 'Deny', ruleSid: 'ImplicitDeny', trace: [...trace, 'No matching Allow — implicit deny.'] };
}

function nowStamp() {
  return new Date().toISOString().replace('T', ' ').substring(0, 19);
}

// ==========================================================
// SENTINEL — adaptive threat detection (UEBA) engine
// Pure rules: each receives a context snapshot and returns a signal or null.
// ==========================================================
const SENTINEL_RULES = [
  { id: 'sod', label: 'Separation-of-Duties breach', severity: 'high', weight: 26,
    test: (c) => c.violations.length ? { detail: `${c.violations[0].title} — toxic role combination active.` } : null },
  { id: 'priv_esc', label: 'Privilege escalation', severity: 'high', weight: 24,
    test: (c) => c.roles.includes('ROLE_ADMIN') && c.roles.length > 1 ? { detail: 'Admin entitlement bundled with additional roles on one identity.' } : null },
  { id: 'bypass', label: 'SoD bypass capability', severity: 'critical', weight: 30,
    test: (c) => c.scopes.includes('bypass_sod') ? { detail: 'Active session holds bypass_sod — governance controls can be overridden.' } : null },
  { id: 'destructive', label: 'Destructive op without vault lease', severity: 'high', weight: 22,
    test: (c) => (!c.pamLeaseActive && c.recentDenied.some(l => /delete/i.test(l.event))) ? { detail: 'Delete attempted with no active privileged lease.' } : null },
  { id: 'brute', label: 'Repeated access denials', severity: 'med', weight: 16,
    test: (c) => c.deniedCount >= 3 ? { detail: `${c.deniedCount} denials in the recent window — possible brute force / MFA fatigue.` } : null },
  { id: 'guest_restricted', label: 'Guest near restricted data', severity: 'med', weight: 14,
    test: (c) => c.roles.includes('ROLE_GUEST') && c.restrictedDocs > 0 ? { detail: 'Unauthenticated guest context while restricted corpus is present.' } : null },
  { id: 'terminated_active', label: 'Terminated identity still active', severity: 'critical', weight: 28,
    test: (c) => c.lifecycle === 'Terminated' && c.roles.some(r => r !== 'ROLE_GUEST') ? { detail: 'Identity marked Terminated but session retains live entitlements.' } : null },
  { id: 'lease_open', label: 'Privileged lease window open', severity: 'low', weight: 8,
    test: (c) => c.pamLeaseActive ? { detail: 'Elevated PAM credentials are currently checked out.' } : null }
];

const SENTINEL_SCENARIOS = [
  { id: 'compromise', label: 'Credential theft → escalation', icon: 'Crosshair', signals: [
    { sev: 'high', text: 'Anomalous login: impossible travel (Atlanta → Minsk, 4 min apart).' },
    { sev: 'high', text: 'Token replay detected against /oauth2/token from unrecognized device fingerprint.' },
    { sev: 'critical', text: 'Stolen session requested ROLE_ADMIN via self-approval path.' }
  ]},
  { id: 'exfil', label: 'Mass data exfiltration', icon: 'Database', signals: [
    { sev: 'med', text: 'Bulk document:read across all Restricted assets in 9s.' },
    { sev: 'high', text: 'Embeddings export initiated to external S3 bucket (untrusted).' },
    { sev: 'critical', text: 'document:delete sweep attempted on vector store post-exfil.' }
  ]},
  { id: 'insider', label: 'Insider SoD abuse', icon: 'Users', signals: [
    { sev: 'high', text: 'Data Engineer self-granted Compliance audit clearance.' },
    { sev: 'med', text: 'Attestation auto-approved by requester (no segregation).' }
  ]}
];

const sevWeight = { low: 8, med: 16, high: 24, critical: 32 };

// ==========================================================
// MIGRATION — cross-platform identity migration engine
// ==========================================================
const MIGRATION_COHORT = [
  { id: 'm1', name: 'Alice Vance', login: 'alice.vance', dept: 'Compliance', sourceGroups: ['Compliance-Officers'], roles: ['ROLE_COMPLIANCE'], mfa: true },
  { id: 'm2', name: 'Bob Miller', login: 'bob.miller', dept: 'Engineering', sourceGroups: ['Data-Engineers'], roles: ['ROLE_DATA_ENGINEER'], mfa: true },
  { id: 'm3', name: 'Carmen Diaz', login: 'carmen.diaz', dept: 'Analytics', sourceGroups: ['Business-Analysts'], roles: ['ROLE_ANALYST'], mfa: true },
  { id: 'm4', name: 'Devin Shah', login: 'devin.shah', dept: 'Platform', sourceGroups: ['Platform-Admins'], roles: ['ROLE_ADMIN'], mfa: false },
  { id: 'm5', name: 'Erin Wong', login: 'erin.wong', dept: 'Engineering', sourceGroups: ['Data-Engineers', 'Compliance-Officers'], roles: ['ROLE_DATA_ENGINEER', 'ROLE_COMPLIANCE'], mfa: true },
  { id: 'm6', name: 'Frank Boyd', login: 'frank.boyd', dept: 'Contract', sourceGroups: [], roles: ['ROLE_GUEST'], mfa: false },
  { id: 'm7', name: 'Gina Park', login: 'gina.park', dept: 'Analytics', sourceGroups: ['Business-Analysts'], roles: ['ROLE_ANALYST'], mfa: true }
];

// target-platform identity attribute schema (what auto-map maps onto)
const MIGRATION_SCHEMAS = {
  okta:      { idField: 'login (email)', groupField: 'Okta groups', mfaField: 'Okta Verify factors' },
  entra:     { idField: 'userPrincipalName', groupField: 'Entra security groups', mfaField: 'Conditional Access MFA' },
  sailpoint: { idField: 'identityName', groupField: 'Entitlements', mfaField: '— (governance only)' },
  saviynt:   { idField: 'username', groupField: 'Security roles', mfaField: '— (governance only)' },
  ping:      { idField: 'subject', groupField: 'PingOne populations', mfaField: 'PingID' },
  forgerock: { idField: 'cn', groupField: 'AM groups', mfaField: 'MFA tree nodes' },
  cyberark:  { idField: 'vaultUser', groupField: 'Safe memberships', mfaField: '— (PAM)' }
};

// default editable attribute map for a source→target pair
const defaultMigAttrs = (src, tgt) => {
  const s = MIGRATION_SCHEMAS[src] || {}; const t = MIGRATION_SCHEMAS[tgt] || {};
  return [
    { id: 'displayName', key: 'displayName', source: 'displayName', target: 'displayName', include: true },
    { id: 'identity', key: 'identity', source: s.idField || 'login', target: t.idField || 'login', include: true },
    { id: 'mail', key: 'mail', source: 'mail', target: 'mail', include: true },
    { id: 'department', key: 'department', source: 'department', target: 'department', include: true },
    { id: 'groups', key: 'groups', source: s.groupField || 'groups', target: t.groupField || 'roles', include: true },
    { id: 'mfa', key: 'mfa', source: s.mfaField || 'mfa', target: t.mfaField || 'mfa', include: false }
  ];
};
const ATTR_VALUE = (r, key) => {
  switch (key) {
    case 'displayName': return r.name;
    case 'identity': return r.targetId;
    case 'mail': return `${r.login}@omnibrain.net`;
    case 'department': return r.dept;
    case 'groups': return r.roles.join(';');
    case 'mfa': return r.mfa ? 'Enabled' : 'Disabled';
    default: return '';
  }
};
const sqlEsc = (v) => String(v).replace(/'/g, "''");
function genSql(srcName, tgtName, rows, attrs) {
  const cols = attrs.map(a => a.col);
  const header = `-- Identity migration: ${srcName} -> ${tgtName}\n-- Generated by OmniBrain IAM Console · ${rows.length} identities (blocked rows excluded)\n\n`;
  const create = `CREATE TABLE IF NOT EXISTS dbo.migrated_identities (\n  ${cols.map(c => `[${c}] NVARCHAR(256)`).join(',\n  ')}\n);\nGO\n\n`;
  const inserts = rows.map(r =>
    `INSERT INTO dbo.migrated_identities (${cols.map(c => `[${c}]`).join(', ')})\n  VALUES (${attrs.map(a => `N'${sqlEsc(ATTR_VALUE(r, a.key))}'`).join(', ')});`
  ).join('\n');
  return header + create + inserts + '\nGO\n';
}
function genPowershell(tgt, srcName, tgtName, rows, attrs) {
  const idAttr = attrs.find(a => a.key === 'identity');
  const idCol = idAttr ? idAttr.col : 'login';
  const header = `# Identity migration: ${srcName} -> ${tgtName}\n# Generated by OmniBrain IAM Console · ${rows.length} identities\n\n`;
  const arr = `$users = @(\n${rows.map(r => '  @{ ' + attrs.map(a => `${a.col} = '${sqlEsc(ATTR_VALUE(r, a.key))}'`).join('; ') + ' }').join(',\n')}\n)\n\n`;
  let body;
  if (tgt === 'entra') {
    body = `Connect-MgGraph -Scopes "User.ReadWrite.All"\nforeach ($u in $users) {\n  $pp = @{ ForceChangePasswordNextSignIn = $true; Password = (New-Guid).Guid }\n  New-MgUser -UserPrincipalName $u.${idCol} -DisplayName $u.displayName -AccountEnabled:$true \`\n    -MailNickname ($u.${idCol}.Split('@')[0]) -PasswordProfile $pp\n  Write-Host "Provisioned $($u.${idCol}) in Entra ID"\n}`;
  } else if (tgt === 'okta') {
    body = `$token = $env:OKTA_API_TOKEN\nforeach ($u in $users) {\n  $body = @{ profile = @{ login = $u.${idCol}; email = $u.mail; firstName = ($u.displayName.Split(' ')[0]); lastName = ($u.displayName.Split(' ')[-1]) } } | ConvertTo-Json -Depth 4\n  Invoke-RestMethod -Method Post -Uri "https://omnibrain.okta.com/api/v1/users?activate=true" \`\n    -Headers @{ Authorization = "SSWS $token"; 'Content-Type' = 'application/json' } -Body $body\n}`;
  } else {
    body = `foreach ($u in $users) {\n  Write-Host "Provisioning $($u.${idCol}) into ${tgtName}"\n  # TODO: invoke the ${tgtName} provisioning connector / REST API here\n}`;
  }
  return header + arr + body + '\n';
}

// ==========================================================
// ACCESS CONTROL — per-tool real-time dashboards
// ==========================================================
const AC_DASHBOARDS = {
  okta: { accent: '#3b82f6', primary: { label: 'Sign-ins / min', base: 42 },
    kpis: [
      { key: 'sessions', label: 'Active sessions', base: 1284, vol: 22, int: true },
      { key: 'mfa', label: 'MFA enrolled', base: 97, unit: '%', vol: 1 },
      { key: 'failed', label: 'Failed logins (1h)', base: 23, vol: 6, int: true },
      { key: 'apps', label: 'Connected apps', base: 148, vol: 1, int: true }
    ],
    feed: [['OIDC token issued — j.doe@omnibrain.net', 'info'], ['Okta Verify push approved', 'info'], ['/api/v1/users 429 rate-limit warning', 'warn'], ['impossible-travel sign-in blocked', 'crit'], ['new device enrolled — r.patel', 'info'], ['SAML SSO session established', 'info']] },
  entra: { accent: '#0ea5e9', primary: { label: 'Sign-ins / min', base: 70 },
    kpis: [
      { key: 'users', label: 'Synced users', base: 8420, vol: 28, int: true },
      { key: 'risky', label: 'Risky users', base: 7, vol: 2, int: true },
      { key: 'ca', label: 'CA policies', base: 24, vol: 0, int: true },
      { key: 'mfa', label: 'MFA enforced', base: 94, unit: '%', vol: 1 }
    ],
    feed: [['Conditional Access evaluated — grant', 'info'], ['risky sign-in flagged (atypical location)', 'warn'], ['AD Connect delta sync completed', 'info'], ['legacy auth attempt blocked', 'crit'], ['SSPR password reset completed', 'info']] },
  sailpoint: { accent: '#14b8a6', primary: { label: 'Governance events / min', base: 18 },
    kpis: [
      { key: 'identities', label: 'Identities', base: 9120, vol: 9, int: true },
      { key: 'pending', label: 'Pending certs', base: 38, vol: 4, int: true },
      { key: 'sod', label: 'SoD violations', base: 3, vol: 1, int: true },
      { key: 'requests', label: 'Open requests', base: 51, vol: 5, int: true }
    ],
    feed: [['access request — ROLE_DATA_ENGINEER', 'info'], ['SoD policy violation detected', 'crit'], ['certification reminder dispatched', 'info'], ['orphan entitlement auto-revoked', 'warn'], ['provisioning to Okta succeeded', 'info']] },
  saviynt: { accent: '#10b981', primary: { label: 'Control checks / min', base: 33 },
    kpis: [
      { key: 'risk', label: 'Risk score', base: 27, vol: 3, int: true },
      { key: 'controls', label: 'Controls passing', base: 96, unit: '%', vol: 1 },
      { key: 'campaigns', label: 'Active campaigns', base: 4, vol: 0, int: true },
      { key: 'violations', label: 'Violations', base: 6, vol: 2, int: true }
    ],
    feed: [['continuous controls scan completed', 'info'], ['high-risk access detected — review', 'warn'], ['SoD ruleset evaluated — 0 new conflicts', 'info'], ['unmanaged privileged account discovered', 'crit'], ['review campaign 12% complete', 'info']] },
  ping: { accent: '#ef4444', primary: { label: 'Tokens issued / min', base: 88 },
    kpis: [
      { key: 'sessions', label: 'Federated sessions', base: 642, vol: 16, int: true },
      { key: 'risk', label: 'Avg risk score', base: 21, vol: 4, int: true },
      { key: 'stepups', label: 'Step-ups (1h)', base: 14, vol: 3, int: true },
      { key: 'idp', label: 'IdP uptime', base: 99, unit: '%', vol: 0 }
    ],
    feed: [['SAML assertion signed & posted', 'info'], ['risk engine: medium — step-up issued', 'warn'], ['OAuth token introspection ok', 'info'], ['bot signal detected — challenge', 'crit'], ['federation metadata refreshed', 'info']] },
  forgerock: { accent: '#f97316', primary: { label: 'Journeys / min', base: 26 },
    kpis: [
      { key: 'reg', label: 'Registrations (24h)', base: 1240, vol: 18, int: true },
      { key: 'active', label: 'Active journeys', base: 76, vol: 8, int: true },
      { key: 'consent', label: 'Consent rate', base: 89, unit: '%', vol: 1 },
      { key: 'ato', label: 'ATO blocks', base: 5, vol: 2, int: true }
    ],
    feed: [['consumer registration completed', 'info'], ['progressive profile step served', 'info'], ['consent granted — marketing scope', 'info'], ['journey abandoned at MFA', 'warn'], ['account-takeover signal blocked', 'crit']] },
  cyberark: { accent: '#8b5cf6', primary: { label: 'Privileged ops / min', base: 12 },
    kpis: [
      { key: 'vaulted', label: 'Vaulted accounts', base: 512, vol: 3, int: true },
      { key: 'sessions', label: 'Active priv sessions', base: 9, vol: 2, int: true },
      { key: 'pending', label: 'Pending requests', base: 6, vol: 2, int: true },
      { key: 'rotations', label: 'Rotations (24h)', base: 148, vol: 6, int: true }
    ],
    feed: [['safe checkout — OMNI_DATA_ENG_SAFE', 'info'], ['credential rotation completed', 'info'], ['privileged session recorded', 'info'], ['just-in-time access requested', 'warn'], ['vault access denied — no ticket', 'crit']] }
};

function acClock(offsetSec = 0) {
  return new Date(Date.now() + offsetSec * 1000).toTimeString().substring(0, 8);
}
function acSeed(spec) {
  const series = Array.from({ length: 18 }, (_, i) => ({ t: i, v: Math.round(spec.primary.base * (0.85 + Math.random() * 0.3)) }));
  const kpis = {};
  spec.kpis.forEach(k => { kpis[k.key] = k.int ? Math.round(k.base) : k.base; });
  const feed = spec.feed.slice(0, 3).map((f, i) => ({ id: `s-${i}`, ts: acClock(-i * 4), text: f[0], sev: f[1] }));
  return { series, kpis, feed, c: 18 };
}
function acAdvance(data, spec) {
  const last = data.series[data.series.length - 1]?.v ?? spec.primary.base;
  const drift = (spec.primary.base - last) * 0.15;
  const v = Math.max(0, Math.round(last + drift + (Math.random() - 0.5) * spec.primary.base * 0.2));
  const series = [...data.series.slice(-23), { t: data.c, v }];
  const kpis = { ...data.kpis };
  spec.kpis.forEach(k => {
    const cur = kpis[k.key];
    let nv = cur + (k.base - cur) * 0.12 + (Math.random() - 0.5) * (k.vol || 2);
    if (k.unit === '%') nv = Math.max(0, Math.min(100, nv));
    kpis[k.key] = k.int ? Math.round(nv) : Math.round(nv * 10) / 10;
  });
  let feed = data.feed;
  if (Math.random() < 0.66) {
    const f = spec.feed[Math.floor(Math.random() * spec.feed.length)];
    feed = [{ id: `s-${data.c}`, ts: acClock(0), text: f[0], sev: f[1] }, ...data.feed].slice(0, 24);
  }
  return { series, kpis, feed, c: data.c + 1 };
}



// Live Zero Trust posture score — derived from real session state, lower is better risk-wise so we invert to a 0-100 "trust" score.
function assessPosture({ roles, violations, pamLeaseActive, documents, lifecycle }) {
  const factors = [];
  let risk = 0;
  const guest = roles.includes('ROLE_GUEST');
  const admin = roles.includes('ROLE_ADMIN');
  const restricted = documents.filter(d => d.confidentiality === 'Restricted').length;
  const restrictedRatio = documents.length ? restricted / documents.length : 0;

  if (violations.length) { risk += violations.length * 22; factors.push({ label: `${violations.length} SoD violation(s)`, impact: violations.length * 22, severity: 'high' }); }
  if (admin && roles.length > 1) { risk += 14; factors.push({ label: 'Admin bundled with other roles', impact: 14, severity: 'med' }); }
  if (pamLeaseActive) { risk += 10; factors.push({ label: 'Privileged PAM lease open', impact: 10, severity: 'med' }); }
  if (guest) { risk += 8; factors.push({ label: 'Unauthenticated guest context', impact: 8, severity: 'low' }); }
  if (lifecycle === 'Terminated') { risk += 18; factors.push({ label: 'Identity in terminated state', impact: 18, severity: 'high' }); }
  if (restrictedRatio > 0.5) { risk += 12; factors.push({ label: 'Majority of corpus is Restricted', impact: 12, severity: 'med' }); }
  if (!factors.length) factors.push({ label: 'No active risk signals', impact: 0, severity: 'none' });

  const score = Math.max(0, Math.min(100, 100 - risk));
  const band = score >= 80 ? { label: 'Healthy', tone: 'emerald' } : score >= 55 ? { label: 'Watch', tone: 'amber' } : { label: 'At risk', tone: 'rose' };
  return { score, factors, band };
}

const TONE_HEX = { emerald: '#34d399', amber: '#fbbf24', rose: '#fb7185', sky: '#38bdf8', zinc: '#71717a' };

function decodeJwt(token) {
  try {
    const [h, p, s] = token.split('.');
    const dec = (x) => JSON.parse(atob(x));
    return { header: dec(h), payload: dec(p), signature: s || '', ok: true };
  } catch {
    return { header: {}, payload: {}, signature: '', ok: false };
  }
}

// Minimal LCS line diff → array of { type: 'same'|'add'|'del', text }
function diffLines(oldText, newText) {
  const a = (oldText || '').split('\n');
  const b = (newText || '').split('\n');
  const m = a.length, n = b.length;
  const dp = Array.from({ length: m + 1 }, () => new Array(n + 1).fill(0));
  for (let i = m - 1; i >= 0; i--)
    for (let j = n - 1; j >= 0; j--)
      dp[i][j] = a[i] === b[j] ? dp[i + 1][j + 1] + 1 : Math.max(dp[i + 1][j], dp[i][j + 1]);
  const out = [];
  let i = 0, j = 0;
  while (i < m && j < n) {
    if (a[i] === b[j]) { out.push({ type: 'same', text: a[i] }); i++; j++; }
    else if (dp[i + 1][j] >= dp[i][j + 1]) { out.push({ type: 'del', text: a[i] }); i++; }
    else { out.push({ type: 'add', text: b[j] }); j++; }
  }
  while (i < m) { out.push({ type: 'del', text: a[i] }); i++; }
  while (j < n) { out.push({ type: 'add', text: b[j] }); j++; }
  return out;
}

const RiskGauge = ({ score, tone }) => {
  const r = 52, c = 2 * Math.PI * r, off = c - (score / 100) * c;
  const hex = TONE_HEX[tone] || TONE_HEX.amber;
  return (
    <svg viewBox="0 0 140 140" className="w-36 h-36">
      <circle cx="70" cy="70" r={r} fill="none" stroke="#27272a" strokeWidth="12" />
      <circle cx="70" cy="70" r={r} fill="none" stroke={hex} strokeWidth="12" strokeLinecap="round"
        strokeDasharray={c} strokeDashoffset={off} transform="rotate(-90 70 70)" style={{ transition: 'stroke-dashoffset .6s ease' }} />
      <text x="70" y="66" textAnchor="middle" fill="#fafafa" fontSize="30" fontWeight="700" fontFamily="'Space Grotesk',sans-serif">{score}</text>
      <text x="70" y="88" textAnchor="middle" fill="#a1a1aa" fontSize="10" fontFamily="'JetBrains Mono',monospace" letterSpacing="2">TRUST</text>
    </svg>
  );
};

// ==========================================================
// SMALL UI PRIMITIVES
// ==========================================================
const Panel = ({ children, className = '' }) => (
  <div className={`bg-zinc-900/60 border border-zinc-800 rounded-2xl ${className}`}>{children}</div>
);

const Eyebrow = ({ children }) => (
  <span className="ui-mono text-[10px] uppercase tracking-[0.2em] text-zinc-500">{children}</span>
);

const NavItem = ({ icon: Icon, label, active, onClick }) => (
  <button
    onClick={onClick}
    aria-current={active ? 'page' : undefined}
    className={`group flex items-center gap-3 px-3 py-2.5 rounded-xl text-sm transition-colors w-full text-left ${
      active
        ? 'bg-amber-400/10 text-amber-300 border border-amber-400/30'
        : 'text-zinc-400 hover:text-zinc-100 hover:bg-zinc-800/60 border border-transparent'
    }`}
  >
    <Icon aria-hidden="true" className={`w-[18px] h-[18px] shrink-0 ${active ? 'text-amber-400' : 'text-zinc-500 group-hover:text-zinc-300'}`} />
    <span className="font-medium truncate">{label}</span>
  </button>
);

const StatusPill = ({ status }) => {
  const ok = ['Allowed', 'Allow', 'Success', 'Clean', 'Provisioned', 'Certified', 'Indexed'].includes(status);
  const bad = ['Deny', 'Denied', 'Revoked', 'Expired', 'LOCKED'].includes(status);
  const wait = ['Pending', 'Processing', 'Indexing', 'Logged'].includes(status);
  const cls = ok ? 'bg-emerald-500/10 text-emerald-400 border-emerald-500/25'
    : bad ? 'bg-rose-500/10 text-rose-400 border-rose-500/25'
    : wait ? 'bg-sky-500/10 text-sky-400 border-sky-500/25'
    : 'bg-zinc-700/30 text-zinc-400 border-zinc-700';
  return <span className={`ui-mono text-[10px] px-1.5 py-0.5 rounded border ${cls}`}>{status}</span>;
};

// ==========================================================
// APP
// ==========================================================
export default function OmniBrainConsole() {
  const [activeTab, setActiveTab] = useState('cockpit');
  const [cockpitAsk, setCockpitAsk] = useState('');
  const [obStep, setObStep] = useState(1);
  const [obFirst, setObFirst] = useState('');
  const [obLast, setObLast] = useState('');
  const [obDept, setObDept] = useState('Engineering');
  const [obType, setObType] = useState('Full-time');
  const [obRoles, setObRoles] = useState([]);
  const [obProvisioning, setObProvisioning] = useState(false);
  const [obLogs, setObLogs] = useState([]);
  const [obDone, setObDone] = useState(false);

  // bulk import + stateful catalogs (so imports take effect live)
  const [birthrightRules, setBirthrightRules] = useState(ONBOARD_TEMPLATES);
  const [importedRoles, setImportedRoles] = useState([]);
  const [importedUsers, setImportedUsers] = useState([]);

  // Migration engine
  const [migSource, setMigSource] = useState('okta');
  const [migTarget, setMigTarget] = useState('entra');
  const [migPhase, setMigPhase] = useState('config'); // config | validated | running | done
  const [migRows, setMigRows] = useState([]);
  const [migProgress, setMigProgress] = useState(0);
  const [migSummary, setMigSummary] = useState(null);
  const [migAttrs, setMigAttrs] = useState(() => defaultMigAttrs('okta', 'entra'));
  const [migExportTab, setMigExportTab] = useState('sql');

  // Auth / login gate
  const [authed, setAuthed] = useState(false);
  const [authUser, setAuthUser] = useState(null);
  const [loginEmail, setLoginEmail] = useState('');
  const [loginPassword, setLoginPassword] = useState('');
  const [loginError, setLoginError] = useState('');
  const [loggingIn, setLoggingIn] = useState(false);
  const [importTarget, setImportTarget] = useState('users');
  const [importFileName, setImportFileName] = useState('');
  const [importRows, setImportRows] = useState(null);
  const [importCols, setImportCols] = useState([]);
  const [importMapping, setImportMapping] = useState({});
  const [importError, setImportError] = useState(null);

  // Sentinel (adaptive threat detection)
  const [sentinelInjected, setSentinelInjected] = useState([]);
  const [stepUpSatisfied, setStepUpSatisfied] = useState(false);
  const [sentinelArmed, setSentinelArmed] = useState(true);

  // Access Control — per-tool live dashboards
  const [acExpanded, setAcExpanded] = useState({ okta: true });
  const [acData, setAcData] = useState({});
  const [cmdOpen, setCmdOpen] = useState(false);
  const [cmdQuery, setCmdQuery] = useState('');
  const [auditFilter, setAuditFilter] = useState('');
  const [auditStatusFilter, setAuditStatusFilter] = useState('All');
  const [auditSystemFilter, setAuditSystemFilter] = useState('All');
  const [simRole, setSimRole] = useState('live');
  const [graphHover, setGraphHover] = useState(null);
  const [policyVersions, setPolicyVersions] = useState([
    { id: 'v0', ts: '2026-06-24 12:30:00', label: 'Baseline (seed)', text: INITIAL_IAM_POLICY }
  ]);
  const [diffVersionId, setDiffVersionId] = useState(null);
  const [nowTick, setNowTick] = useState(Date.now());

  // Unified control plane
  const [connections, setConnections] = useState(
    IAM_TOOLS_CATALOG.reduce((acc, t) => ({ ...acc, [t.id]: t.id !== 'forgerock' }), {}) // forgerock starts disconnected to show the connect flow
  );
  const [cpSearch, setCpSearch] = useState('');
  const [cpSelected, setCpSelected] = useState(null); // { toolId, actionId }
  const [cpPayload, setCpPayload] = useState('');
  const [cpFeed, setCpFeed] = useState([]);
  const [cpBusy, setCpBusy] = useState(false);
  const [documents, setDocuments] = useState(INITIAL_DOCUMENTS);
  const [selectedDoc, setSelectedDoc] = useState(INITIAL_DOCUMENTS[0]);
  const [isDragging, setIsDragging] = useState(false);

  const [customApiKey, setCustomApiKey] = useState(''); // intentionally empty — never ship keys to the browser
  const [showApiKeyModal, setShowApiKeyModal] = useState(false);

  const getProviderType = (key) => {
    const t = key ? key.trim() : '';
    if (!t) return 'in-artifact (Claude)';
    if (t.startsWith('AIzaSy')) return 'gemini';
    return 'openai';
  };
  const currentProvider = getProviderType(customApiKey);

  const [selectedTenantPreset, setSelectedTenantPreset] = useState('Financial-Workforce');

  const [chatMessages, setChatMessages] = useState([
    { id: "msg-1", role: "system", content: "OmniBrain portal ready. Pick an industry blueprint to load the matching directory, governance, and data-permission posture, then query the brain below.", sources: [] }
  ]);
  const [inputMessage, setInputMessage] = useState('');
  const [isGenerating, setIsGenerating] = useState(false);

  const [ssoProvider, setSsoProvider] = useState('Okta');
  const [igaProvider, setIgaProvider] = useState('SailPoint');
  const [pamProvider, setPamProvider] = useState('CyberArk');
  const [ciamProvider, setCiamProvider] = useState('ForgeRock');
  const [ciamMode, setCiamMode] = useState(false);

  const [securitySubTab, setSecuritySubTab] = useState('federation');
  const [userLifecycleStatus, setUserLifecycleStatus] = useState('Active Workforce');
  const [jmlTransitioning, setJmlTransitioning] = useState(false);
  const [jmlStep, setJmlStep] = useState(0);

  const [attestations, setAttestations] = useState([
    { id: "att-1", role: "ROLE_ADMIN", certifier: "security.governor@omnibrain.net", status: "Certified", date: "2026-06-20" },
    { id: "att-2", role: "ROLE_DATA_ENGINEER", certifier: "ingestion.lead@omnibrain.net", status: "Pending", date: "Review required" },
    { id: "att-3", role: "ROLE_COMPLIANCE", certifier: "compliance.officer@omnibrain.net", status: "Certified", date: "2026-06-22" }
  ]);

  const [pamLeaseActive, setPamLeaseActive] = useState(false);
  const [pamLeaseTimeLeft, setPamLeaseTimeLeft] = useState(0);
  const [pamApprovalRequested, setPamApprovalRequested] = useState(false);
  const [selectedPamReason, setSelectedPamReason] = useState('Emergency production hotfix remediation');
  const [alertMessage, setAlertMessage] = useState(null);

  const [targetRequestRole, setTargetRequestRole] = useState('ROLE_DATA_ENGINEER');
  const [requestJustification, setRequestJustification] = useState('Deploying updated cognitive extraction nodes to vector repository.');
  const [requestStatusMsg, setRequestStatusMsg] = useState(null);

  const [ssoInProgress, setSsoInProgress] = useState(false);
  const [jwtToken, setJwtToken] = useState('eyJhbGciOiJSUzI1NiIsInR5cCI6IkpXVCIsImtpZCI6Im9tbmlicmFpbi1rZXkifQ');
  const [policyDoc, setPolicyDoc] = useState(INITIAL_IAM_POLICY);
  const [policyParseStatus, setPolicyParseStatus] = useState({ valid: true, error: null });

  const [evalResource, setEvalResource] = useState('doc-1');
  const [evalAction, setEvalAction] = useState('document:read');
  const [evalResult, setEvalResult] = useState({ effect: 'Allow', ruleSid: 'ReadAccessForAllRegistered', trace: [] });

  const [activeUserRoles, setActiveUserRoles] = useState(['ROLE_ADMIN']);

  const [selectedProtocol, setSelectedProtocol] = useState('OIDC');
  const [protocolStep, setProtocolStep] = useState(0);
  const [protocolTrace, setProtocolTrace] = useState([]);

  const [selectedScript, setSelectedScript] = useState('okta-onboarding');
  const [scriptRunning, setScriptRunning] = useState(false);
  const [consoleOutput, setScriptConsoleOutput] = useState([]);

  const [selectedOpTool, setSelectedOpTool] = useState(IAM_TOOLS_CATALOG[0]);
  const [selectedOpAction, setSelectedOpAction] = useState(IAM_TOOLS_CATALOG[0].actions[0]);
  const [opPayloadJson, setOpPayloadJson] = useState(IAM_TOOLS_CATALOG[0].actions[0].defaultPayload);
  const [opIsRunning, setOpIsRunning] = useState(false);
  const [opExecutionLogs, setOpExecutionLogs] = useState([]);

  const [auditLogs, setAuditLogs] = useState([
    { timestamp: "2026-06-24 12:35:10", system: "Okta AM", event: "OIDC SSO exchange complete", status: "Success", detail: "Exchanged auth code for verified JWT claims." },
    { timestamp: "2026-06-24 12:36:04", system: "SailPoint IGA", event: "SoD matrix verification", status: "Clean", detail: "Verified credentials against governance schema." },
    { timestamp: "2026-06-24 12:40:15", system: "CyberArk PAM", event: "Safe session setup", status: "Logged", detail: "Active container monitoring engaged." }
  ]);

  const messagesEndRef = useRef(null);

  const pushAudit = (entry) => setAuditLogs(prev => [{ timestamp: nowStamp(), ...entry }, ...prev]);

  const downloadAudit = (format) => {
    let blob, name;
    if (format === 'csv') {
      const head = 'timestamp,system,event,status,detail';
      const rows = auditLogs.map(l => [l.timestamp, l.system, l.event, l.status, l.detail].map(v => `"${String(v).replace(/"/g, '""')}"`).join(','));
      blob = new Blob([[head, ...rows].join('\n')], { type: 'text/csv' });
      name = 'omnibrain-audit.csv';
    } else {
      blob = new Blob([JSON.stringify(auditLogs, null, 2)], { type: 'application/json' });
      name = 'omnibrain-audit.json';
    }
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = name; a.click();
    URL.revokeObjectURL(url);
    pushAudit({ system: 'Compliance Export', event: `Audit log exported (${format.toUpperCase()})`, status: 'Success', detail: `${auditLogs.length} records written to ${name}` });
  };

  // ---- effects ----
  useEffect(() => {
    const onKey = (e) => {
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'k') { e.preventDefault(); setCmdOpen(o => !o); }
      if (e.key === 'Escape') { setCmdOpen(false); }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, []);

  useEffect(() => {
    const t = setInterval(() => setNowTick(Date.now()), 1000);
    return () => clearInterval(t);
  }, []);

  // Stream live telemetry into any expanded + connected tool dashboard
  useEffect(() => {
    const live = Object.keys(acExpanded).filter(id => acExpanded[id]);
    if (!live.length) return;
    const iv = setInterval(() => {
      setAcData(prev => {
        const next = { ...prev };
        live.forEach(id => { if (next[id] && AC_DASHBOARDS[id]) next[id] = acAdvance(next[id], AC_DASHBOARDS[id]); });
        return next;
      });
    }, 1500);
    return () => clearInterval(iv);
  }, [acExpanded, connections]); // eslint-disable-line

  useEffect(() => {
    setAcData(prev => {
      const n = { ...prev };
      Object.keys(acExpanded).forEach(id => { if (acExpanded[id] && AC_DASHBOARDS[id] && !n[id]) n[id] = acSeed(AC_DASHBOARDS[id]); });
      return n;
    });
  }, []); // eslint-disable-line

  useEffect(() => {
    if (messagesEndRef.current) messagesEndRef.current.scrollIntoView({ behavior: 'smooth' });
  }, [chatMessages, isGenerating]);

  useEffect(() => {
    setEvalResult(evaluatePolicy(evalAction, evalResource, activeUserRoles, policyDoc));
  }, [evalAction, evalResource, activeUserRoles, policyDoc]);

  useEffect(() => {
    if (!documents.find(d => d.id === selectedDoc?.id)) {
      setSelectedDoc(documents[0] || null);
    }
  }, [documents]); // eslint-disable-line

  useEffect(() => {
    if (!pamLeaseActive) return;
    if (pamLeaseTimeLeft <= 0) {
      setPamLeaseActive(false);
      pushAudit({ system: pamProvider, event: "Ephemeral credential expired", status: "Expired", detail: "Lease duration exceeded. Credential rotation executed." });
      return;
    }
    const t = setTimeout(() => setPamLeaseTimeLeft(p => p - 1), 1000);
    return () => clearTimeout(t);
  }, [pamLeaseActive, pamLeaseTimeLeft]); // eslint-disable-line

  // ---- SoD ----
  const currentViolations = SOD_RULES.filter(r => activeUserRoles.includes(r.roleA) && activeUserRoles.includes(r.roleB));

  // ---- token rebuild (was referenced, never defined) ----
  const rebuildMockToken = (roles) => {
    const iat = Math.floor(Date.now() / 1000);
    const header = { alg: "RS256", typ: "JWT", kid: "omnibrain-key" };
    const payload = {
      iss: `https://auth.${(ciamMode ? ciamProvider : ssoProvider).toLowerCase()}.com/oauth2/default`,
      sub: "msharsha565@omnibrain.net",
      roles,
      scope: aggregateScopes(roles).join(' '),
      lifecycle_state: userLifecycleStatus,
      iat,
      exp: iat + 3600
    };
    const enc = (o) => { try { return btoa(JSON.stringify(o)).replace(/=+$/, ''); } catch { return 'payload'; } };
    setJwtToken(`${enc(header)}.${enc(payload)}.sig_${Math.random().toString(36).slice(2, 10)}`);
  };

  useEffect(() => { rebuildMockToken(activeUserRoles); /* seed a decodable token on mount */ }, []); // eslint-disable-line

  // ---- presets ----
  const applyIndustryPreset = (preset) => {
    setSelectedTenantPreset(preset);
    if (preset === 'Financial-Workforce') {
      setSsoProvider('Okta'); setIgaProvider('SailPoint'); setPamProvider('CyberArk'); setCiamMode(false);
      setDocuments(INITIAL_DOCUMENTS);
      setAlertMessage({ type: 'success', title: "Financial workforce loaded", text: "MFA mandatory, SailPoint SoD active, CyberArk checkout enabled." });
    } else if (preset === 'FedRAMP-GovCloud') {
      setSsoProvider('PingID'); setIgaProvider('Saviynt'); setPamProvider('CyberArk'); setCiamMode(false);
      setDocuments(INITIAL_DOCUMENTS.map(d => ({ ...d, confidentiality: 'Restricted', retentionDays: 365 })));
      setAlertMessage({ type: 'warning', title: "FedRAMP GovCloud loaded", text: "Zero Trust active: all documents promoted to Restricted, Saviynt continuous audit engaged." });
    } else {
      setSsoProvider('Okta'); setCiamProvider('ForgeRock'); setCiamMode(true);
      setDocuments(INITIAL_DOCUMENTS.map(d => ({ ...d, confidentiality: 'Public' })));
      setAlertMessage({ type: 'success', title: "CIAM blueprint loaded", text: "Consumer onboarding via ForgeRock. Identity mapping tuned for scale." });
    }
    rebuildMockToken(activeUserRoles);
  };

  // ---- SSO redirect sim ----
  const triggerSSORedirectSim = () => {
    setSsoInProgress(true);
    setTimeout(() => {
      setSsoInProgress(false);
      rebuildMockToken(activeUserRoles);
      pushAudit({ system: ciamMode ? ciamProvider : ssoProvider, event: "OIDC authentication loop", status: "Success", detail: "User validated via unified login." });
      setAlertMessage({ type: 'success', title: "SSO redirect success", text: `Authenticated with ${ciamMode ? ciamProvider : ssoProvider}. JWT claims refreshed.` });
    }, 1100);
  };

  // ---- operator console ----
  const handleSelectOpTool = (tool) => { setSelectedOpTool(tool); setSelectedOpAction(tool.actions[0]); setOpPayloadJson(tool.actions[0].defaultPayload); setOpExecutionLogs([]); };
  const handleSelectOpAction = (action) => { setSelectedOpAction(action); setOpPayloadJson(action.defaultPayload); };

  const executeOperatorAction = () => {
    if (opIsRunning) return;
    let validPayload = true;
    try { JSON.parse(opPayloadJson); } catch { validPayload = false; }
    setOpIsRunning(true);
    setOpExecutionLogs([`📡 Opening TLS channel to ${selectedOpTool.name}…`]);
    setTimeout(() => {
      if (!validPayload) {
        setOpExecutionLogs(prev => [...prev, '✕ [400] Request body is not valid JSON — fix the payload and retry.']);
        setOpIsRunning(false);
        pushAudit({ system: selectedOpTool.name, event: selectedOpAction.name, status: "Denied", detail: "Malformed JSON payload rejected." });
        return;
      }
      setOpExecutionLogs(prev => [...prev,
        `🌐 POST ${selectedOpTool.name} → ${selectedOpAction.endpoint}`,
        `🔒 Bearer token verified via OIDC gateway.`,
        `📦 Payload accepted.`,
        `✓ [200 OK] Operation finalized, 0 errors.`,
        `📝 Audit telemetry written to immutable log.`
      ]);
      setOpIsRunning(false);
      pushAudit({ system: selectedOpTool.name, event: selectedOpAction.name, status: "Success", detail: `Executed on ${selectedOpAction.endpoint}` });
    }, 1100);
  };

  // ---- unified control plane ----
  const toggleConnection = (toolId) => {
    setConnections(prev => {
      const next = { ...prev, [toolId]: !prev[toolId] };
      const tool = IAM_TOOLS_CATALOG.find(t => t.id === toolId);
      pushAudit({ system: tool.name, event: next[toolId] ? 'Connector linked' : 'Connector unlinked', status: next[toolId] ? 'Success' : 'Logged', detail: next[toolId] ? 'OAuth2 connection established to tenant.' : 'Connection revoked; actions disabled.' });
      if (cpSelected?.toolId === toolId && !next[toolId]) setCpSelected(null);
      return next;
    });
  };

  const openCpAction = (toolId, actionId) => {
    const tool = IAM_TOOLS_CATALOG.find(t => t.id === toolId);
    const action = tool.actions.find(a => a.id === actionId);
    setCpSelected({ toolId, actionId });
    setCpPayload(action.defaultPayload);
  };

  const runCpAction = () => {
    if (cpBusy || !cpSelected) return;
    const tool = IAM_TOOLS_CATALOG.find(t => t.id === cpSelected.toolId);
    const action = tool.actions.find(a => a.id === cpSelected.actionId);
    if (!connections[tool.id]) {
      setCpFeed(prev => [{ ts: nowStamp(), tool: tool.name, text: `Blocked — ${tool.name} is not connected.`, ok: false }, ...prev]);
      return;
    }
    let valid = true; try { JSON.parse(cpPayload); } catch { valid = false; }
    setCpBusy(true);
    setTimeout(() => {
      if (!valid) {
        setCpFeed(prev => [{ ts: nowStamp(), tool: tool.name, text: `[400] ${action.name}: malformed JSON payload rejected.`, ok: false }, ...prev]);
        pushAudit({ system: tool.name, event: action.name, status: 'Denied', detail: 'Malformed JSON payload rejected.' });
        setCpBusy(false);
        return;
      }
      setCpFeed(prev => [{ ts: nowStamp(), tool: tool.name, text: `[200] ${action.name} → ${action.endpoint}`, ok: true }, ...prev]);
      pushAudit({ system: tool.name, event: action.name, status: 'Success', detail: `Executed via control plane on ${action.endpoint}` });
      setCpBusy(false);
    }, 900);
  };

  // Fan a single org-wide operation out to every CONNECTED platform, aggregating results into the unified feed + audit trail.
  const runBroadcast = (op) => {
    if (cpBusy) return;
    const connected = IAM_TOOLS_CATALOG.filter(t => connections[t.id]);
    const skipped = IAM_TOOLS_CATALOG.filter(t => !connections[t.id]);
    if (!connected.length) {
      setCpFeed(prev => [{ ts: nowStamp(), tool: 'Control plane', text: 'No connectors linked — connect at least one platform first.', ok: false }, ...prev]);
      return;
    }
    setCpBusy(true);
    setCpFeed(prev => [{ ts: nowStamp(), tool: 'Control plane', text: `▶ ${op.label}: broadcasting to ${connected.length} connected platform(s)…`, ok: true }, ...prev]);
    skipped.forEach(t => setCpFeed(prev => [{ ts: nowStamp(), tool: t.name, text: `skipped — not connected`, ok: false }, ...prev]));

    connected.forEach((tool, i) => {
      setTimeout(() => {
        const line = op.step(tool);
        setCpFeed(prev => [{ ts: nowStamp(), tool: tool.name, text: `[200] ${line}`, ok: true }, ...prev]);
        pushAudit({ system: tool.name, event: op.label, status: 'Success', detail: line });
        if (i === connected.length - 1) {
          setCpFeed(prev => [{ ts: nowStamp(), tool: 'Control plane', text: `✓ ${op.label} complete across ${connected.length} platform(s).`, ok: true }, ...prev]);
          pushAudit({ system: 'Control plane', event: `${op.label} (org-wide)`, status: 'Success', detail: `Fanned out to ${connected.length} systems, ${skipped.length} skipped.` });
          setCpBusy(false);
          setAlertMessage({ type: 'success', title: 'Broadcast complete', text: `${op.label} ran on ${connected.length} connected platform(s).` });
        }
      }, 500 + i * 450);
    });
  };

  const BROADCAST_OPS = [
    { id: 'sweep', label: 'Org-wide compliance sweep', step: (t) => ({
        okta: 'Audited active sessions & MFA enrolment', entra: 'Delta sync + group membership audit', sailpoint: 'SoD matrix re-evaluated, 0 new conflicts',
        saviynt: 'Continuous risk scan, posture nominal', ping: 'Risk-engine baseline refreshed', forgerock: 'Consumer profile completeness checked',
        cyberark: 'Vault entitlements reconciled' }[t.id] || 'Compliance check executed') },
    { id: 'lock', label: 'Emergency lockdown (Leaver)', step: (t) => ({
        okta: 'All OAuth sessions revoked', entra: 'Account disabled, sign-in blocked', sailpoint: 'Entitlements deprovisioned',
        saviynt: 'Access removed, certified revoked', ping: 'Federation assertions invalidated', forgerock: 'Consumer record suspended',
        cyberark: 'Safe access revoked, keys rotated' }[t.id] || 'Access revoked') },
    { id: 'rotate', label: 'Rotate all secrets', step: (t) => ({
        okta: 'API token rotated', entra: 'App client secret rotated', sailpoint: 'Service account credential cycled',
        saviynt: 'Connector secret cycled', ping: 'Signing certificate re-issued', forgerock: 'OAuth client secret rotated',
        cyberark: 'Vaulted credentials rotated' }[t.id] || 'Secret rotated') }
  ];

  // ---- identity onboarding (Joiner) wizard ----
  const obBirthright = (birthrightRules[obDept]?.role) || 'ROLE_ANALYST';
  const obEffectiveRoles = Array.from(new Set([obBirthright, ...obRoles]));
  const obEmail = (obFirst && obLast) ? `${obFirst}.${obLast}@omnibrain.net`.toLowerCase().replace(/\s+/g, '') : '';
  const obConflicts = SOD_RULES.filter(r => obEffectiveRoles.includes(r.roleA) && obEffectiveRoles.includes(r.roleB));

  const provisionIdentity = () => {
    if (obProvisioning || obConflicts.length) return;
    const connected = IAM_TOOLS_CATALOG.filter(t => connections[t.id]);
    setObProvisioning(true);
    setObLogs([{ tool: 'JML Engine', text: `Joiner event opened for ${obFirst} ${obLast} (${obDept})`, ok: true }]);
    connected.forEach((tool, i) => {
      setTimeout(() => {
        const fn = ONBOARD_STEPS_PER_TOOL[tool.id] || (() => 'Provisioned');
        const text = fn(obEmail, obBirthright);
        setObLogs(prev => [...prev, { tool: tool.name, text, ok: true }]);
        pushAudit({ system: tool.name, event: 'Joiner provisioning', status: 'Provisioned', detail: `${obEmail} · ${text}` });
        if (i === connected.length - 1) {
          setObLogs(prev => [...prev, { tool: 'JML Engine', text: `Identity active across ${connected.length} platform(s). JWT minted.`, ok: true }]);
          pushAudit({ system: 'JML Engine', event: 'Joiner complete', status: 'Success', detail: `${obEmail} provisioned with ${obEffectiveRoles.join('+')}` });
          setObProvisioning(false);
          setObDone(true);
          setObStep(4);
          setAlertMessage({ type: 'success', title: 'Onboarding complete', text: `${obFirst} ${obLast} provisioned across ${connected.length} platform(s).` });
        }
      }, 400 + i * 450);
    });
  };

  const assumeOnboardedIdentity = () => {
    setActiveUserRoles(obEffectiveRoles);
    setUserLifecycleStatus('New Hire Onboarding');
    rebuildMockToken(obEffectiveRoles);
    pushAudit({ system: 'Session', event: 'Identity assumed', status: 'Success', detail: `Acting as ${obEmail} [${obEffectiveRoles.join(', ')}]` });
    setAlertMessage({ type: 'success', title: 'Identity assumed', text: `Now acting as ${obEmail}. Claims applied across the console.` });
    setActiveTab('cockpit');
  };

  const resetOnboarding = () => {
    setObStep(1); setObFirst(''); setObLast(''); setObDept('Engineering'); setObType('Full-time');
    setObRoles([]); setObProvisioning(false); setObLogs([]); setObDone(false);
  };

  // ---- bulk import (CSV / delimited / XLSX) ----
  const ingestParsed = (rows, cols) => {
    const clean = (rows || []).filter(r => Object.values(r).some(v => String(v).trim() !== ''));
    setImportRows(clean);
    setImportCols(cols);
    setImportMapping(autoMapColumns(cols, importTarget));
    setImportError(null);
  };

  const handleImportFile = (file) => {
    if (!file) return;
    setImportFileName(file.name);
    const lower = file.name.toLowerCase();
    if (lower.endsWith('.sav')) {
      setImportRows(null); setImportCols([]);
      setImportError("SPSS .sav is a binary format with no reliable in-browser reader. Open it in JASP/SPSS/Python and export as .csv, then import that here.");
      return;
    }
    if (lower.endsWith('.xlsx') || lower.endsWith('.xls')) {
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const wb = XLSX.read(e.target.result, { type: 'array' });
          const ws = wb.Sheets[wb.SheetNames[0]];
          const json = XLSX.utils.sheet_to_json(ws, { defval: '' });
          ingestParsed(json, json.length ? Object.keys(json[0]) : []);
        } catch (err) { setImportError('Could not read spreadsheet: ' + err.message); }
      };
      reader.readAsArrayBuffer(file);
      return;
    }
    // csv / tsv / txt / dat / psv → auto-detect delimiter
    const reader = new FileReader();
    reader.onload = (e) => {
      const res = Papa.parse(e.target.result, { header: true, skipEmptyLines: 'greedy', delimiter: '' });
      if (res.errors?.length && !res.data?.length) { setImportError('Parse error: ' + res.errors[0].message); return; }
      ingestParsed(res.data, res.meta.fields || []);
    };
    reader.readAsText(file);
  };

  const selectImportTarget = (t) => {
    setImportTarget(t);
    if (importCols.length) setImportMapping(autoMapColumns(importCols, t));
  };

  const mappedRows = () => {
    const schema = IMPORT_SCHEMAS[importTarget];
    return (importRows || []).map(r => {
      const o = {};
      schema.fields.forEach(f => { o[f.key] = importMapping[f.key] ? String(r[importMapping[f.key]] ?? '').trim() : ''; });
      return o;
    });
  };
  const importValidation = () => {
    const schema = IMPORT_SCHEMAS[importTarget];
    const reqFields = schema.fields.filter(f => f.req);
    const unmapped = reqFields.filter(f => !importMapping[f.key]).map(f => f.key);
    const rows = mappedRows();
    let valid = 0; const errs = [];
    rows.forEach((r, i) => {
      const missing = reqFields.filter(f => !r[f.key]);
      if (missing.length) { if (errs.length < 4) errs.push(`Row ${i + 1}: missing ${missing.map(m => m.key).join(', ')}`); }
      else valid++;
    });
    return { unmapped, valid, total: rows.length, errs };
  };

  const applyImport = () => {
    const v = importValidation();
    if (v.unmapped.length || !v.valid) { setImportError('Map all required fields and ensure at least one valid row.'); return; }
    const rows = mappedRows().filter(r => IMPORT_SCHEMAS[importTarget].fields.filter(f => f.req).every(f => r[f.key]));

    if (importTarget === 'users') {
      const mapped = rows.map((r, i) => ({
        id: `imp-${Date.now()}-${i}`,
        name: `${r.firstName} ${r.lastName}`.trim(),
        email: r.email || `${r.firstName}.${r.lastName}@omnibrain.net`.toLowerCase().replace(/\s+/g, ''),
        department: r.department,
        role: r.role || birthrightRules[r.department]?.role || 'ROLE_ANALYST',
        status: normStatus(r.status)
      }));
      setImportedUsers(prev => [...mapped, ...prev]);
      pushAudit({ system: 'JML Engine', event: 'User roster imported', status: 'Success', detail: `${mapped.length} identities staged from ${importFileName}` });
    } else if (importTarget === 'roles') {
      const mapped = rows.map(r => ({ id: r.id, name: r.name || r.id, scopes: splitMulti(r.scopes) }));
      setImportedRoles(prev => { const m = new Map(prev.map(x => [x.id, x])); mapped.forEach(x => m.set(x.id, x)); return Array.from(m.values()); });
      pushAudit({ system: 'IGA', event: 'Roles imported', status: 'Success', detail: `${mapped.length} role(s) added to catalog` });
    } else if (importTarget === 'entitlements') {
      const byRole = {};
      rows.forEach(r => { (byRole[r.role] = byRole[r.role] || []).push(r.scope); });
      setImportedRoles(prev => {
        const m = new Map(prev.map(x => [x.id, { ...x, scopes: [...x.scopes] }]));
        Object.entries(byRole).forEach(([rid, scopes]) => {
          const existing = m.get(rid) || ENTERPRISE_ROLES.find(x => x.id === rid) || { id: rid, name: rid, scopes: [] };
          m.set(rid, { id: rid, name: existing.name || rid, scopes: Array.from(new Set([...(existing.scopes || []), ...scopes])) });
        });
        return Array.from(m.values());
      });
      pushAudit({ system: 'IGA', event: 'Entitlements imported', status: 'Success', detail: `${rows.length} entitlement grant(s) merged` });
    } else if (importTarget === 'policies') {
      try {
        const pol = JSON.parse(policyDoc);
        const stmts = rows.map((r, i) => {
          const principal = {};
          if (splitMulti(r.scopes).length) principal.Scopes = splitMulti(r.scopes);
          if (splitMulti(r.roles).length) principal.Roles = splitMulti(r.roles);
          return {
            Sid: r.sid || `Imported${Date.now()}${i}`,
            Effect: /deny/i.test(r.effect) ? 'Deny' : 'Allow',
            Action: splitMulti(r.action),
            Resource: splitMulti(r.resource),
            Principal: Object.keys(principal).length ? principal : { Scopes: ['read'] }
          };
        });
        pol.Statement = [...(pol.Statement || []), ...stmts];
        const text = JSON.stringify(pol, null, 2);
        setPolicyDoc(text);
        setPolicyParseStatus({ valid: true, error: null });
        setPolicyVersions(prev => [{ id: `v${prev.length}`, ts: nowStamp(), label: `Imported ${stmts.length} statement(s)`, text }, ...prev]);
        pushAudit({ system: 'Policy Engine', event: 'Provisioning policies imported', status: 'Success', detail: `${stmts.length} statement(s) compiled into active policy` });
      } catch (e) { setImportError('Active policy JSON is invalid; fix it before importing statements.'); return; }
    } else if (importTarget === 'birthright') {
      setBirthrightRules(prev => {
        const next = { ...prev };
        rows.forEach(r => { next[r.department] = { role: r.role, group: r.group || 'Imported group', desc: r.desc || 'Imported birthright rule.' }; });
        return next;
      });
      pushAudit({ system: 'IGA', event: 'Birthright rules imported', status: 'Success', detail: `${rows.length} department mapping(s) updated` });
    }

    setAlertMessage({ type: 'success', title: 'Import applied', text: `${rows.length} ${IMPORT_SCHEMAS[importTarget].label} row(s) committed live.` });
    setImportRows(null); setImportCols([]); setImportFileName(''); setImportMapping({});
  };

  const downloadTemplate = (target) => {
    const schema = IMPORT_SCHEMAS[target];
    const header = schema.fields.map(f => f.key).join(',');
    const body = (schema.sample || []).map(row => row.map(c => /[",]/.test(c) ? `"${c}"` : c).join(',')).join('\n');
    const blob = new Blob([`${header}\n${body}`], { type: 'text/csv' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a'); a.href = url; a.download = `omnibrain-${target}-template.csv`; a.click();
    URL.revokeObjectURL(url);
  };

  const runImportedJoiners = () => {
    const targets = importedUsers.filter(u => u.status === 'Joiner' || u.status === 'Active');
    if (!targets.length) return;
    const platforms = IAM_TOOLS_CATALOG.filter(t => connections[t.id]).length;
    targets.forEach(u => pushAudit({ system: 'JML Engine', event: 'Bulk joiner provisioned', status: 'Provisioned', detail: `${u.email} · ${u.role} across ${platforms} platform(s)` }));
    setImportedUsers(prev => prev.map(u => (u.status === 'Joiner' || u.status === 'Active') ? { ...u, status: 'Provisioned' } : u));
    setAlertMessage({ type: 'success', title: 'Bulk provisioning complete', text: `${targets.length} joiner(s) provisioned across ${platforms} connected platform(s).` });
  };
  const processImportedLeavers = () => {
    const targets = importedUsers.filter(u => u.status === 'Leaver');
    if (!targets.length) return;
    targets.forEach(u => pushAudit({ system: 'JML Engine', event: 'Bulk leaver deprovisioned', status: 'Revoked', detail: `${u.email} access revoked, sessions terminated` }));
    setImportedUsers(prev => prev.map(u => u.status === 'Leaver' ? { ...u, status: 'Deprovisioned' } : u));
    setAlertMessage({ type: 'warning', title: 'Leavers processed', text: `${targets.length} identity(ies) deprovisioned.` });
  };

  // ---- Access Control handlers ----
  const toggleAcExpand = (id) => {
    setAcExpanded(prev => ({ ...prev, [id]: !prev[id] }));
    setAcData(prev => prev[id] ? prev : { ...prev, [id]: acSeed(AC_DASHBOARDS[id]) });
  };

  // ---- Sentinel handlers ----
  const simulateThreat = (scenario) => {
    const stamp = nowStamp().substring(11);
    const injected = scenario.signals.map((s, i) => ({ id: `inj-${Date.now()}-${i}`, sev: s.sev, text: s.text, ts: stamp, scenario: scenario.label }));
    setSentinelInjected(prev => [...injected, ...prev].slice(0, 24));
    setStepUpSatisfied(false);
    injected.forEach(s => pushAudit({ system: 'Sentinel UEBA', event: `Threat signal (${s.sev})`, status: s.sev === 'critical' || s.sev === 'high' ? 'Denied' : 'Logged', detail: s.text }));
    setAlertMessage({ type: 'warning', title: 'Threat scenario injected', text: `${scenario.label}: ${scenario.signals.length} signal(s) raised. Sentinel is responding.` });
  };
  const clearThreats = () => { setSentinelInjected([]); setStepUpSatisfied(false); pushAudit({ system: 'Sentinel UEBA', event: 'Threat board cleared', status: 'Success', detail: 'Injected signals dismissed by analyst.' }); };
  const satisfyStepUp = () => { setStepUpSatisfied(true); pushAudit({ system: 'Sentinel UEBA', event: 'Step-up MFA satisfied', status: 'Success', detail: 'Re-authentication challenge completed.' }); setAlertMessage({ type: 'success', title: 'Step-up verified', text: 'Adaptive MFA challenge satisfied — session risk reduced.' }); };
  const executeLockdown = () => {
    setActiveUserRoles(['ROLE_GUEST']);
    setUserLifecycleStatus('Terminated');
    rebuildMockToken(['ROLE_GUEST']);
    setSentinelInjected([]);
    setStepUpSatisfied(false);
    pushAudit({ system: 'Sentinel UEBA', event: 'AUTO-LOCKDOWN executed', status: 'Revoked', detail: 'Session quarantined to ROLE_GUEST, identity terminated, tokens invalidated.' });
    setAlertMessage({ type: 'error', title: 'Lockdown executed', text: 'Identity quarantined to guest, lifecycle set to Terminated, all sessions revoked.' });
  };

  // ---- migration engine ----
  const migMapId = (login, target) => {
    if (target === 'entra' || target === 'okta') return `${login}@omnibrain.net`;
    if (target === 'ping') return `ping|${login}`;
    if (target === 'cyberark') return `vault\\${login}`;
    if (target === 'forgerock') return `cn=${login},ou=people`;
    return login;
  };
  const runPreflight = () => {
    const rows = MIGRATION_COHORT.map(u => {
      const sod = SOD_RULES.find(r => u.roles.includes(r.roleA) && u.roles.includes(r.roleB));
      const targetId = migMapId(u.login, migTarget);
      let status = 'Ready', note = 'Clean mapping — ready to migrate.';
      if (sod) { status = 'Blocked'; note = `SoD conflict: ${sod.title} — remediate before cutover.`; }
      else if (u.roles.length === 1 && u.roles[0] === 'ROLE_GUEST') { status = 'Warning'; note = 'No entitlements — guest skipped on cutover.'; }
      else if (u.roles.includes('ROLE_ADMIN') && !u.mfa) { status = 'Warning'; note = 'Privileged account without MFA — target will force enrollment.'; }
      return { ...u, targetId, status, note, result: null };
    });
    setMigRows(rows);
    setMigPhase('validated');
    setMigSummary(null);
    setMigProgress(0);
    pushAudit({ system: 'Migration Engine', event: `Pre-flight ${migSource}→${migTarget}`, status: 'Success', detail: `${rows.length} identities mapped & validated.` });
  };
  const runCutover = () => {
    if (migPhase !== 'validated' || migSource === migTarget) return;
    setMigPhase('running'); setMigProgress(0);
    const queue = [...migRows]; const total = queue.length; let i = 0;
    const migrated = [];
    const tName = IAM_TOOLS_CATALOG.find(t => t.id === migTarget)?.name || migTarget;
    const iv = setInterval(() => {
      if (i >= total) {
        clearInterval(iv);
        const ok = migrated.filter(r => r.result === 'Migrated').length;
        const skip = migrated.filter(r => r.result === 'Skipped').length;
        const fail = migrated.filter(r => r.result === 'Blocked').length;
        setMigSummary({ ok, skip, fail, total });
        setMigPhase('done');
        pushAudit({ system: 'Migration Engine', event: `Cutover ${migSource}→${migTarget} complete`, status: 'Success', detail: `${ok} migrated, ${skip} skipped, ${fail} blocked.` });
        setAlertMessage({ type: 'success', title: 'Migration complete', text: `${ok}/${total} identities migrated to ${tName}.` });
        return;
      }
      const row = queue[i];
      const result = row.status === 'Blocked' ? 'Blocked'
        : (row.roles.length === 1 && row.roles[0] === 'ROLE_GUEST') ? 'Skipped' : 'Migrated';
      const done = { ...row, result };
      migrated.push(done);
      setMigRows(prev => prev.map(r => r.id === row.id ? done : r));
      i++; setMigProgress(Math.round((i / total) * 100));
    }, 480);
  };
  const resetMigration = () => { setMigPhase('config'); setMigRows([]); setMigProgress(0); setMigSummary(null); };
  const updateMigAttr = (id, field, value) => setMigAttrs(prev => prev.map(a => a.id === id ? { ...a, [field]: value } : a));
  const toggleMigAttr = (id) => setMigAttrs(prev => prev.map(a => a.id === id ? { ...a, include: !a.include } : a));
  const removeMigAttr = (id) => setMigAttrs(prev => prev.filter(a => a.id !== id));
  const addMigAttr = () => setMigAttrs(prev => [...prev, { id: `c${Date.now()}`, key: 'custom', source: 'customAttribute', target: 'customAttribute', include: true }]);
  const downloadText = (name, text) => {
    const blob = new Blob([text], { type: 'text/plain' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a'); a.href = url; a.download = name; a.click();
    URL.revokeObjectURL(url);
    pushAudit({ system: 'Migration Engine', event: `Exported ${name}`, status: 'Success', detail: 'Migration script downloaded.' });
  };
  useEffect(() => { setMigAttrs(defaultMigAttrs(migSource, migTarget)); }, [migSource, migTarget]);

  // ---- auth handlers ----
  const doLogin = (email, password) => {
    setLoggingIn(true); setLoginError('');
    setTimeout(() => {
      const acct = DEMO_ACCOUNTS.find(a => a.email.toLowerCase() === (email || '').trim().toLowerCase() && a.password === password);
      if (!acct) { setLoggingIn(false); setLoginError('Invalid credentials — use a demo account below.'); return; }
      setAuthUser(acct);
      setActiveUserRoles(acct.roles);
      rebuildMockToken(acct.roles);
      setUserLifecycleStatus('Active Workforce');
      setAuthed(true);
      setLoggingIn(false);
      pushAudit({ system: 'Okta AM', event: 'OIDC sign-in', status: 'Success', detail: `${acct.name} authenticated · scopes [${acct.roles.join(', ')}]` });
    }, 850);
  };
  const ssoLogin = (provider) => {
    setLoginEmail('admin@omnibrain.net'); setLoginPassword('omnibrain');
    setLoggingIn(true); setLoginError('');
    setTimeout(() => {
      const acct = DEMO_ACCOUNTS[0];
      setAuthUser(acct); setActiveUserRoles(acct.roles); rebuildMockToken(acct.roles);
      setUserLifecycleStatus('Active Workforce'); setAuthed(true); setLoggingIn(false);
      pushAudit({ system: provider === 'Entra' ? 'Microsoft Entra ID' : 'Okta AM', event: `${provider} federated SSO`, status: 'Success', detail: `${acct.name} authenticated via ${provider}.` });
    }, 950);
  };
  const signOut = () => {
    pushAudit({ system: 'Okta AM', event: 'Session sign-out', status: 'Revoked', detail: `${authUser?.name || 'User'} ended the session; tokens invalidated.` });
    setAuthed(false); setAuthUser(null); setLoginPassword(''); setLoginError('');
  };

  // ---- protocol sim ----
  const runProtocolStep = () => {
    const next = protocolStep + 1;
    let upd = [];
    const oidc = {
      1: ["🚀 [OIDC] Client redirects to authorize endpoint.", "👉 https://auth.okta.com/oauth2/v1/authorize?client_id=omni-client&response_type=code&scope=openid%20profile%20email&state=secure_state"],
      2: ["🔑 [OIDC] User authenticates at Okta.", "🔐 Password + federated MFA verified.", "👈 Redirect to callback with code=spl_auth_code_950183"],
      3: ["📡 [OIDC] Backend swaps code for tokens.", "🖥️ POST https://auth.okta.com/oauth2/v1/token", "📦 grant_type=authorization_code & code=spl_auth_code_950183"],
      4: ["🎫 [OIDC] ID token received and validated.", "✨ { \"alg\": \"RS256\", \"kid\": \"okta-jwks-public-key-id\" }", "🔍 Signature verified against JWKS.", "✓ Session authenticated, JWT mapped to roles."]
    };
    const saml = {
      1: ["🚀 [SAML 2.0] SP-initiated exchange begins.", "👉 Redirect AuthnRequest → https://ping.omnibrain.com/idp/SSO.saml2", "📦 Compressed Base64 XML dispatched."],
      2: ["🔑 [SAML 2.0] Ping challenges workforce credentials.", "👤 Directory identity verified.", "🔐 SSO context held in IdP."],
      3: ["📝 [SAML 2.0] IdP signs the assertion.", "👉 Attributes: UserPrincipalName=msharsha565, Groups=['EnterpriseAdmins']", "👈 Signed Base64 assertion POSTed."],
      4: ["🛡️ [SAML 2.0] ACS parses the assertion.", "🔍 <ds:Signature> validated against Ping cert.", "✓ Handshake finalized, claims unpacked."]
    };
    const map = selectedProtocol === 'OIDC' ? oidc : saml;
    if (next > 4) { setProtocolStep(0); setProtocolTrace([]); return; }
    upd = map[next];
    setProtocolStep(next);
    setProtocolTrace(prev => [...prev, ...upd]);
  };

  // ---- script sim ----
  const runAutomationScript = () => {
    if (scriptRunning) return;
    setScriptRunning(true);
    setScriptConsoleOutput(["⚡ Initializing automation runtime…"]);
    const defs = {
      'okta-onboarding': [
        "🔍 GET https://api.okta.com/v1/users",
        "📂 Parsing bulk onboarding CSV…",
        "🌱 Joiner event for Jane Doe (user_jd_9528)",
        "➕ status = PROVISIONED, primaryEmail = jane.doe@omnibrain.net",
        "🎫 Birthright group: Business Analysts",
        "✓ Synced. Okta webhook notified SailPoint. Done."
      ],
      'cyberark-vault': [
        "🔑 Connecting to CyberArk REST API…",
        "🔒 Creating safe OMNI_PROD_VAULT (CPM_Core_01)",
        "➕ Granting admin to IAM-Platform-Admins",
        "🔑 Uploading rotating credential to /passwords/root",
        "📅 Rotation policy: 30 days",
        "✓ Vault locked. Trace complete."
      ],
      'entra-audit': [
        "🌐 Microsoft Graph session established.",
        "🔍 Auditing Entra-Prod-Admins…",
        "📊 4 active identities found.",
        "⚠️ Mover identity with active conflict — Saviynt re-attestation hook fired.",
        "📝 Exported /logs/entra_compliance.csv",
        "✓ Trace complete. 0 critical warnings."
      ]
    };
    const lines = defs[selectedScript];
    let i = 0;
    const interval = setInterval(() => {
      if (i < lines.length) { setScriptConsoleOutput(prev => [...prev, lines[i]]); i++; }
      else { clearInterval(interval); setScriptRunning(false); }
    }, 700);
  };

  // ---- JML ----
  const executeLifecycleTransition = (targetStatus) => {
    if (jmlTransitioning) return;
    setJmlTransitioning(true); setJmlStep(1);
    setTimeout(() => {
      setJmlStep(2);
      pushAudit({ system: `${igaProvider} Engine`, event: "Lifecycle phase 1: revocation", status: "Processing", detail: "Locking directories, terminating sessions." });
    }, 900);
    setTimeout(() => {
      setJmlStep(3);
      let nextRoles;
      if (targetStatus === 'Terminated') { nextRoles = ['ROLE_GUEST']; setAttestations(prev => prev.map(a => ({ ...a, status: "Revoked" }))); }
      else if (targetStatus === 'New Hire Onboarding') { nextRoles = ['ROLE_ANALYST']; setAttestations(prev => prev.map(a => a.role === 'ROLE_ANALYST' ? { ...a, status: "Certified" } : { ...a, status: "Pending" })); }
      else if (targetStatus === 'Role Transfer') { nextRoles = ['ROLE_DATA_ENGINEER', 'ROLE_ANALYST']; }
      else { nextRoles = ['ROLE_ADMIN']; setAttestations(prev => prev.map(a => ({ ...a, status: "Certified" }))); }
      setActiveUserRoles(nextRoles);
      rebuildMockToken(nextRoles);
      setUserLifecycleStatus(targetStatus);
      setJmlTransitioning(false); setJmlStep(0);
      pushAudit({ system: `${igaProvider} Engine`, event: `Lifecycle → ${targetStatus}`, status: "Success", detail: "Claims re-rendered." });
      setAlertMessage({ type: 'success', title: "Lifecycle task complete", text: `Provisioning finished: ${targetStatus}. JWT claims re-rendered.` });
    }, 2400);
  };

  const attestationAction = (id, action, role) => {
    setAttestations(prev => prev.map(a => a.id === id ? { ...a, status: action, date: new Date().toISOString().substring(0, 10) } : a));
    if (action === 'Revoked') {
      setActiveUserRoles(prev => {
        const next = prev.filter(r => r !== role);
        const result = next.length ? next : ['ROLE_GUEST'];
        rebuildMockToken(result);
        return result;
      });
      pushAudit({ system: `${igaProvider} IGA`, event: `Revoked ${role}`, status: "Revoked", detail: "Entitlement stripped from active directory." });
    }
  };

  const requestAccessProvisioning = () => {
    setRequestStatusMsg({ type: 'info', text: 'Submitting access request to governance queue…' });
    setTimeout(() => {
      const potential = activeUserRoles.includes(targetRequestRole) ? [...activeUserRoles] : [...activeUserRoles, targetRequestRole];
      const conflicts = SOD_RULES.filter(r => potential.includes(r.roleA) && potential.includes(r.roleB));
      if (conflicts.length) {
        setRequestStatusMsg({ type: 'error', text: `Denied. ${igaProvider} Segregation of Duties blocks this — "${conflicts[0].title}".` });
        pushAudit({ system: `${igaProvider} IGA`, event: `Request ${targetRequestRole}`, status: "Denied", detail: conflicts[0].title });
      } else {
        setActiveUserRoles(potential);
        rebuildMockToken(potential);
        setAttestations(prev => [...prev.filter(a => a.role !== targetRequestRole), { id: `att-${Date.now()}`, role: targetRequestRole, certifier: "manager@omnibrain.net", status: "Pending", date: "Requires approval" }]);
        setRequestStatusMsg({ type: 'success', text: `Granted. ${igaProvider} updated the directory. JWT claims regenerated.` });
        pushAudit({ system: `${igaProvider} IGA`, event: `Granted ${targetRequestRole}`, status: "Success", detail: requestJustification });
      }
    }, 1300);
  };

  const triggerPamLeaseRequest = () => {
    setPamApprovalRequested(true);
    setTimeout(() => {
      setPamApprovalRequested(false);
      setPamLeaseActive(true);
      setPamLeaseTimeLeft(60);
      pushAudit({ system: pamProvider, event: "Privileged lease checkout", status: "Success", detail: selectedPamReason });
      setAlertMessage({ type: 'success', title: "PAM lease active", text: `Checked out from ${pamProvider}. Elevated privileges live for 60s.` });
    }, 1100);
  };

  // ---- vault (handlers that were referenced, never defined) ----
  const addNewMockDocument = (name, size) => {
    const id = `doc-${Date.now()}`;
    const doc = { id, name, size, type: name.endsWith('.pdf') ? 'application/pdf' : 'text/plain', uploadedAt: 'just now', chunks: 0, status: 'Indexing', retentionDays: 90, confidentiality: 'Internal', summary: 'Newly ingested asset. Chunking and embedding in progress under the active directory security context.' };
    setDocuments(prev => [doc, ...prev]);
    setSelectedDoc(doc);
    setAlertMessage({ type: 'success', title: "Ingestion started", text: `${name} queued. Parsing under ${igaProvider} retention policy.` });
    pushAudit({ system: `${igaProvider} IGA`, event: "Document ingestion", status: "Processing", detail: `Indexing ${name}` });
    setTimeout(() => {
      const chunks = Math.floor(20 + Math.random() * 180);
      setDocuments(prev => prev.map(d => d.id === id ? { ...d, status: 'Indexed', chunks } : d));
      pushAudit({ system: "OmniBrain RAG", event: "Embeddings generated", status: "Success", detail: `${name}: ${chunks} chunks vectorized` });
    }, 1600);
  };

  const handleDrop = (e) => {
    e.preventDefault();
    setIsDragging(false);
    const files = e.dataTransfer?.files ? Array.from(e.dataTransfer.files) : [];
    if (!files.length) return;
    files.forEach(f => {
      const kb = Math.max(1, Math.round((f.size || 1024) / 1024));
      const size = kb > 1024 ? `${(kb / 1024).toFixed(1)} MB` : `${kb} KB`;
      addNewMockDocument(f.name, size);
    });
  };

  const handleDeleteDocument = (docId, docName) => {
    const verdict = evaluatePolicy('document:delete', docId, activeUserRoles, policyDoc);
    setEvalAction('document:delete');
    setEvalResource(docId);
    if (verdict.effect !== 'Allow') {
      setAlertMessage({ type: 'error', title: "Delete blocked by policy", text: `${docName}: ${verdict.ruleSid}. Destructive scope not granted for this resource.` });
      pushAudit({ system: "Policy Engine", event: `document:delete ${docName}`, status: "Denied", detail: verdict.ruleSid });
      return;
    }
    if (!pamLeaseActive) {
      setAlertMessage({ type: 'error', title: "PAM lease required", text: `Policy allows the delete, but a destructive op needs an active ${pamProvider} lease. Open Identity Mesh → Federation & PAM and check out a safe token.` });
      pushAudit({ system: pamProvider, event: `document:delete ${docName}`, status: "Denied", detail: "No active privileged lease." });
      return;
    }
    setDocuments(prev => prev.filter(d => d.id !== docId));
    setAlertMessage({ type: 'success', title: "Document deleted", text: `${docName} removed under ${pamProvider} lease #958-PAM.` });
    pushAudit({ system: "Policy Engine", event: `document:delete ${docName}`, status: "Success", detail: `${verdict.ruleSid} + active PAM lease` });
  };

  // ---- brain chat (handler that was referenced, never defined) ----
  const pickSources = (q) => {
    const lower = q.toLowerCase();
    const hits = documents.filter(d => lower.includes(d.name.toLowerCase().replace(/\.(pdf|txt)$/,'')) || lower.includes(d.name.toLowerCase()));
    if (hits.length) return hits.slice(0, 3).map(d => d.name);
    return documents.slice(0, 2).map(d => d.name);
  };

  const callBrainLive = async (q) => {
    const context = documents.map(d => `- ${d.name} [${d.confidentiality}]: ${d.summary}`).join('\n');
    const res = await fetch("https://api.anthropic.com/v1/messages", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        model: "claude-sonnet-4-6",
        max_tokens: 1000,
        messages: [{
          role: "user",
          content: `You are OmniBrain, a RAG assistant. Answer the question using ONLY the retrieved document context. Be concise (under 120 words). If the context does not cover it, say so briefly.\n\nRetrieved context:\n${context}\n\nQuestion: ${q}`
        }]
      })
    });
    const data = await res.json();
    const text = (data.content || []).filter(b => b.type === "text").map(b => b.text).join("\n").trim();
    if (!text) throw new Error("empty");
    return text;
  };

  const handleSendMessage = async (text) => {
    const q = (text || '').trim();
    if (!q || isGenerating) return;
    setChatMessages(prev => [...prev, { id: `u-${Date.now()}`, role: 'user', content: q, sources: [] }]);
    setInputMessage('');

    const verdict = evaluatePolicy('document:query', '*', activeUserRoles, policyDoc);
    if (verdict.effect !== 'Allow') {
      setChatMessages(prev => [...prev, { id: `s-${Date.now()}`, role: 'system', content: `ACCESS DENIED. Your active claims [ ${activeUserRoles.join(', ')} ] lack the read scope required to query the knowledge base. Request ROLE_ANALYST or higher in Identity Mesh → JML Lifecycle.`, sources: [] }]);
      pushAudit({ system: "Policy Engine", event: "document:query", status: "Denied", detail: `Roles ${activeUserRoles.join('+')} missing read scope` });
      return;
    }

    setIsGenerating(true);
    const key = q.toLowerCase();
    let answer = MOCK_KB[key];
    const sources = pickSources(q);
    if (!answer) {
      try { answer = await callBrainLive(q); }
      catch { answer = MOCK_KB.default; }
    }
    setChatMessages(prev => [...prev, { id: `a-${Date.now()}`, role: 'assistant', content: answer, sources }]);
    setIsGenerating(false);
    pushAudit({ system: "OmniBrain RAG", event: "Semantic query served", status: "Success", detail: `Retrieved: ${sources.join(', ')}` });
  };

  // ==========================================================
  // RENDER
  // ==========================================================
  const activeDir = ciamMode ? ciamProvider : ssoProvider;

  const posture = assessPosture({ roles: activeUserRoles, violations: currentViolations, pamLeaseActive, documents, lifecycle: userLifecycleStatus });

  const statusCounts = auditLogs.reduce((acc, l) => {
    const key = ['Success', 'Clean', 'Provisioned', 'Certified'].includes(l.status) ? 'Allowed'
      : ['Denied', 'Revoked', 'Expired'].includes(l.status) ? 'Denied' : 'Pending';
    acc[key] = (acc[key] || 0) + 1; return acc;
  }, {});
  const auditChart = [
    { name: 'Allowed', value: statusCounts.Allowed || 0, fill: TONE_HEX.emerald },
    { name: 'Denied', value: statusCounts.Denied || 0, fill: TONE_HEX.rose },
    { name: 'Pending', value: statusCounts.Pending || 0, fill: TONE_HEX.sky }
  ];
  const scopeUniverse = ['read', 'query', 'write', 'generate_embeddings', 'delete', 'iam_configure', 'audit_logs', 'bypass_sod'];
  const rolesCatalog = [...ENTERPRISE_ROLES, ...importedRoles.filter(ir => !ENTERPRISE_ROLES.some(er => er.id === ir.id))]
    .map(r => importedRoles.find(ir => ir.id === r.id) ? { ...r, ...importedRoles.find(ir => ir.id === r.id) } : r);
  const aggScopesCat = (roles) => Array.from(new Set(roles.flatMap(r => rolesCatalog.find(x => x.id === r)?.scopes || [])));
  const heldScopes = aggScopesCat(activeUserRoles);
  const scopeChart = scopeUniverse.map(s => ({ name: s, value: heldScopes.includes(s) ? 1 : 0, fill: heldScopes.includes(s) ? TONE_HEX.amber : '#3f3f46' }));

  // ---- Sentinel live evaluation (after heldScopes is initialized) ----
  const sentinelCtx = {
    roles: activeUserRoles,
    scopes: heldScopes,
    violations: currentViolations,
    pamLeaseActive,
    lifecycle: userLifecycleStatus,
    restrictedDocs: documents.filter(d => d.confidentiality === 'Restricted').length,
    recentDenied: auditLogs.slice(0, 12).filter(l => l.status === 'Denied'),
    deniedCount: auditLogs.slice(0, 12).filter(l => l.status === 'Denied').length
  };
  const liveSignals = sentinelArmed ? SENTINEL_RULES.map(r => { const hit = r.test(sentinelCtx); return hit ? { id: r.id, sev: r.severity, text: `${r.label}: ${hit.detail}`, ts: 'live', weight: r.weight, rule: r.label } : null; }).filter(Boolean) : [];
  const injectedWeighted = sentinelInjected.map(s => ({ ...s, weight: sevWeight[s.sev] || 12 }));
  const allSignals = [...injectedWeighted, ...liveSignals];
  let threatRaw = allSignals.reduce((a, s) => a + (s.weight || 12), 0);
  if (stepUpSatisfied) threatRaw = Math.max(0, threatRaw - 30);
  const threatScore = Math.min(100, threatRaw);
  const threatBand = threatScore >= 75 ? { label: 'CRITICAL', tone: 'rose' } : threatScore >= 45 ? { label: 'HIGH', tone: 'amber' } : threatScore >= 20 ? { label: 'ELEVATED', tone: 'sky' } : { label: 'CALM', tone: 'emerald' };
  const adaptiveResponse = threatScore >= 75 ? { action: 'AUTO-LOCKDOWN', desc: 'Critical risk — quarantine the identity and revoke all sessions immediately.' }
    : threatScore >= 45 ? { action: 'STEP-UP MFA', desc: 'High risk — force re-authentication before any further privileged action.' }
    : threatScore >= 20 ? { action: 'MONITOR', desc: 'Elevated risk — heighten logging and watch for escalation.' }
    : { action: 'NONE', desc: 'Behavior within normal baseline. No intervention required.' };
  // Blast radius: what the active identity can reach right now
  const readableDocs = documents.filter(d => evaluatePolicy('document:read', d.id, activeUserRoles, policyDoc).effect === 'Allow').length;
  const deletableDocs = documents.filter(d => evaluatePolicy('document:delete', d.id, activeUserRoles, policyDoc).effect === 'Allow').length;
  const blastLevel = deletableDocs > 0 ? 'Severe' : readableDocs > documents.length / 2 ? 'Broad' : readableDocs > 0 ? 'Limited' : 'Contained';

  const MATRIX_ACTIONS = ['document:read', 'document:query', 'document:write', 'document:generate_embeddings', 'document:delete'];
  const matrixRoles = rolesCatalog.map(r => r.id);
  const simEffectiveRoles = simRole === 'live' ? activeUserRoles : [simRole];

  const commands = [
    { label: 'Go to Cockpit (all dashboards)', icon: LayoutDashboard, run: () => setActiveTab('cockpit') },
    { label: 'Open Sentinel threat detection', icon: ShieldAlert, run: () => setActiveTab('sentinel') },
    { label: 'Open Access Control (live tool dashboards)', icon: Grid3x3, run: () => setActiveTab('accesscontrol') },
    { label: 'Open Identity Migration', icon: ArrowLeftRight, run: () => setActiveTab('migrate') },
    { label: 'Onboard a new identity (Joiner)', icon: UserPlus, run: () => setActiveTab('onboard') },
    { label: 'Bulk import (CSV / XLSX)', icon: FileSpreadsheet, run: () => setActiveTab('import') },
    { label: 'Go to Posture dashboard', icon: Gauge, run: () => setActiveTab('posture') },
    { label: 'Go to Control plane (all IAM tools)', icon: Grid3x3, run: () => setActiveTab('controlplane') },
    { label: 'Go to Operator console', icon: Network, run: () => setActiveTab('operations') },
    { label: 'Go to Protocols', icon: GitBranch, run: () => setActiveTab('protocols') },
    { label: 'Go to Automation scripts', icon: TerminalSquare, run: () => setActiveTab('scripts') },
    { label: 'Go to Identity mesh', icon: Shield, run: () => setActiveTab('security') },
    { label: 'Go to Brain chat', icon: Bot, run: () => setActiveTab('brain') },
    { label: 'Go to Document vault', icon: FolderLock, run: () => setActiveTab('vault') },
    { label: 'Go to Access graph', icon: Waypoints, run: () => setActiveTab('graph') },
    { label: pamLeaseActive ? 'PAM lease is active' : 'Checkout PAM safe lease', icon: KeyRound, run: () => { if (!pamLeaseActive) triggerPamLeaseRequest(); setActiveTab('security'); setSecuritySubTab('federation'); } },
    { label: 'Refresh OIDC claims', icon: Activity, run: () => { triggerSSORedirectSim(); } },
    { label: 'Export audit log (CSV)', icon: Download, run: () => downloadAudit('csv') },
    { label: 'Open Audit logs', icon: FileClock, run: () => setActiveTab('audit') },
    { label: 'Open policy editor', icon: Grid3x3, run: () => { setActiveTab('security'); setSecuritySubTab('policies'); } }
  ];
  const filteredCommands = commands.filter(c => c.label.toLowerCase().includes(cmdQuery.toLowerCase()));
  const filteredAudit = auditLogs.filter(l => !auditFilter || `${l.system} ${l.event} ${l.status} ${l.detail}`.toLowerCase().includes(auditFilter.toLowerCase()));
  const auditSystems = Array.from(new Set(auditLogs.map(l => l.system)));
  const auditStatuses = Array.from(new Set(auditLogs.map(l => l.status)));
  const auditView = auditLogs.filter(l =>
    (!auditFilter || `${l.system} ${l.event} ${l.status} ${l.detail}`.toLowerCase().includes(auditFilter.toLowerCase())) &&
    (auditStatusFilter === 'All' || l.status === auditStatusFilter) &&
    (auditSystemFilter === 'All' || l.system === auditSystemFilter)
  );
  const auditOk = auditLogs.filter(l => ['Success', 'Allow', 'Clean', 'Certified', 'Indexed', 'Active', 'Provisioned'].includes(l.status)).length;
  const auditBad = auditLogs.filter(l => ['Denied', 'Deny', 'Revoked', 'Expired', 'Blocked', 'LOCKED'].includes(l.status)).length;

  const cpActionIndex = IAM_TOOLS_CATALOG.flatMap(t => t.actions.map(a => ({ tool: t, action: a })));
  const cpResults = cpSearch
    ? cpActionIndex.filter(({ tool, action }) => `${tool.name} ${tool.category} ${action.name} ${action.endpoint}`.toLowerCase().includes(cpSearch.toLowerCase()))
    : [];
  const cpSelObj = cpSelected ? cpActionIndex.find(x => x.tool.id === cpSelected.toolId && x.action.id === cpSelected.actionId) : null;
  const connectedCount = Object.values(connections).filter(Boolean).length;

  const saveVersion = (label) => {
    if (policyVersions[0] && policyVersions[0].text === policyDoc) {
      setAlertMessage({ type: 'warning', title: 'Nothing to save', text: 'Policy is unchanged since the last version.' });
      return;
    }
    const v = { id: `v${policyVersions.length}`, ts: nowStamp(), label: label || `Edit ${policyVersions.length}`, text: policyDoc };
    setPolicyVersions(prev => [v, ...prev]);
    pushAudit({ system: 'Policy Engine', event: 'Policy version committed', status: 'Success', detail: `${v.id} · ${v.label}` });
    setAlertMessage({ type: 'success', title: 'Version saved', text: `Snapshot ${v.id} committed to history.` });
  };
  const restoreVersion = (v) => {
    setPolicyDoc(v.text);
    try { JSON.parse(v.text); setPolicyParseStatus({ valid: true, error: null }); } catch (e) { setPolicyParseStatus({ valid: false, error: e.message }); }
    pushAudit({ system: 'Policy Engine', event: 'Policy rolled back', status: 'Success', detail: `Restored ${v.id} · ${v.label}` });
    setAlertMessage({ type: 'success', title: 'Rollback complete', text: `Active policy reverted to ${v.id}.` });
  };
  const diffTarget = policyVersions.find(v => v.id === diffVersionId);
  const diff = diffTarget ? diffLines(diffTarget.text, policyDoc) : null;

  // ---- access graph layout ----
  const GRAPH_W = 880, COL_X = [70, 320, 570, 810];
  const colSpread = (count, top = 60, bottom = 560) => {
    if (count === 1) return [(top + bottom) / 2];
    const step = (bottom - top) / (count - 1);
    return Array.from({ length: count }, (_, i) => top + i * step);
  };
  const gRoles = rolesCatalog.map(r => r.id);
  const gScopes = scopeUniverse;
  const gResources = [...documents.map(d => d.id), '*'];
  const rolesY = colSpread(gRoles.length);
  const scopesY = colSpread(gScopes.length);
  const resY = colSpread(gResources.length);
  // scope → resource edges from Allow statements
  let scopeResEdges = [];
  try {
    const pol = JSON.parse(policyDoc);
    (pol.Statement || []).forEach(s => {
      if (s.Effect === 'Allow' && s.Principal?.Scopes) {
        s.Principal.Scopes.forEach(sc => (s.Resource || []).forEach(res => scopeResEdges.push([sc, res])));
      }
    });
  } catch { scopeResEdges = []; }
  const nodeActive = (type, id) => {
    if (type === 'identity') return true;
    if (type === 'role') return activeUserRoles.includes(id);
    if (type === 'scope') return heldScopes.includes(id);
    if (type === 'resource') return true;
    return false;
  };
  const isHi = (type, id) => {
    if (!graphHover) return null;
    const [ht, hid] = graphHover;
    if (ht === type && hid === id) return true;
    if (ht === 'role' && type === 'scope') return (rolesCatalog.find(r => r.id === hid)?.scopes || []).includes(id);
    if (ht === 'scope' && type === 'role') return (rolesCatalog.find(r => r.id === id)?.scopes || []).includes(hid);
    if (ht === 'scope' && type === 'resource') return scopeResEdges.some(([sc, res]) => sc === hid && res === id);
    if (ht === 'resource' && type === 'scope') return scopeResEdges.some(([sc, res]) => res === hid && sc === id);
    return null;
  };

  if (!authed) {
    return (
      <div className="min-h-screen flex items-center justify-center p-4 text-zinc-100"
           style={{ fontFamily: "'Sora', ui-sans-serif, system-ui, sans-serif", background: 'radial-gradient(60rem 60rem at 18% -12%, rgba(251,191,36,.10), transparent 60%), radial-gradient(50rem 50rem at 112% 18%, rgba(99,102,241,.10), transparent 55%), #09090b' }}>
        <style>{`@import url('https://fonts.googleapis.com/css2?family=Syne:wght@700;800&family=Sora:wght@300;400;500;600&family=JetBrains+Mono:wght@400;500;700&display=swap');.obx-wordmark{font-family:'Syne',sans-serif;font-weight:800;letter-spacing:-.04em;background:linear-gradient(92deg,#fde68a,#fbbf24 45%,#f59e0b);-webkit-background-clip:text;background-clip:text;color:transparent;}.ui-mono{font-family:'JetBrains Mono',monospace;}.ui-display{font-family:'Syne',sans-serif;}`}</style>
        <div className="w-full max-w-md">
          <div className="flex items-center gap-3 mb-8 justify-center">
            <div className="h-11 w-11 rounded-xl bg-zinc-950 border border-amber-400/40 flex items-center justify-center shadow-lg shadow-amber-400/10"><KeyRound className="w-5 h-5 text-amber-400" aria-hidden="true" /></div>
            <div>
              <div className="obx-wordmark text-2xl leading-none">OMNIBRAIN</div>
              <div className="ui-mono text-[10px] text-zinc-500 tracking-wide mt-0.5">IAM CONSOLE · zero trust access</div>
            </div>
          </div>

          <div className="bg-zinc-900/70 border border-zinc-800 rounded-2xl p-6 backdrop-blur space-y-4">
            <div>
              <h1 className="ui-display text-lg font-bold text-zinc-100">Sign in</h1>
              <p className="text-xs text-zinc-500">Authenticate to access the control plane.</p>
            </div>

            {loginError && (
              <div className="flex items-center gap-2 p-2.5 rounded-lg bg-rose-500/10 border border-rose-500/30 text-rose-300 ui-mono text-[11px]"><AlertTriangle className="w-3.5 h-3.5 shrink-0" aria-hidden="true" />{loginError}</div>
            )}

            <div className="space-y-3">
              <div>
                <label className="block ui-mono text-[10px] text-zinc-500 uppercase mb-1">Email</label>
                <input type="email" value={loginEmail} onChange={e => setLoginEmail(e.target.value)} placeholder="you@omnibrain.net"
                  className="w-full bg-zinc-950 border border-zinc-800 rounded-lg px-3 py-2 text-sm text-zinc-200 outline-none focus:border-amber-400" />
              </div>
              <div>
                <label className="block ui-mono text-[10px] text-zinc-500 uppercase mb-1">Password</label>
                <input type="password" value={loginPassword} onChange={e => setLoginPassword(e.target.value)}
                  onKeyDown={e => { if (e.key === 'Enter') doLogin(loginEmail, loginPassword); }} placeholder="••••••••"
                  className="w-full bg-zinc-950 border border-zinc-800 rounded-lg px-3 py-2 text-sm text-zinc-200 outline-none focus:border-amber-400" />
              </div>
            </div>

            <button onClick={() => doLogin(loginEmail, loginPassword)} disabled={loggingIn || !loginEmail || !loginPassword}
              className="w-full py-2.5 rounded-lg bg-amber-400 hover:bg-amber-300 disabled:opacity-50 text-zinc-950 font-bold text-sm ui-mono transition-colors flex items-center justify-center gap-2">
              {loggingIn ? <><Clock className="w-4 h-4 animate-spin" aria-hidden="true" /> Authenticating…</> : <><Lock className="w-4 h-4" aria-hidden="true" /> Sign in</>}
            </button>

            <div className="flex items-center gap-3"><div className="flex-1 h-px bg-zinc-800" /><span className="ui-mono text-[10px] text-zinc-600">or continue with</span><div className="flex-1 h-px bg-zinc-800" /></div>
            <div className="grid grid-cols-2 gap-2">
              <button onClick={() => ssoLogin('Okta')} disabled={loggingIn} className="py-2 rounded-lg bg-zinc-950 border border-zinc-800 hover:border-zinc-700 text-zinc-200 ui-mono text-xs transition-colors disabled:opacity-50">Okta SSO</button>
              <button onClick={() => ssoLogin('Entra')} disabled={loggingIn} className="py-2 rounded-lg bg-zinc-950 border border-zinc-800 hover:border-zinc-700 text-zinc-200 ui-mono text-xs transition-colors disabled:opacity-50">Entra ID</button>
            </div>
          </div>

          <div className="mt-4 p-3 bg-zinc-900/40 border border-zinc-800 rounded-xl">
            <div className="ui-mono text-[10px] text-zinc-500 uppercase mb-1.5">Demo credentials — click to fill</div>
            <div className="space-y-1">
              {DEMO_ACCOUNTS.map(a => (
                <button key={a.email} onClick={() => { setLoginEmail(a.email); setLoginPassword('omnibrain'); setLoginError(''); }}
                  className="w-full flex items-center justify-between ui-mono text-[11px] text-zinc-400 hover:text-amber-300 transition-colors">
                  <span>{a.email}</span><span className="text-zinc-600">{a.roles[0].replace('ROLE_', '')}</span>
                </button>
              ))}
              <div className="ui-mono text-[10px] text-zinc-600 pt-1.5 border-t border-zinc-800/60 mt-1">password for all: <span className="text-amber-300">omnibrain</span></div>
            </div>
          </div>

          <p className="text-center ui-mono text-[10px] text-zinc-600 mt-4">Simulated authentication · for demonstration only</p>
        </div>
      </div>
    );
  }

  return (
    <div className="obx-root min-h-screen bg-zinc-950 text-zinc-100 flex flex-col selection:bg-amber-400 selection:text-zinc-950"
         style={{ fontFamily: "'Sora', ui-sans-serif, system-ui, sans-serif" }}>

      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Syne:wght@600;700;800&family=Sora:wght@300;400;500;600&family=JetBrains+Mono:wght@400;500;700&display=swap');
        .ui-display{font-family:'Syne',ui-sans-serif,system-ui,sans-serif;letter-spacing:-0.025em;}
        .ui-mono,.font-mono{font-family:'JetBrains Mono',ui-monospace,SFMono-Regular,monospace !important;}

        /* --- signature wordmark --- */
        .obx-wordmark{
          font-family:'Syne',sans-serif;font-weight:800;letter-spacing:-0.04em;
          background:linear-gradient(92deg,#fde68a,#fbbf24 45%,#f59e0b);
          -webkit-background-clip:text;background-clip:text;color:transparent;
        }
        .obx-mark{position:relative;}
        .obx-mark::after{
          content:'';position:absolute;inset:-3px;border-radius:14px;
          background:conic-gradient(from 0deg,#fbbf24,#6366f1,#10b981,#fbbf24);
          filter:blur(7px);opacity:.45;z-index:-1;animation:obxSpin 6s linear infinite;
        }
        @keyframes obxSpin{to{transform:rotate(360deg);}}

        /* --- atmospheric backdrop (sits behind all content) --- */
        .obx-root::before{
          content:'';position:fixed;inset:0;z-index:0;pointer-events:none;
          background:
            radial-gradient(55rem 55rem at 10% -12%, rgba(251,191,36,.12), transparent 60%),
            radial-gradient(48rem 48rem at 112% 8%, rgba(99,102,241,.12), transparent 55%),
            radial-gradient(40rem 40rem at 50% 118%, rgba(16,185,129,.08), transparent 60%);
          animation:obxDrift 26s ease-in-out infinite alternate;
        }
        .obx-root::after{
          content:'';position:fixed;inset:0;z-index:0;pointer-events:none;opacity:.55;
          background-image:
            linear-gradient(rgba(255,255,255,.022) 1px, transparent 1px),
            linear-gradient(90deg, rgba(255,255,255,.022) 1px, transparent 1px);
          background-size:44px 44px;
          -webkit-mask-image:radial-gradient(ellipse 85% 65% at 50% 25%, #000 55%, transparent 100%);
                  mask-image:radial-gradient(ellipse 85% 65% at 50% 25%, #000 55%, transparent 100%);
        }
        .obx-root > *{position:relative;z-index:1;}
        @keyframes obxDrift{from{transform:translate3d(0,0,0);}to{transform:translate3d(-1.5%,-2.5%,0);}}

        /* --- custom scrollbars --- */
        *{scrollbar-color:#3f3f46 transparent;scrollbar-width:thin;}
        *::-webkit-scrollbar{width:10px;height:10px;}
        *::-webkit-scrollbar-track{background:transparent;}
        *::-webkit-scrollbar-thumb{background:#27272a;border-radius:9px;border:2px solid transparent;background-clip:padding-box;}
        *::-webkit-scrollbar-thumb:hover{background:#52525b;background-clip:padding-box;}

        .animate-fadeIn{animation:fadeIn .35s ease both;}
        @keyframes fadeIn{from{opacity:0;transform:translateY(6px);}to{opacity:1;transform:none;}}
        @media (prefers-reduced-motion: reduce){
          *{animation:none !important;transition:none !important;}
        }
        /* Accessibility: visible keyboard focus everywhere */
        :focus-visible{outline:2px solid #fbbf24;outline-offset:2px;border-radius:6px;}
        button:focus:not(:focus-visible),a:focus:not(:focus-visible){outline:none;}
        .sr-only{position:absolute;width:1px;height:1px;padding:0;margin:-1px;overflow:hidden;clip:rect(0,0,0,0);white-space:nowrap;border:0;}
        .skip-link{position:absolute;left:-999px;top:0;z-index:60;background:#fbbf24;color:#09090b;padding:8px 14px;border-radius:0 0 8px 0;font-weight:700;}
        .skip-link:focus{left:0;}
      `}</style>

      <a href="#main-content" className="skip-link ui-mono text-sm">Skip to main content</a>

      {/* HEADER */}
      <header className="border-b border-zinc-800 bg-zinc-900/70 backdrop-blur sticky top-0 z-40 px-4 py-3 flex items-center justify-between">
        <div className="flex items-center gap-3">
          <div className="obx-mark h-10 w-10 rounded-xl bg-zinc-950 border border-amber-400/40 flex items-center justify-center shadow-lg shadow-amber-400/10">
            <KeyRound className="w-5 h-5 text-amber-400" />
          </div>
          <div>
            <div className="flex items-center gap-2">
              <span className="obx-wordmark text-xl">OMNIBRAIN</span>
              <span className="ui-mono text-[10px] bg-amber-400/10 text-amber-300 px-1.5 py-0.5 rounded border border-amber-400/30">IAM CONSOLE</span>
            </div>
            <p className="ui-mono text-[11px] text-zinc-500 tracking-wide">zero trust · identity mesh · llm governance</p>
          </div>
        </div>

        <div className="flex items-center gap-2.5">
          {pamLeaseActive && (
            <div className="ui-mono bg-amber-400/10 border border-amber-400/30 text-amber-300 px-3 py-1.5 rounded-lg text-xs flex items-center gap-2">
              <Unlock className="w-3.5 h-3.5" /> PAM lease {pamLeaseTimeLeft}s
            </div>
          )}
          <div className="hidden sm:flex items-center gap-2 bg-zinc-900 border border-zinc-800 px-3 py-1.5 rounded-lg ui-mono text-xs">
            <span className="text-zinc-500">Lifecycle</span>
            <span className={`font-bold ${
              userLifecycleStatus === 'Terminated' ? 'text-rose-400' :
              userLifecycleStatus === 'New Hire Onboarding' ? 'text-sky-400' :
              userLifecycleStatus === 'Role Transfer' ? 'text-amber-400' : 'text-emerald-400'
            }`}>{userLifecycleStatus}</span>
          </div>
          <button onClick={() => setCmdOpen(true)} aria-label="Open command palette (Command or Control K)"
                  className="hidden sm:flex items-center gap-2 px-3 py-1.5 rounded-lg border border-zinc-700 bg-zinc-800 text-xs text-zinc-400 ui-mono hover:bg-zinc-700 transition-colors">
            <Command aria-hidden="true" className="w-3.5 h-3.5" /> ⌘K
          </button>
          <button onClick={() => setShowApiKeyModal(true)}
                  className="flex items-center gap-2 px-3 py-1.5 rounded-lg border border-zinc-700 bg-zinc-800 text-xs text-zinc-300 ui-mono hover:bg-zinc-700 transition-colors">
            <Settings2 className="w-3.5 h-3.5" /> Model
          </button>
          {authUser && (
            <div className="flex items-center gap-2 pl-2 ml-1 border-l border-zinc-800">
              <div className="hidden md:block text-right leading-tight">
                <div className="ui-mono text-[11px] text-zinc-300">{authUser.name}</div>
                <div className="ui-mono text-[9px] text-zinc-500">{authUser.email}</div>
              </div>
              <div className="h-8 w-8 rounded-full bg-amber-400/15 border border-amber-400/40 flex items-center justify-center text-amber-300 ui-mono text-xs font-bold">{authUser.name.charAt(0)}</div>
              <button onClick={signOut} aria-label="Sign out"
                      className="flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-zinc-700 bg-zinc-800 text-xs text-zinc-300 ui-mono hover:bg-rose-500/15 hover:border-rose-500/40 hover:text-rose-300 transition-colors">
                <Lock className="w-3.5 h-3.5" aria-hidden="true" /> Sign out
              </button>
            </div>
          )}
        </div>
      </header>

      {/* TENANT SWITCHER */}
      <div className="bg-zinc-900/80 border-b border-zinc-800 px-5 py-3 flex flex-col md:flex-row md:items-center justify-between gap-3 z-30">
        <div className="flex items-center gap-2.5">
          <Eyebrow>Industry blueprint</Eyebrow>
          <span className="ui-mono text-[10px] bg-zinc-800 text-zinc-400 px-2 py-0.5 rounded">live switcher</span>
        </div>
        <div className="flex flex-wrap gap-2 w-full md:w-auto">
          {[
            { id: 'Financial-Workforce', name: 'Acme Bank · Workforce', desc: 'Okta + CyberArk + SailPoint' },
            { id: 'FedRAMP-GovCloud', name: 'Federal · GovCloud', desc: 'PingFederate + Saviynt' },
            { id: 'HighVolume-B2C', name: 'Omni Retail · CIAM', desc: 'ForgeRock customer IAM' }
          ].map(p => (
            <button key={p.id} onClick={() => applyIndustryPreset(p.id)}
              className={`flex-1 md:flex-initial text-left px-4 py-2 rounded-xl ui-mono text-xs border transition-colors ${
                selectedTenantPreset === p.id ? 'bg-amber-400/10 border-amber-400/40 text-amber-300' : 'bg-zinc-950 border-zinc-800 text-zinc-400 hover:text-zinc-200 hover:border-zinc-700'
              }`}>
              <div className="font-bold">{p.name}</div>
              <div className="text-[10px] text-zinc-500">{p.desc}</div>
            </button>
          ))}
        </div>
      </div>

      {/* ALERT */}
      {alertMessage && (
        <div role="status" aria-live="polite" className={`px-5 py-2.5 text-xs ui-mono border-b flex justify-between items-center z-30 ${
          alertMessage.type === 'error' ? 'bg-rose-950/40 border-rose-500/30 text-rose-300' :
          alertMessage.type === 'warning' ? 'bg-amber-950/40 border-amber-500/30 text-amber-300' :
          'bg-emerald-950/30 border-emerald-500/30 text-emerald-300'
        }`}>
          <div className="flex items-center gap-3"><span className="font-bold uppercase">[{alertMessage.title}]</span><span>{alertMessage.text}</span></div>
          <button onClick={() => setAlertMessage(null)} aria-label="Dismiss notification" className="text-zinc-400 hover:text-zinc-200">✕</button>
        </div>
      )}

      {/* SoD WARNING */}
      {currentViolations.length > 0 && (
        <div role="alert" className="bg-rose-950/40 border-b border-rose-500/40 text-rose-300 px-5 py-2.5 text-xs flex items-center justify-between z-30">
          <div className="flex items-center gap-2.5">
            <AlertTriangle aria-hidden="true" className="w-4 h-4" />
            <span><strong>SoD breach ({currentViolations[0].severity}):</strong> {currentViolations[0].title}. Overlapping privileges create a regulatory conflict.</span>
          </div>
          <button onClick={() => { setActiveTab('security'); setSecuritySubTab('lifecycle-jml'); }}
            className="ui-mono text-[10px] bg-rose-500/20 hover:bg-rose-500/30 text-rose-200 px-3 py-1 rounded-lg border border-rose-500/30 transition-colors">
            Review governance
          </button>
        </div>
      )}

      {/* LAYOUT */}
      <div className="flex-1 flex flex-col md:flex-row overflow-hidden">
        <aside aria-label="Primary" className="w-full md:w-64 bg-zinc-900/50 border-b md:border-b-0 md:border-r border-zinc-800 p-3 flex flex-col gap-1 overflow-x-auto shrink-0">
          <nav aria-label="Sections" className="flex flex-col gap-1">
          <NavItem icon={LayoutDashboard} label="Cockpit" active={activeTab === 'cockpit'} onClick={() => setActiveTab('cockpit')} />
          <NavItem icon={UserPlus} label="Onboard identity" active={activeTab === 'onboard'} onClick={() => setActiveTab('onboard')} />
          <NavItem icon={FileSpreadsheet} label="Bulk import" active={activeTab === 'import'} onClick={() => setActiveTab('import')} />
          <NavItem icon={Gauge} label="Posture" active={activeTab === 'posture'} onClick={() => setActiveTab('posture')} />
          <NavItem icon={ShieldAlert} label="Sentinel" active={activeTab === 'sentinel'} onClick={() => setActiveTab('sentinel')} />
          <NavItem icon={Grid3x3} label="Access Control" active={activeTab === 'accesscontrol'} onClick={() => setActiveTab('accesscontrol')} />
          <NavItem icon={ArrowLeftRight} label="Migrate" active={activeTab === 'migrate'} onClick={() => setActiveTab('migrate')} />
          <NavItem icon={FileClock} label="Audit logs" active={activeTab === 'audit'} onClick={() => setActiveTab('audit')} />
          <NavItem icon={Grid3x3} label="Control plane" active={activeTab === 'controlplane'} onClick={() => setActiveTab('controlplane')} />
          <NavItem icon={UserCog} label="Specialist profile" active={activeTab === 'overview'} onClick={() => setActiveTab('overview')} />
          <NavItem icon={Network} label="Operator console" active={activeTab === 'operations'} onClick={() => setActiveTab('operations')} />
          <NavItem icon={GitBranch} label="Protocols" active={activeTab === 'protocols'} onClick={() => setActiveTab('protocols')} />
          <NavItem icon={TerminalSquare} label="Automation scripts" active={activeTab === 'scripts'} onClick={() => setActiveTab('scripts')} />
          <NavItem icon={Shield} label="Identity mesh" active={activeTab === 'security'} onClick={() => setActiveTab('security')} />
          <NavItem icon={Bot} label="Brain chat" active={activeTab === 'brain'} onClick={() => setActiveTab('brain')} />
          <NavItem icon={FolderLock} label="Document vault" active={activeTab === 'vault'} onClick={() => setActiveTab('vault')} />
          <NavItem icon={Waypoints} label="Access graph" active={activeTab === 'graph'} onClick={() => setActiveTab('graph')} />
          <NavItem icon={ServerCog} label="Backend" active={activeTab === 'backend'} onClick={() => setActiveTab('backend')} />
          </nav>

          <div className="mt-auto pt-3">
            <Panel className="p-3 space-y-2">
              <Eyebrow>Active claims</Eyebrow>
              <div className="flex flex-wrap gap-1">
                {activeUserRoles.map(r => (
                  <span key={r} className="ui-mono text-[9px] bg-amber-400/10 text-amber-300 border border-amber-400/25 rounded px-1.5 py-0.5">{r}</span>
                ))}
              </div>
              <div className="ui-mono text-[9px] text-zinc-500 truncate">dir: {activeDir} · iga: {igaProvider}</div>
              <div className="flex items-center justify-between pt-1 border-t border-zinc-800">
                <span className="ui-mono text-[9px] text-zinc-500">trust score</span>
                <span className={`ui-mono text-[10px] font-bold text-${posture.band.tone}-400`}>{posture.score} · {posture.band.label}</span>
              </div>
            </Panel>
          </div>
        </aside>

        <main id="main-content" tabIndex={-1} role="main" className="flex-1 flex flex-col bg-zinc-950 overflow-y-auto">

          {/* COCKPIT — all dashboards integrated */}
          {activeTab === 'cockpit' && (() => {
            const j = decodeJwt(jwtToken);
            const secsLeft = j.payload?.exp ? Math.max(0, j.payload.exp - Math.floor(nowTick / 1000)) : null;
            const restricted = documents.filter(d => d.confidentiality === 'Restricted').length;
            const indexing = documents.filter(d => d.status === 'Indexing').length;
            const CardHead = ({ title, tab }) => (
              <div className="flex items-center justify-between mb-3">
                <Eyebrow>{title}</Eyebrow>
                {tab && <button onClick={() => setActiveTab(tab)} className="ui-mono text-[10px] text-amber-400/80 hover:text-amber-300 flex items-center gap-0.5">open <ChevronRight className="w-3 h-3" /></button>}
              </div>
            );
            return (
              <div className="p-6 max-w-7xl mx-auto w-full space-y-5 animate-fadeIn">
                <div className="flex flex-col md:flex-row md:items-end justify-between gap-3 border-b border-zinc-800 pb-4">
                  <div>
                    <Eyebrow>Unified cockpit</Eyebrow>
                    <h2 className="ui-display text-2xl font-bold text-zinc-100 mt-1">Everything, one screen</h2>
                    <p className="text-xs text-zinc-400">Live tiles from every module — posture, connectors, identity, governance, knowledge base — wired to the same session state.</p>
                  </div>
                  <div className="flex flex-wrap gap-2">
                    <button onClick={() => triggerSSORedirectSim()} className="ui-mono text-xs px-3 py-2 rounded-lg bg-zinc-800 hover:bg-zinc-700 border border-zinc-700 text-zinc-200 transition-colors flex items-center gap-1.5"><Activity className="w-3.5 h-3.5" aria-hidden="true" /> Refresh claims</button>
                    <button onClick={() => { if (!pamLeaseActive) triggerPamLeaseRequest(); }} className="ui-mono text-xs px-3 py-2 rounded-lg bg-zinc-800 hover:bg-zinc-700 border border-zinc-700 text-zinc-200 transition-colors flex items-center gap-1.5"><KeyRound className="w-3.5 h-3.5" aria-hidden="true" /> {pamLeaseActive ? `Lease ${pamLeaseTimeLeft}s` : 'PAM checkout'}</button>
                    <button onClick={() => downloadAudit('csv')} className="ui-mono text-xs px-3 py-2 rounded-lg bg-zinc-800 hover:bg-zinc-700 border border-zinc-700 text-zinc-200 transition-colors flex items-center gap-1.5"><Download className="w-3.5 h-3.5" aria-hidden="true" /> Export audit</button>
                    <button onClick={() => setCmdOpen(true)} className="ui-mono text-xs px-3 py-2 rounded-lg bg-amber-400 hover:bg-amber-300 text-zinc-950 font-bold transition-colors flex items-center gap-1.5"><Command className="w-3.5 h-3.5" aria-hidden="true" /> ⌘K</button>
                  </div>
                </div>

                {/* row 1: trust + KPIs */}
                <div className="grid grid-cols-1 lg:grid-cols-3 gap-5">
                  <Panel className="p-5 flex flex-col items-center justify-center text-center">
                    <CardHead title="Trust score" tab="posture" />
                    <RiskGauge score={posture.score} tone={posture.band.tone} />
                    <span className={`ui-mono text-xs font-bold text-${posture.band.tone}-400`}>{posture.band.label} posture</span>
                  </Panel>
                  <div className="lg:col-span-2 grid grid-cols-2 sm:grid-cols-3 gap-4 content-start">
                    {[
                      { label: 'Active claims', value: activeUserRoles.length, sub: activeUserRoles.join(', '), icon: Users, tab: 'security' },
                      { label: 'SoD violations', value: currentViolations.length, sub: currentViolations.length ? currentViolations[0].severity : 'none', icon: AlertTriangle, tone: currentViolations.length ? 'rose' : 'emerald', tab: 'security' },
                      { label: 'Connectors', value: `${connectedCount}/${IAM_TOOLS_CATALOG.length}`, sub: 'linked', icon: Grid3x3, tab: 'controlplane' },
                      { label: 'Indexed chunks', value: documents.reduce((a, d) => a + (d.chunks || 0), 0), sub: `${documents.length} docs`, icon: FolderLock, tab: 'vault' },
                      { label: 'Audit events', value: auditLogs.length, sub: 'session', icon: ScrollText, tab: 'security' },
                      { label: 'Lifecycle', value: userLifecycleStatus.split(' ')[0], sub: userLifecycleStatus, icon: Workflow, tab: 'security' }
                    ].map((k, i) => (
                      <button key={i} onClick={() => setActiveTab(k.tab)} className="text-left">
                        <Panel className="p-4 hover:border-zinc-700 transition-colors h-full">
                          <div className="flex items-center justify-between mb-2"><Eyebrow>{k.label}</Eyebrow><k.icon className={`w-4 h-4 text-${k.tone || 'amber'}-400`} aria-hidden="true" /></div>
                          <div className={`ui-display text-2xl font-bold text-${k.tone ? k.tone + '-400' : 'zinc-100'}`}>{k.value}</div>
                          <div className="ui-mono text-[10px] text-zinc-500 truncate mt-0.5">{k.sub}</div>
                        </Panel>
                      </button>
                    ))}
                  </div>
                </div>

                {/* row 2: connectors + risk + identity */}
                <div className="grid grid-cols-1 lg:grid-cols-3 gap-5">
                  <Panel className="p-5">
                    <CardHead title="Connected platforms" tab="controlplane" />
                    <div className="grid grid-cols-2 gap-2">
                      {IAM_TOOLS_CATALOG.map(t => (
                        <div key={t.id} className="flex items-center gap-2 p-2 rounded-lg bg-zinc-950 border border-zinc-800">
                          <span className={`h-2 w-2 rounded-full ${connections[t.id] ? 'bg-emerald-400' : 'bg-zinc-700'}`} />
                          <span className="ui-mono text-[10px] text-zinc-300 truncate">{t.name.split(' ')[0]}</span>
                        </div>
                      ))}
                    </div>
                    <button onClick={() => runBroadcast(BROADCAST_OPS[0])} disabled={cpBusy}
                      className="mt-3 w-full py-2 rounded-lg bg-zinc-800 hover:bg-zinc-700 disabled:opacity-50 border border-zinc-700 ui-mono text-[11px] text-zinc-200 transition-colors">
                      {cpBusy ? 'Broadcasting…' : 'Run org-wide sweep'}
                    </button>
                  </Panel>

                  <Panel className="p-5">
                    <CardHead title="Risk signals" tab="posture" />
                    <div className="space-y-2">
                      {posture.factors.slice(0, 4).map((f, i) => (
                        <div key={i} className="flex items-center justify-between text-xs text-zinc-300">
                          <span className="flex items-center gap-2"><span className={`h-2 w-2 rounded-full ${f.severity === 'high' ? 'bg-rose-400' : f.severity === 'med' ? 'bg-amber-400' : f.severity === 'low' ? 'bg-sky-400' : 'bg-emerald-400'}`} />{f.label}</span>
                          <span className="ui-mono text-[10px] text-zinc-500">{f.impact ? `−${f.impact}` : '✓'}</span>
                        </div>
                      ))}
                    </div>
                  </Panel>

                  <Panel className="p-5">
                    <CardHead title="Identity & federation" tab="security" />
                    <div className="space-y-1.5 ui-mono text-xs">
                      <div className="flex justify-between border-b border-zinc-800 pb-1.5"><span className="text-zinc-500">SSO</span><span className="text-amber-400">{activeDir}</span></div>
                      <div className="flex justify-between border-b border-zinc-800 pb-1.5"><span className="text-zinc-500">Governed by</span><span className="text-sky-400">{igaProvider}</span></div>
                      <div className="flex justify-between border-b border-zinc-800 pb-1.5"><span className="text-zinc-500">Vault</span><span className={pamLeaseActive ? 'text-emerald-400' : 'text-rose-400'}>{pamProvider} {pamLeaseActive ? '(open)' : '(locked)'}</span></div>
                      <div className="flex justify-between"><span className="text-zinc-500">Token</span><span className={secsLeft === 0 ? 'text-rose-400' : 'text-emerald-400'}>{secsLeft === null ? '—' : secsLeft === 0 ? 'expired' : `${Math.floor(secsLeft / 60)}m ${secsLeft % 60}s`}</span></div>
                    </div>
                  </Panel>
                </div>

                {/* row 3: charts */}
                <div className="grid grid-cols-1 lg:grid-cols-2 gap-5">
                  <Panel className="p-5">
                    <CardHead title="Audit outcomes" tab="security" />
                    <ResponsiveContainer width="100%" height={190}>
                      <BarChart data={auditChart}>
                        <XAxis dataKey="name" stroke="#71717a" fontSize={11} tickLine={false} axisLine={false} />
                        <YAxis stroke="#71717a" fontSize={11} tickLine={false} axisLine={false} allowDecimals={false} />
                        <Tooltip cursor={{ fill: '#27272a55' }} contentStyle={{ background: '#18181b', border: '1px solid #3f3f46', borderRadius: 8, fontSize: 12, fontFamily: 'JetBrains Mono' }} />
                        <Bar dataKey="value" radius={[6, 6, 0, 0]}>{auditChart.map((e, i) => <Cell key={i} fill={e.fill} />)}</Bar>
                      </BarChart>
                    </ResponsiveContainer>
                  </Panel>
                  <Panel className="p-5">
                    <CardHead title={`Granted scopes (${heldScopes.length}/${scopeUniverse.length})`} tab="graph" />
                    <ResponsiveContainer width="100%" height={190}>
                      <PieChart>
                        <Pie data={scopeChart.map(s => ({ ...s, value: 1 }))} dataKey="value" nameKey="name" innerRadius={45} outerRadius={80} paddingAngle={2}>
                          {scopeChart.map((e, i) => <Cell key={i} fill={e.fill} />)}
                        </Pie>
                        <Tooltip contentStyle={{ background: '#18181b', border: '1px solid #3f3f46', borderRadius: 8, fontSize: 12, fontFamily: 'JetBrains Mono' }} formatter={(v, n) => [heldScopes.includes(n) ? 'granted' : 'denied', n]} />
                      </PieChart>
                    </ResponsiveContainer>
                  </Panel>
                </div>

                {/* row 4: knowledge base + recent activity + ask */}
                <div className="grid grid-cols-1 lg:grid-cols-3 gap-5">
                  <Panel className="p-5">
                    <CardHead title="Knowledge base" tab="vault" />
                    <div className="flex gap-2 mb-3 ui-mono text-[10px]">
                      <span className="px-2 py-1 rounded bg-zinc-800 text-zinc-300">{documents.length} docs</span>
                      <span className="px-2 py-1 rounded bg-rose-500/10 text-rose-400 border border-rose-500/20">{restricted} restricted</span>
                      {indexing > 0 && <span className="px-2 py-1 rounded bg-sky-500/10 text-sky-400 border border-sky-500/20">{indexing} indexing</span>}
                    </div>
                    <div className="space-y-1.5">
                      {documents.slice(0, 4).map(d => (
                        <div key={d.id} className="flex items-center justify-between text-xs">
                          <span className="text-zinc-300 truncate ui-mono">{d.name}</span>
                          <span className="ui-mono text-[10px] text-zinc-500">{d.chunks}c</span>
                        </div>
                      ))}
                    </div>
                  </Panel>

                  <Panel className="p-5">
                    <CardHead title="Recent activity" tab="security" />
                    <div className="space-y-1.5">
                      {auditLogs.slice(0, 5).map((l, i) => (
                        <div key={i} className="flex items-start gap-2 ui-mono text-[10px]">
                          <span className="text-zinc-600">{l.timestamp.substring(11)}</span>
                          <span className="text-amber-400 shrink-0">{l.system.split(' ')[0]}</span>
                          <span className="text-zinc-400 truncate">{l.event}</span>
                        </div>
                      ))}
                    </div>
                  </Panel>

                  <Panel className="p-5 flex flex-col">
                    <CardHead title="Ask the brain" tab="brain" />
                    <p className="text-xs text-zinc-400 mb-3 flex-1">Query the knowledge base from here — it jumps to the chat and runs under your current claims.</p>
                    <form onSubmit={e => { e.preventDefault(); if (!cockpitAsk.trim()) return; const q = cockpitAsk; setCockpitAsk(''); setActiveTab('brain'); handleSendMessage(q); }} className="flex gap-2">
                      <input value={cockpitAsk} onChange={e => setCockpitAsk(e.target.value)} aria-label="Ask the brain"
                        placeholder="What is OmniBrain's architecture?"
                        className="flex-1 bg-zinc-950 border border-zinc-800 focus:border-amber-400 rounded-lg px-3 py-2 text-xs text-zinc-200 placeholder-zinc-600" />
                      <button type="submit" className="px-3 py-2 rounded-lg bg-amber-400 hover:bg-amber-300 text-zinc-950 font-bold transition-colors"><Send className="w-4 h-4" aria-hidden="true" /></button>
                    </form>
                  </Panel>
                </div>
              </div>
            );
          })()}

          {/* IDENTITY ONBOARDING WIZARD (JOINER) */}
          {activeTab === 'onboard' && (
            <div className="p-6 max-w-4xl mx-auto w-full space-y-6 animate-fadeIn">
              <div className="border-b border-zinc-800 pb-4">
                <Eyebrow>Joiner workflow</Eyebrow>
                <h2 className="ui-display text-2xl font-bold text-zinc-100 mt-1">Onboard a new identity</h2>
                <p className="text-xs text-zinc-400">Provision a new hire across every connected platform with birthright entitlements and a live Segregation-of-Duties check.</p>
              </div>

              {/* stepper */}
              <ol className="flex items-center gap-2" aria-label="Onboarding steps">
                {[[1, 'Identity'], [2, 'Entitlements'], [3, 'Provision'], [4, 'Done']].map(([n, label], i) => (
                  <li key={n} className="flex items-center gap-2 flex-1">
                    <div className={`flex items-center gap-2 ${obStep >= n ? '' : 'opacity-50'}`}>
                      <span className={`h-7 w-7 rounded-full flex items-center justify-center ui-mono text-xs font-bold border ${obStep > n ? 'bg-emerald-500 border-emerald-400 text-zinc-950' : obStep === n ? 'bg-amber-400 border-amber-300 text-zinc-950' : 'bg-zinc-950 border-zinc-700 text-zinc-500'}`}>{obStep > n ? '✓' : n}</span>
                      <span className={`ui-mono text-[11px] ${obStep === n ? 'text-amber-400 font-bold' : 'text-zinc-400'}`}>{label}</span>
                    </div>
                    {i < 3 && <div className={`flex-1 h-px ${obStep > n ? 'bg-emerald-500/40' : 'bg-zinc-800'}`} />}
                  </li>
                ))}
              </ol>

              {/* STEP 1 — identity details */}
              {obStep === 1 && (
                <Panel className="p-6 space-y-4 animate-fadeIn">
                  <div className="flex items-center gap-2"><UserPlus className="w-4 h-4 text-amber-400" aria-hidden="true" /><h3 className="ui-mono text-sm font-bold uppercase text-zinc-200">Identity details</h3></div>
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-4 text-xs">
                    <label className="block"><span className="ui-mono text-[10px] text-zinc-500 uppercase">First name</span>
                      <input value={obFirst} onChange={e => setObFirst(e.target.value)} className="w-full mt-1 bg-zinc-950 border border-zinc-800 rounded-lg px-3 py-2 text-zinc-200 focus:border-amber-400" placeholder="Jane" /></label>
                    <label className="block"><span className="ui-mono text-[10px] text-zinc-500 uppercase">Last name</span>
                      <input value={obLast} onChange={e => setObLast(e.target.value)} className="w-full mt-1 bg-zinc-950 border border-zinc-800 rounded-lg px-3 py-2 text-zinc-200 focus:border-amber-400" placeholder="Doe" /></label>
                    <label className="block"><span className="ui-mono text-[10px] text-zinc-500 uppercase">Department</span>
                      <select value={obDept} onChange={e => { setObDept(e.target.value); setObRoles([]); }} className="w-full mt-1 bg-zinc-950 border border-zinc-800 rounded-lg px-3 py-2 text-zinc-200 ui-mono">
                        {Object.keys(birthrightRules).map(d => <option key={d} value={d}>{d}</option>)}
                      </select></label>
                    <label className="block"><span className="ui-mono text-[10px] text-zinc-500 uppercase">Employment type</span>
                      <select value={obType} onChange={e => setObType(e.target.value)} className="w-full mt-1 bg-zinc-950 border border-zinc-800 rounded-lg px-3 py-2 text-zinc-200 ui-mono">
                        <option>Full-time</option><option>Part-time</option><option>Contractor</option>
                      </select></label>
                  </div>
                  <div className="p-3 bg-zinc-950 rounded-lg border border-zinc-800 ui-mono text-xs flex items-center justify-between">
                    <span className="text-zinc-500">Generated login</span>
                    <span className="text-amber-400">{obEmail || '—'}</span>
                  </div>
                  <div className="flex justify-end">
                    <button onClick={() => setObStep(2)} disabled={!obFirst.trim() || !obLast.trim()}
                      className="px-5 py-2 rounded-lg bg-amber-400 hover:bg-amber-300 disabled:opacity-40 text-zinc-950 font-bold text-xs ui-mono transition-colors flex items-center gap-1.5">Next <ArrowRight className="w-4 h-4" aria-hidden="true" /></button>
                  </div>
                </Panel>
              )}

              {/* STEP 2 — entitlements */}
              {obStep === 2 && (
                <Panel className="p-6 space-y-4 animate-fadeIn">
                  <div className="flex items-center gap-2"><BadgeCheck className="w-4 h-4 text-amber-400" aria-hidden="true" /><h3 className="ui-mono text-sm font-bold uppercase text-zinc-200">Birthright entitlements</h3></div>
                  <div className="p-4 bg-zinc-950 rounded-lg border border-amber-400/30">
                    <div className="flex items-center justify-between">
                      <div>
                        <span className="ui-mono text-xs text-amber-400 font-bold">{obBirthright}</span>
                        <p className="text-xs text-zinc-400 mt-0.5">{birthrightRules[obDept]?.desc}</p>
                      </div>
                      <span className="ui-mono text-[10px] bg-zinc-800 text-zinc-300 px-2 py-1 rounded">{birthrightRules[obDept]?.group}</span>
                    </div>
                    <div className="flex flex-wrap gap-1 mt-3">
                      {(rolesCatalog.find(r => r.id === obBirthright)?.scopes || []).map(s => (
                        <span key={s} className="ui-mono text-[9px] bg-amber-400/10 text-amber-300 border border-amber-400/25 rounded px-1.5 py-0.5">{s}</span>
                      ))}
                      {!(rolesCatalog.find(r => r.id === obBirthright)?.scopes || []).length && <span className="ui-mono text-[10px] text-zinc-500">no scopes (sandboxed)</span>}
                    </div>
                  </div>

                  <div>
                    <span className="ui-mono text-[10px] text-zinc-500 uppercase">Additional roles (optional)</span>
                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-2 mt-2">
                      {rolesCatalog.filter(r => r.id !== obBirthright && r.id !== 'ROLE_GUEST').map(r => {
                        const checked = obRoles.includes(r.id);
                        return (
                          <label key={r.id} className={`flex items-center gap-2 p-2.5 rounded-lg border cursor-pointer transition-colors ${checked ? 'bg-amber-400/5 border-amber-400/30' : 'bg-zinc-950 border-zinc-800 hover:border-zinc-700'}`}>
                            <input type="checkbox" checked={checked} onChange={() => setObRoles(prev => checked ? prev.filter(x => x !== r.id) : [...prev, r.id])} className="accent-amber-400" />
                            <span className="ui-mono text-[11px] text-zinc-300">{r.id}</span>
                          </label>
                        );
                      })}
                    </div>
                  </div>

                  {obConflicts.length > 0 && (
                    <div role="alert" className="p-3 bg-rose-500/10 border border-rose-500/30 rounded-lg flex items-start gap-2">
                      <AlertTriangle className="w-4 h-4 text-rose-400 shrink-0 mt-0.5" aria-hidden="true" />
                      <div className="text-xs text-rose-300">
                        <strong>SoD conflict:</strong> {obConflicts[0].title}. {obConflicts[0].desc} Remove one role to continue.
                      </div>
                    </div>
                  )}

                  <div className="flex justify-between">
                    <button onClick={() => setObStep(1)} className="px-4 py-2 rounded-lg bg-zinc-800 hover:bg-zinc-700 text-zinc-300 text-xs ui-mono transition-colors">Back</button>
                    <button onClick={() => setObStep(3)} disabled={obConflicts.length > 0}
                      className="px-5 py-2 rounded-lg bg-amber-400 hover:bg-amber-300 disabled:opacity-40 text-zinc-950 font-bold text-xs ui-mono transition-colors flex items-center gap-1.5">Review <ArrowRight className="w-4 h-4" aria-hidden="true" /></button>
                  </div>
                </Panel>
              )}

              {/* STEP 3 — provision */}
              {obStep === 3 && (
                <Panel className="p-6 space-y-4 animate-fadeIn">
                  <div className="flex items-center gap-2"><Building2 className="w-4 h-4 text-amber-400" aria-hidden="true" /><h3 className="ui-mono text-sm font-bold uppercase text-zinc-200">Review & provision</h3></div>
                  <div className="grid grid-cols-2 gap-3 ui-mono text-xs">
                    <div className="p-3 bg-zinc-950 rounded-lg border border-zinc-800"><span className="text-zinc-500 block text-[10px]">Identity</span><span className="text-zinc-200">{obFirst} {obLast}</span></div>
                    <div className="p-3 bg-zinc-950 rounded-lg border border-zinc-800"><span className="text-zinc-500 block text-[10px]">Login</span><span className="text-amber-400">{obEmail}</span></div>
                    <div className="p-3 bg-zinc-950 rounded-lg border border-zinc-800"><span className="text-zinc-500 block text-[10px]">Department</span><span className="text-zinc-200">{obDept} · {obType}</span></div>
                    <div className="p-3 bg-zinc-950 rounded-lg border border-zinc-800"><span className="text-zinc-500 block text-[10px]">Roles</span><span className="text-zinc-200">{obEffectiveRoles.join(', ')}</span></div>
                  </div>
                  <div className="p-3 bg-zinc-950 rounded-lg border border-zinc-800 ui-mono text-xs flex items-center justify-between">
                    <span className="text-zinc-500">Provision targets</span>
                    <span className="text-emerald-400">{IAM_TOOLS_CATALOG.filter(t => connections[t.id]).length} connected platform(s)</span>
                  </div>

                  {obLogs.length > 0 && (
                    <div aria-live="polite" className="bg-zinc-950 border border-zinc-800 rounded-lg p-3 space-y-1 max-h-48 overflow-y-auto">
                      {obLogs.map((l, i) => (
                        <div key={i} className="flex items-center gap-2 ui-mono text-[11px]">
                          <CheckCircle2 className="w-3.5 h-3.5 text-emerald-400 shrink-0" aria-hidden="true" />
                          <span className="text-amber-400 shrink-0">{l.tool.split(' ')[0]}</span>
                          <span className="text-zinc-300">{l.text}</span>
                        </div>
                      ))}
                    </div>
                  )}

                  <div className="flex justify-between">
                    <button onClick={() => setObStep(2)} disabled={obProvisioning} className="px-4 py-2 rounded-lg bg-zinc-800 hover:bg-zinc-700 disabled:opacity-40 text-zinc-300 text-xs ui-mono transition-colors">Back</button>
                    <button onClick={provisionIdentity} disabled={obProvisioning}
                      className="px-5 py-2 rounded-lg bg-amber-400 hover:bg-amber-300 disabled:opacity-50 text-zinc-950 font-bold text-xs ui-mono transition-colors">
                      {obProvisioning ? 'Provisioning…' : `Provision across all connected systems`}
                    </button>
                  </div>
                </Panel>
              )}

              {/* STEP 4 — done */}
              {obStep === 4 && obDone && (
                <Panel className="p-8 space-y-5 text-center animate-fadeIn">
                  <div className="h-14 w-14 rounded-full bg-emerald-500/15 border border-emerald-500/30 flex items-center justify-center mx-auto">
                    <BadgeCheck className="w-7 h-7 text-emerald-400" aria-hidden="true" />
                  </div>
                  <div>
                    <h3 className="ui-display text-xl font-bold text-zinc-100">{obFirst} {obLast} is live</h3>
                    <p className="text-xs text-zinc-400 mt-1">{obEmail} · provisioned with {obEffectiveRoles.join(', ')} across {IAM_TOOLS_CATALOG.filter(t => connections[t.id]).length} platform(s).</p>
                  </div>
                  <div className="flex flex-wrap justify-center gap-3">
                    <button onClick={assumeOnboardedIdentity} className="px-5 py-2.5 rounded-lg bg-amber-400 hover:bg-amber-300 text-zinc-950 font-bold text-xs ui-mono transition-colors">Assume this identity</button>
                    <button onClick={resetOnboarding} className="px-5 py-2.5 rounded-lg bg-zinc-800 hover:bg-zinc-700 border border-zinc-700 text-zinc-200 text-xs ui-mono transition-colors">Onboard another</button>
                    <button onClick={() => setActiveTab('graph')} className="px-5 py-2.5 rounded-lg bg-zinc-800 hover:bg-zinc-700 border border-zinc-700 text-zinc-200 text-xs ui-mono transition-colors">View in access graph</button>
                  </div>
                </Panel>
              )}
            </div>
          )}

          {/* BULK IMPORT */}
          {activeTab === 'import' && (() => {
            const v = importRows ? importValidation() : null;
            const schema = IMPORT_SCHEMAS[importTarget];
            const TARGETS = [
              { id: 'users', label: 'Users / Lifecycle', icon: Users },
              { id: 'roles', label: 'Roles', icon: Shield },
              { id: 'entitlements', label: 'Entitlements', icon: BadgeCheck },
              { id: 'policies', label: 'Provisioning policies', icon: FileCheck2 },
              { id: 'birthright', label: 'Birthright rules', icon: Workflow }
            ];
            return (
              <div className="p-6 max-w-6xl mx-auto w-full space-y-6 animate-fadeIn">
                <div className="border-b border-zinc-800 pb-4">
                  <Eyebrow>Data onboarding</Eyebrow>
                  <h2 className="ui-display text-2xl font-bold text-zinc-100 mt-1">Bulk import</h2>
                  <p className="text-xs text-zinc-400">Load CSV, delimited (TSV / pipe / semicolon — auto-detected), or XLSX to drive lifecycle, roles, entitlements, provisioning policies, and birthright rules. Imports write straight into the live engine.</p>
                </div>

                {/* target picker */}
                <div className="grid grid-cols-2 md:grid-cols-5 gap-2">
                  {TARGETS.map(t => (
                    <button key={t.id} onClick={() => selectImportTarget(t.id)} aria-pressed={importTarget === t.id}
                      className={`p-3 rounded-xl border text-left transition-colors ${importTarget === t.id ? 'bg-amber-400/10 border-amber-400/40' : 'bg-zinc-950 border-zinc-800 hover:border-zinc-700'}`}>
                      <t.icon className={`w-4 h-4 mb-1.5 ${importTarget === t.id ? 'text-amber-400' : 'text-zinc-500'}`} aria-hidden="true" />
                      <span className={`block ui-mono text-[11px] font-bold ${importTarget === t.id ? 'text-amber-300' : 'text-zinc-300'}`}>{t.label}</span>
                    </button>
                  ))}
                </div>

                {/* dropzone + template */}
                <Panel className="p-6">
                  <div className="flex flex-col md:flex-row items-center gap-4 justify-between">
                    <label className="flex-1 w-full cursor-pointer">
                      <div className="border-2 border-dashed border-zinc-800 hover:border-amber-400/40 rounded-xl p-6 text-center transition-colors">
                        <Upload className="w-8 h-8 text-zinc-500 mx-auto mb-2" aria-hidden="true" />
                        <span className="text-sm font-bold text-zinc-200 block">Choose a file to import {schema.label.toLowerCase()}</span>
                        <span className="ui-mono text-[11px] text-zinc-500">.csv · .tsv · .txt · .dat · .xlsx · .xls</span>
                        <input type="file" accept=".csv,.tsv,.txt,.dat,.psv,.xlsx,.xls,.sav" className="sr-only"
                          onChange={e => { handleImportFile(e.target.files[0]); e.target.value = ''; }} />
                      </div>
                    </label>
                    <button onClick={() => downloadTemplate(importTarget)}
                      className="shrink-0 flex items-center gap-2 px-4 py-2.5 rounded-lg bg-zinc-800 hover:bg-zinc-700 border border-zinc-700 ui-mono text-xs text-zinc-200 transition-colors">
                      <ArrowDownToLine className="w-4 h-4" aria-hidden="true" /> Download template
                    </button>
                  </div>
                  {importError && (
                    <div role="alert" className="mt-4 p-3 bg-rose-500/10 border border-rose-500/30 rounded-lg text-xs text-rose-300 flex items-start gap-2">
                      <AlertTriangle className="w-4 h-4 shrink-0 mt-0.5" aria-hidden="true" /><span>{importError}</span>
                    </div>
                  )}
                </Panel>

                {/* mapping + preview */}
                {importRows && (
                  <Panel className="p-6 space-y-4 animate-fadeIn">
                    <div className="flex items-center justify-between">
                      <div className="flex items-center gap-2"><ArrowLeftRight className="w-4 h-4 text-amber-400" aria-hidden="true" /><h3 className="ui-mono text-sm font-bold uppercase text-zinc-200">Column mapping — {importFileName}</h3></div>
                      <span className="ui-mono text-[11px] text-zinc-500">{v.total} row(s)</span>
                    </div>
                    <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3">
                      {schema.fields.map(f => (
                        <div key={f.key}>
                          <label className="block ui-mono text-[10px] text-zinc-500 uppercase mb-1">{f.key}{f.req && <span className="text-rose-400"> *</span>}</label>
                          <select value={importMapping[f.key] || ''} onChange={e => setImportMapping(m => ({ ...m, [f.key]: e.target.value }))}
                            className={`w-full bg-zinc-950 border rounded-lg px-3 py-2 ui-mono text-xs text-zinc-300 ${f.req && !importMapping[f.key] ? 'border-rose-500/40' : 'border-zinc-800'}`}>
                            <option value="">— unmapped —</option>
                            {importCols.map(c => <option key={c} value={c}>{c}</option>)}
                          </select>
                        </div>
                      ))}
                    </div>

                    {/* preview */}
                    <div className="overflow-x-auto rounded-lg border border-zinc-800">
                      <table className="w-full text-left ui-mono text-[11px]">
                        <thead><tr className="bg-zinc-900 text-zinc-500 text-[10px] uppercase">
                          {schema.fields.map(f => <th key={f.key} scope="col" className="py-2 px-3">{f.key}</th>)}
                        </tr></thead>
                        <tbody className="divide-y divide-zinc-800/60">
                          {mappedRows().slice(0, 6).map((r, i) => (
                            <tr key={i} className="hover:bg-zinc-900/40">
                              {schema.fields.map(f => <td key={f.key} className={`py-2 px-3 ${f.req && !r[f.key] ? 'text-rose-400' : 'text-zinc-300'}`}>{r[f.key] || '—'}</td>)}
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>

                    <div className="flex flex-col sm:flex-row items-start sm:items-center justify-between gap-3">
                      <div className="ui-mono text-[11px] space-y-1">
                        <div className="flex items-center gap-2"><CheckCircle2 className="w-3.5 h-3.5 text-emerald-400" aria-hidden="true" /><span className="text-zinc-300">{v.valid} valid · {v.total - v.valid} skipped</span></div>
                        {v.unmapped.length > 0 && <div className="text-rose-400">Unmapped required: {v.unmapped.join(', ')}</div>}
                        {v.errs.map((e, i) => <div key={i} className="text-amber-400/80">{e}</div>)}
                      </div>
                      <div className="flex gap-2">
                        <button onClick={() => { setImportRows(null); setImportCols([]); setImportFileName(''); }} className="px-4 py-2 rounded-lg bg-zinc-800 hover:bg-zinc-700 text-zinc-300 text-xs ui-mono transition-colors">Cancel</button>
                        <button onClick={applyImport} disabled={v.unmapped.length > 0 || !v.valid}
                          className="px-5 py-2 rounded-lg bg-amber-400 hover:bg-amber-300 disabled:opacity-40 text-zinc-950 font-bold text-xs ui-mono transition-colors flex items-center gap-1.5">
                          <CheckCircle2 className="w-4 h-4" aria-hidden="true" /> Apply {v.valid} row(s)
                        </button>
                      </div>
                    </div>
                  </Panel>
                )}

                {/* live inventory */}
                <div className="grid grid-cols-2 md:grid-cols-4 gap-4">
                  {[
                    { label: 'Imported users', value: importedUsers.length, tab: null },
                    { label: 'Catalog roles', value: rolesCatalog.length, sub: `${importedRoles.length} imported` },
                    { label: 'Birthright depts', value: Object.keys(birthrightRules).length },
                    { label: 'Policy statements', value: (() => { try { return JSON.parse(policyDoc).Statement.length; } catch { return '—'; } })(), tab: 'security' }
                  ].map((k, i) => (
                    <Panel key={i} className="p-4">
                      <div className="flex items-center justify-between mb-1"><Eyebrow>{k.label}</Eyebrow><Database className="w-4 h-4 text-amber-400" aria-hidden="true" /></div>
                      <div className="ui-display text-2xl font-bold text-zinc-100">{k.value}</div>
                      {k.sub && <div className="ui-mono text-[10px] text-zinc-500">{k.sub}</div>}
                    </Panel>
                  ))}
                </div>

                {/* imported user roster + lifecycle actions */}
                {importedUsers.length > 0 && (
                  <Panel className="p-6 space-y-4">
                    <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                      <div className="flex items-center gap-2"><Users className="w-4 h-4 text-amber-400" aria-hidden="true" /><h3 className="ui-mono text-sm font-bold uppercase text-zinc-200">Imported roster — lifecycle</h3></div>
                      <div className="flex gap-2">
                        <button onClick={runImportedJoiners} className="px-3 py-1.5 rounded-lg bg-amber-400 hover:bg-amber-300 text-zinc-950 ui-mono text-xs font-bold transition-colors">Provision joiners</button>
                        <button onClick={processImportedLeavers} className="px-3 py-1.5 rounded-lg bg-rose-500/10 hover:bg-rose-500/20 border border-rose-500/30 text-rose-300 ui-mono text-xs transition-colors">Process leavers</button>
                        <button onClick={() => setImportedUsers([])} className="px-3 py-1.5 rounded-lg bg-zinc-800 hover:bg-zinc-700 text-zinc-400 ui-mono text-xs transition-colors flex items-center gap-1"><Trash2 className="w-3.5 h-3.5" aria-hidden="true" /></button>
                      </div>
                    </div>
                    <div className="overflow-x-auto max-h-80">
                      <table className="w-full text-left ui-mono text-[11px]">
                        <thead><tr className="border-b border-zinc-800 text-zinc-500 text-[10px] uppercase">
                          <th scope="col" className="py-2">Identity</th><th scope="col" className="py-2">Login</th><th scope="col" className="py-2">Dept</th><th scope="col" className="py-2">Role</th><th scope="col" className="py-2">Status</th>
                        </tr></thead>
                        <tbody className="divide-y divide-zinc-800/60">
                          {importedUsers.slice(0, 50).map(u => (
                            <tr key={u.id} className="hover:bg-zinc-900/40">
                              <td className="py-2 text-zinc-200">{u.name}</td>
                              <td className="py-2 text-amber-400">{u.email}</td>
                              <td className="py-2 text-zinc-400">{u.department}</td>
                              <td className="py-2 text-zinc-400">{u.role}</td>
                              <td className="py-2"><StatusPill status={u.status === 'Deprovisioned' ? 'Revoked' : u.status} /></td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </Panel>
                )}
              </div>
            );
          })()}

          {/* ACCESS CONTROL — per-tool live dashboards */}
          {activeTab === 'accesscontrol' && (
            <div className="p-6 max-w-7xl mx-auto w-full space-y-5 animate-fadeIn">
              <div className="border-b border-zinc-800 pb-4 flex flex-col md:flex-row md:items-end justify-between gap-3">
                <div>
                  <Eyebrow>User access control · live telemetry</Eyebrow>
                  <h2 className="ui-display text-2xl font-bold text-zinc-100 mt-1">Access Control</h2>
                  <p className="text-xs text-zinc-400">Expand any platform for its real-time admin dashboard — metrics, throughput, and a streaming event feed updating live.</p>
                </div>
                <div className="ui-mono text-xs text-zinc-400 flex items-center gap-2">
                  <span className="h-2 w-2 rounded-full bg-emerald-400 animate-pulse" /> {connectedCount}/{IAM_TOOLS_CATALOG.length} connected
                </div>
              </div>

              <div className="space-y-3">
                {IAM_TOOLS_CATALOG.map(tool => {
                  const spec = AC_DASHBOARDS[tool.id];
                  if (!spec) return null;
                  const open = !!acExpanded[tool.id];
                  const connected = !!connections[tool.id];
                  const d = acData[tool.id];
                  return (
                    <div key={tool.id} className="bg-zinc-900/60 border border-zinc-800 rounded-2xl overflow-hidden">
                      <button onClick={() => toggleAcExpand(tool.id)} aria-expanded={open}
                        className="w-full flex items-center gap-3 p-4 text-left hover:bg-zinc-900/40 transition-colors">
                        <span className={`h-9 w-9 rounded-xl bg-gradient-to-br ${tool.logoColor} flex items-center justify-center text-zinc-950 font-bold ui-mono text-xs shrink-0`}>{tool.name.substring(0, 2).toUpperCase()}</span>
                        <div className="min-w-0 flex-1">
                          <div className="flex items-center gap-2">
                            <span className="text-sm font-bold text-zinc-200">{tool.name}</span>
                            {open && <span className="flex items-center gap-1 ui-mono text-[9px] text-emerald-400"><span className="h-1.5 w-1.5 rounded-full bg-emerald-400 animate-pulse" />LIVE</span>}
                          </div>
                          <span className="ui-mono text-[10px] text-zinc-500">{tool.category}</span>
                        </div>
                        <StatusPill status={connected ? 'Connected' : 'Disconnected'} />
                        <ChevronDown className={`w-4 h-4 text-zinc-500 transition-transform ${open ? 'rotate-180' : ''}`} aria-hidden="true" />
                      </button>

                      {open && (
                        <div className="border-t border-zinc-800 p-4 animate-fadeIn">
                          {d ? (
                            <div className="space-y-4">
                              {/* KPI tiles */}
                              <div className="grid grid-cols-2 md:grid-cols-4 gap-3">
                                {spec.kpis.map(k => {
                                  const val = d.kpis[k.key];
                                  const up = val >= k.base;
                                  return (
                                    <div key={k.key} className="p-3 bg-zinc-950 rounded-lg border border-zinc-800">
                                      <div className="ui-mono text-[10px] text-zinc-500 truncate">{k.label}</div>
                                      <div className="flex items-baseline gap-1">
                                        <span className="ui-display text-xl font-bold text-zinc-100">{k.int ? Math.round(val).toLocaleString() : val}</span>
                                        {k.unit && <span className="ui-mono text-xs text-zinc-500">{k.unit}</span>}
                                        <span className={`ui-mono text-[9px] ml-auto ${up ? 'text-emerald-400' : 'text-rose-400'}`}>{up ? '▲' : '▼'}</span>
                                      </div>
                                    </div>
                                  );
                                })}
                              </div>

                              {/* sparkline + event stream */}
                              <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
                                <div className="bg-zinc-950 rounded-lg border border-zinc-800 p-3">
                                  <div className="flex items-center justify-between mb-1">
                                    <span className="ui-mono text-[10px] text-zinc-500">{spec.primary.label}</span>
                                    <span className="ui-display text-sm font-bold" style={{ color: spec.accent }}>{d.series[d.series.length - 1]?.v}</span>
                                  </div>
                                  <ResponsiveContainer width="100%" height={90}>
                                    <AreaChart data={d.series} margin={{ top: 4, right: 0, left: 0, bottom: 0 }}>
                                      <defs>
                                        <linearGradient id={`acg-${tool.id}`} x1="0" y1="0" x2="0" y2="1">
                                          <stop offset="0%" stopColor={spec.accent} stopOpacity={0.5} />
                                          <stop offset="100%" stopColor={spec.accent} stopOpacity={0} />
                                        </linearGradient>
                                      </defs>
                                      <Area type="monotone" dataKey="v" stroke={spec.accent} strokeWidth={2} fill={`url(#acg-${tool.id})`} isAnimationActive={false} />
                                    </AreaChart>
                                  </ResponsiveContainer>
                                </div>

                                <div className="bg-zinc-950 rounded-lg border border-zinc-800 p-3">
                                  <div className="flex items-center justify-between mb-2">
                                    <span className="ui-mono text-[10px] text-zinc-500">Live event stream</span>
                                    <span className="ui-mono text-[9px] text-emerald-400 flex items-center gap-1"><span className="h-1.5 w-1.5 rounded-full bg-emerald-400 animate-pulse" />streaming</span>
                                  </div>
                                  <div className="space-y-1 max-h-32 overflow-y-auto">
                                    {d.feed.map(f => (
                                      <div key={f.id} className="flex items-start gap-2 ui-mono text-[10px]">
                                        <span className="text-zinc-600 shrink-0">{f.ts}</span>
                                        <span className={`shrink-0 h-1.5 w-1.5 rounded-full mt-1 ${f.sev === 'crit' ? 'bg-rose-500' : f.sev === 'warn' ? 'bg-amber-400' : 'bg-sky-400'}`} />
                                        <span className="text-zinc-300">{f.text}</span>
                                      </div>
                                    ))}
                                  </div>
                                </div>
                              </div>

                              <div className="flex items-center justify-between ui-mono text-[10px] text-zinc-500 pt-1">
                                <span>endpoint: {tool.actions[0]?.endpoint}</span>
                                <div className="flex items-center gap-3">
                                  <button onClick={() => toggleConnection(tool.id)} className="hover:text-zinc-300">{connected ? 'disconnect' : 'connect'}</button>
                                  <button onClick={() => { setActiveTab('operations'); }} className="text-amber-400/80 hover:text-amber-300 flex items-center gap-0.5">run action <ChevronRight className="w-3 h-3" aria-hidden="true" /></button>
                                </div>
                              </div>
                            </div>
                          ) : (
                            <div className="text-center py-8 ui-mono text-xs text-zinc-600">initializing telemetry…</div>
                          )}
                        </div>
                      )}
                    </div>
                  );
                })}
              </div>
            </div>
          )}

          {/* AUDIT LOGS — compliance trail */}
          {activeTab === 'audit' && (
            <div className="p-6 max-w-7xl mx-auto w-full space-y-5 animate-fadeIn">
              <div className="border-b border-zinc-800 pb-4 flex flex-col md:flex-row md:items-end justify-between gap-3">
                <div>
                  <Eyebrow>Compliance · immutable audit trail</Eyebrow>
                  <h2 className="ui-display text-2xl font-bold text-zinc-100 mt-1 flex items-center gap-2">
                    <FileClock className="w-6 h-6 text-amber-400" aria-hidden="true" /> Audit logs
                    <span className="flex items-center gap-1 ui-mono text-[10px] text-emerald-400 font-normal"><span className="h-1.5 w-1.5 rounded-full bg-emerald-400 animate-pulse" />LIVE</span>
                  </h2>
                  <p className="text-xs text-zinc-400">Every action across every module — onboarding, policy changes, migrations, threat responses, PAM checkouts — is written here in real time.</p>
                </div>
                <div className="flex gap-2">
                  <button onClick={() => downloadAudit('csv')} className="flex items-center gap-1.5 px-3 py-2 rounded-lg bg-zinc-800 hover:bg-zinc-700 border border-zinc-700 ui-mono text-xs text-zinc-200 transition-colors"><Download className="w-3.5 h-3.5" aria-hidden="true" /> CSV</button>
                  <button onClick={() => downloadAudit('json')} className="flex items-center gap-1.5 px-3 py-2 rounded-lg bg-zinc-800 hover:bg-zinc-700 border border-zinc-700 ui-mono text-xs text-zinc-200 transition-colors"><Download className="w-3.5 h-3.5" aria-hidden="true" /> JSON</button>
                </div>
              </div>

              {/* summary tiles */}
              <div className="grid grid-cols-2 md:grid-cols-4 gap-3">
                <div className="p-4 bg-zinc-900/60 border border-zinc-800 rounded-xl"><div className="ui-display text-2xl font-bold text-zinc-100">{auditLogs.length}</div><div className="ui-mono text-[10px] text-zinc-500">total events</div></div>
                <div className="p-4 bg-zinc-900/60 border border-emerald-500/25 rounded-xl"><div className="ui-display text-2xl font-bold text-emerald-400">{auditOk}</div><div className="ui-mono text-[10px] text-zinc-500">successful</div></div>
                <div className="p-4 bg-zinc-900/60 border border-rose-500/25 rounded-xl"><div className="ui-display text-2xl font-bold text-rose-400">{auditBad}</div><div className="ui-mono text-[10px] text-zinc-500">denied / revoked</div></div>
                <div className="p-4 bg-zinc-900/60 border border-zinc-800 rounded-xl"><div className="ui-display text-2xl font-bold text-amber-400">{auditSystems.length}</div><div className="ui-mono text-[10px] text-zinc-500">systems reporting</div></div>
              </div>

              {/* filters */}
              <Panel className="p-4">
                <div className="flex flex-col md:flex-row gap-2 md:items-center">
                  <div className="relative flex-1">
                    <Search className="w-3.5 h-3.5 text-zinc-500 absolute left-2.5 top-1/2 -translate-y-1/2" aria-hidden="true" />
                    <input value={auditFilter} onChange={e => setAuditFilter(e.target.value)} placeholder="Search events, systems, context…"
                      className="w-full bg-zinc-950 border border-zinc-800 rounded-lg pl-8 pr-3 py-2 ui-mono text-xs text-zinc-200 outline-none focus:border-amber-400" />
                  </div>
                  <select value={auditSystemFilter} onChange={e => setAuditSystemFilter(e.target.value)}
                    className="bg-zinc-950 border border-zinc-800 rounded-lg px-3 py-2 ui-mono text-xs text-zinc-200 outline-none focus:border-amber-400">
                    <option value="All">All systems</option>
                    {auditSystems.map(s => <option key={s} value={s}>{s}</option>)}
                  </select>
                  <select value={auditStatusFilter} onChange={e => setAuditStatusFilter(e.target.value)}
                    className="bg-zinc-950 border border-zinc-800 rounded-lg px-3 py-2 ui-mono text-xs text-zinc-200 outline-none focus:border-amber-400">
                    <option value="All">All statuses</option>
                    {auditStatuses.map(s => <option key={s} value={s}>{s}</option>)}
                  </select>
                  {(auditFilter || auditStatusFilter !== 'All' || auditSystemFilter !== 'All') && (
                    <button onClick={() => { setAuditFilter(''); setAuditStatusFilter('All'); setAuditSystemFilter('All'); }}
                      className="ui-mono text-xs px-3 py-2 rounded-lg bg-zinc-800 hover:bg-zinc-700 border border-zinc-700 text-zinc-300 transition-colors">clear</button>
                  )}
                </div>
              </Panel>

              {/* log table */}
              <Panel className="p-0 overflow-hidden">
                <div className="flex items-center justify-between px-4 py-2.5 border-b border-zinc-800">
                  <span className="ui-mono text-[10px] text-zinc-500 uppercase">{auditView.length} of {auditLogs.length} events</span>
                  <span className="ui-mono text-[10px] text-zinc-600">newest first</span>
                </div>
                <div className="overflow-x-auto max-h-[60vh] overflow-y-auto">
                  <table className="w-full text-left text-xs ui-mono">
                    <thead className="sticky top-0 bg-zinc-900">
                      <tr className="border-b border-zinc-800 text-zinc-500 text-[10px] uppercase">
                        <th className="py-2.5 px-4">Timestamp</th><th className="py-2.5 px-4">System</th><th className="py-2.5 px-4">Event</th><th className="py-2.5 px-4">Status</th><th className="py-2.5 px-4">Context</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-zinc-800/60">
                      {auditView.map((log, i) => (
                        <tr key={i} className="hover:bg-zinc-900/40">
                          <td className="py-2.5 px-4 text-zinc-500 whitespace-nowrap">{log.timestamp}</td>
                          <td className="py-2.5 px-4 text-amber-400 font-bold whitespace-nowrap">{log.system}</td>
                          <td className="py-2.5 px-4 text-zinc-300">{log.event}</td>
                          <td className="py-2.5 px-4"><StatusPill status={log.status} /></td>
                          <td className="py-2.5 px-4 text-zinc-400 max-w-md truncate">{log.detail}</td>
                        </tr>
                      ))}
                      {auditView.length === 0 && (
                        <tr><td colSpan={5} className="py-10 text-center text-zinc-600 italic">No events match the current filters.</td></tr>
                      )}
                    </tbody>
                  </table>
                </div>
              </Panel>
            </div>
          )}

          {/* MIGRATE — cross-platform identity migration */}
          {activeTab === 'migrate' && (() => {
            const srcTool = IAM_TOOLS_CATALOG.find(t => t.id === migSource);
            const tgtTool = IAM_TOOLS_CATALOG.find(t => t.id === migTarget);
            const srcSchema = MIGRATION_SCHEMAS[migSource];
            const tgtSchema = MIGRATION_SCHEMAS[migTarget];
            const ready = migRows.filter(r => r.status === 'Ready').length;
            const warns = migRows.filter(r => r.status === 'Warning').length;
            const blocked = migRows.filter(r => r.status === 'Blocked').length;
            const sameTool = migSource === migTarget;
            const pillTone = (s) => s === 'Ready' || s === 'Migrated' ? 'emerald' : s === 'Warning' ? 'amber' : s === 'Skipped' ? 'zinc' : s === 'Blocked' ? 'rose' : 'sky';
            const incAttrs = migAttrs.filter(a => a.include).map(a => ({ ...a, col: ((a.target || 'attr').replace(/[^a-z0-9]+/gi, '_').replace(/^_+|_+$/g, '').toLowerCase()) || 'attr' }));
            const genRows = (migRows.length ? migRows : MIGRATION_COHORT.map(u => ({ ...u, targetId: migMapId(u.login, migTarget), status: 'Ready' }))).filter(r => r.status !== 'Blocked');
            const scriptText = migExportTab === 'sql'
              ? genSql(srcTool?.name, tgtTool?.name, genRows, incAttrs)
              : genPowershell(migTarget, srcTool?.name, tgtTool?.name, genRows, incAttrs);
            return (
            <div className="p-6 max-w-7xl mx-auto w-full space-y-5 animate-fadeIn">
              <div className="border-b border-zinc-800 pb-4">
                <Eyebrow>Identity migration · zero-downtime cutover</Eyebrow>
                <h2 className="ui-display text-2xl font-bold text-zinc-100 mt-1 flex items-center gap-2"><ArrowLeftRight className="w-6 h-6 text-amber-400" aria-hidden="true" /> Migrate</h2>
                <p className="text-xs text-zinc-400">Move identities, groups, and entitlements between platforms in three steps — auto-map the schema, pre-flight for conflicts, then cut over.</p>
              </div>

              {/* source → target */}
              <Panel className="p-5">
                <div className="grid grid-cols-1 md:grid-cols-[1fr_auto_1fr] gap-4 items-center">
                  <div>
                    <label className="block ui-mono text-[10px] text-zinc-500 uppercase mb-1.5">Source platform</label>
                    <select value={migSource} onChange={e => { setMigSource(e.target.value); resetMigration(); }}
                      className="w-full bg-zinc-950 border border-zinc-800 rounded-lg px-3 py-2 text-sm text-zinc-200 ui-mono outline-none focus:border-amber-400">
                      {IAM_TOOLS_CATALOG.map(t => <option key={t.id} value={t.id}>{t.name}</option>)}
                    </select>
                  </div>
                  <div className="flex items-center justify-center pt-5"><ArrowRight className="w-6 h-6 text-amber-400" aria-hidden="true" /></div>
                  <div>
                    <label className="block ui-mono text-[10px] text-zinc-500 uppercase mb-1.5">Target platform</label>
                    <select value={migTarget} onChange={e => { setMigTarget(e.target.value); resetMigration(); }}
                      className="w-full bg-zinc-950 border border-zinc-800 rounded-lg px-3 py-2 text-sm text-zinc-200 ui-mono outline-none focus:border-amber-400">
                      {IAM_TOOLS_CATALOG.map(t => <option key={t.id} value={t.id}>{t.name}</option>)}
                    </select>
                  </div>
                </div>
                {sameTool && <p className="ui-mono text-[10px] text-rose-400 mt-2">Source and target are the same — pick a different target platform.</p>}

                {/* auto-mapped schema */}
                <div className="mt-4 grid grid-cols-1 sm:grid-cols-3 gap-2">
                  {[['identity', srcSchema.idField, tgtSchema.idField], ['groups', srcSchema.groupField, tgtSchema.groupField], ['MFA', srcSchema.mfaField, tgtSchema.mfaField]].map(([label, s, t]) => (
                    <div key={label} className="p-3 bg-zinc-950 rounded-lg border border-zinc-800">
                      <div className="ui-mono text-[9px] text-zinc-600 uppercase mb-1">{label}</div>
                      <div className="ui-mono text-[11px] text-zinc-400 truncate">{s}</div>
                      <div className="flex items-center gap-1 ui-mono text-[11px] text-amber-300 truncate"><ArrowDownToLine className="w-3 h-3 shrink-0" aria-hidden="true" />{t}</div>
                    </div>
                  ))}
                </div>

                <div className="flex flex-wrap items-center gap-2 mt-4">
                  {migPhase === 'config' && (
                    <button onClick={runPreflight} disabled={sameTool} className="px-4 py-2 rounded-lg bg-amber-400 hover:bg-amber-300 disabled:opacity-40 text-zinc-950 font-bold text-xs ui-mono transition-colors flex items-center gap-1.5"><ShieldCheck className="w-3.5 h-3.5" aria-hidden="true" /> Run pre-flight check</button>
                  )}
                  {migPhase === 'validated' && (
                    <>
                      <button onClick={runCutover} disabled={sameTool} className="px-4 py-2 rounded-lg bg-amber-400 hover:bg-amber-300 disabled:opacity-40 text-zinc-950 font-bold text-xs ui-mono transition-colors flex items-center gap-1.5"><ArrowLeftRight className="w-3.5 h-3.5" aria-hidden="true" /> Start cutover ({ready + warns} identities)</button>
                      <button onClick={resetMigration} className="px-3 py-2 rounded-lg bg-zinc-800 hover:bg-zinc-700 text-zinc-300 text-xs ui-mono transition-colors">Reset</button>
                    </>
                  )}
                  {migPhase === 'running' && (
                    <div className="flex-1 min-w-[200px]">
                      <div className="flex justify-between ui-mono text-[10px] text-zinc-400 mb-1"><span>migrating to {tgtTool?.name}…</span><span>{migProgress}%</span></div>
                      <div className="h-2 bg-zinc-800 rounded-full overflow-hidden"><div className="h-full bg-amber-400 transition-all" style={{ width: `${migProgress}%` }} /></div>
                    </div>
                  )}
                  {migPhase === 'done' && (
                    <button onClick={resetMigration} className="px-4 py-2 rounded-lg bg-zinc-800 hover:bg-zinc-700 text-zinc-200 font-bold text-xs ui-mono transition-colors">Run another migration</button>
                  )}
                </div>
              </Panel>

              {/* customize attributes */}
              <Panel className="p-5">
                <div className="flex items-center justify-between mb-3">
                  <div className="flex items-center gap-2"><Settings2 className="w-4 h-4 text-amber-400" aria-hidden="true" /><Eyebrow>Customize attribute mapping</Eyebrow></div>
                  <button onClick={addMigAttr} className="ui-mono text-[10px] px-2.5 py-1 rounded bg-zinc-800 hover:bg-zinc-700 border border-zinc-700 text-zinc-300 transition-colors">+ add attribute</button>
                </div>
                <div className="space-y-1.5">
                  <div className="grid grid-cols-[24px_1fr_16px_1fr_24px] gap-2 items-center ui-mono text-[9px] text-zinc-600 uppercase px-1">
                    <span>on</span><span>source attribute</span><span></span><span>target attribute</span><span></span>
                  </div>
                  {migAttrs.map(a => (
                    <div key={a.id} className="grid grid-cols-[24px_1fr_16px_1fr_24px] gap-2 items-center">
                      <input type="checkbox" checked={a.include} onChange={() => toggleMigAttr(a.id)} className="accent-amber-400" aria-label="include attribute" />
                      <input value={a.source} onChange={e => updateMigAttr(a.id, 'source', e.target.value)} className="bg-zinc-950 border border-zinc-800 rounded px-2 py-1 text-[11px] ui-mono text-zinc-300 outline-none focus:border-amber-400" />
                      <ArrowRight className="w-3 h-3 text-zinc-600" aria-hidden="true" />
                      <input value={a.target} onChange={e => updateMigAttr(a.id, 'target', e.target.value)} className="bg-zinc-950 border border-zinc-800 rounded px-2 py-1 text-[11px] ui-mono text-amber-300 outline-none focus:border-amber-400" />
                      <button onClick={() => removeMigAttr(a.id)} className="text-zinc-600 hover:text-rose-400 transition-colors" aria-label="remove attribute"><XCircle className="w-4 h-4" aria-hidden="true" /></button>
                    </div>
                  ))}
                </div>
                <p className="ui-mono text-[10px] text-zinc-500 mt-2">Unchecked attributes are excluded from the generated SQL and PowerShell below. Switching platforms resets the map.</p>
              </Panel>

              {/* generated scripts: SQL + PowerShell */}
              <Panel className="p-5">
                <div className="flex items-center justify-between mb-3">
                  <div className="flex items-center gap-2"><ScrollText className="w-4 h-4 text-amber-400" aria-hidden="true" /><Eyebrow>Generated migration scripts</Eyebrow></div>
                  <div className="flex gap-1.5">
                    <button onClick={() => setMigExportTab('sql')} className={`ui-mono text-[10px] px-2.5 py-1 rounded border transition-colors flex items-center gap-1 ${migExportTab === 'sql' ? 'bg-amber-400/10 border-amber-400/40 text-amber-300' : 'bg-zinc-900 border-zinc-800 text-zinc-400 hover:text-zinc-200'}`}><Database className="w-3 h-3" aria-hidden="true" />SQL</button>
                    <button onClick={() => setMigExportTab('powershell')} className={`ui-mono text-[10px] px-2.5 py-1 rounded border transition-colors flex items-center gap-1 ${migExportTab === 'powershell' ? 'bg-amber-400/10 border-amber-400/40 text-amber-300' : 'bg-zinc-900 border-zinc-800 text-zinc-400 hover:text-zinc-200'}`}><TerminalSquare className="w-3 h-3" aria-hidden="true" />PowerShell</button>
                  </div>
                </div>
                <pre className="bg-zinc-950 border border-zinc-800 rounded-lg p-3 text-[11px] ui-mono text-zinc-300 overflow-auto max-h-72 whitespace-pre">{scriptText}</pre>
                <div className="flex gap-2 mt-2">
                  <button onClick={() => { if (navigator.clipboard) navigator.clipboard.writeText(scriptText); setAlertMessage({ type: 'success', title: 'Copied', text: `${migExportTab === 'sql' ? 'SQL' : 'PowerShell'} script copied to clipboard.` }); }} className="ui-mono text-[10px] px-3 py-1.5 rounded bg-zinc-800 hover:bg-zinc-700 border border-zinc-700 text-zinc-300 transition-colors flex items-center gap-1.5"><Copy className="w-3 h-3" aria-hidden="true" /> copy</button>
                  <button onClick={() => downloadText(migExportTab === 'sql' ? 'migration.sql' : 'migration.ps1', scriptText)} className="ui-mono text-[10px] px-3 py-1.5 rounded bg-zinc-800 hover:bg-zinc-700 border border-zinc-700 text-zinc-300 transition-colors flex items-center gap-1.5"><Download className="w-3 h-3" aria-hidden="true" /> download {migExportTab === 'sql' ? '.sql' : '.ps1'}</button>
                </div>
              </Panel>

              {/* pre-flight summary */}
              {migPhase === 'validated' && (
                <div className="grid grid-cols-3 gap-3">
                  <div className="p-3 bg-zinc-900/60 border border-emerald-500/25 rounded-xl text-center"><div className="ui-display text-2xl font-bold text-emerald-400">{ready}</div><div className="ui-mono text-[10px] text-zinc-500">ready</div></div>
                  <div className="p-3 bg-zinc-900/60 border border-amber-500/25 rounded-xl text-center"><div className="ui-display text-2xl font-bold text-amber-400">{warns}</div><div className="ui-mono text-[10px] text-zinc-500">warnings</div></div>
                  <div className="p-3 bg-zinc-900/60 border border-rose-500/25 rounded-xl text-center"><div className="ui-display text-2xl font-bold text-rose-400">{blocked}</div><div className="ui-mono text-[10px] text-zinc-500">blocked</div></div>
                </div>
              )}

              {/* done summary */}
              {migPhase === 'done' && migSummary && (
                <Panel className="p-5 border border-emerald-500/30">
                  <div className="flex items-center gap-2 mb-3"><BadgeCheck className="w-5 h-5 text-emerald-400" aria-hidden="true" /><span className="ui-display font-bold text-zinc-100">Cutover complete — {srcTool?.name} → {tgtTool?.name}</span></div>
                  <div className="grid grid-cols-3 gap-3">
                    <div className="text-center"><div className="ui-display text-2xl font-bold text-emerald-400">{migSummary.ok}</div><div className="ui-mono text-[10px] text-zinc-500">migrated</div></div>
                    <div className="text-center"><div className="ui-display text-2xl font-bold text-zinc-400">{migSummary.skip}</div><div className="ui-mono text-[10px] text-zinc-500">skipped</div></div>
                    <div className="text-center"><div className="ui-display text-2xl font-bold text-rose-400">{migSummary.fail}</div><div className="ui-mono text-[10px] text-zinc-500">blocked</div></div>
                  </div>
                </Panel>
              )}

              {/* migration rows */}
              {migRows.length > 0 && (
                <Panel className="p-0 overflow-hidden">
                  <div className="overflow-x-auto">
                    <table className="w-full text-left">
                      <thead>
                        <tr className="ui-mono text-[10px] text-zinc-500 uppercase border-b border-zinc-800">
                          <th className="py-2.5 px-4">Identity</th>
                          <th className="py-2.5 px-4">Target identifier</th>
                          <th className="py-2.5 px-4">Roles</th>
                          <th className="py-2.5 px-4">Status</th>
                          <th className="py-2.5 px-4">Note</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-zinc-800/60">
                        {migRows.map(r => {
                          const shown = r.result || r.status;
                          const tone = pillTone(shown);
                          return (
                            <tr key={r.id} className="hover:bg-zinc-900/40">
                              <td className="py-2.5 px-4"><span className="block text-xs font-bold text-zinc-200">{r.name}</span><span className="ui-mono text-[10px] text-zinc-500">{r.login} · {r.dept}</span></td>
                              <td className="py-2.5 px-4 ui-mono text-[11px] text-amber-300">{r.targetId}</td>
                              <td className="py-2.5 px-4 ui-mono text-[10px] text-zinc-400">{r.roles.join(', ')}</td>
                              <td className="py-2.5 px-4"><span className={`ui-mono text-[10px] px-2 py-0.5 rounded border bg-${tone}-500/10 text-${tone}-400 border-${tone}-500/25`}>{shown}</span></td>
                              <td className="py-2.5 px-4 text-[11px] text-zinc-400 max-w-[280px]">{r.note}</td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                </Panel>
              )}
            </div>
            );
          })()}

          {/* SENTINEL — adaptive threat detection */}
          {activeTab === 'sentinel' && (
            <div className="p-6 max-w-7xl mx-auto w-full space-y-6 animate-fadeIn">
              <div className="border-b border-zinc-800 pb-4 flex flex-col md:flex-row md:items-end justify-between gap-3">
                <div>
                  <Eyebrow>Adaptive threat detection · UEBA</Eyebrow>
                  <h2 className="ui-display text-2xl font-bold text-zinc-100 mt-1 flex items-center gap-2"><Radar className="w-6 h-6 text-amber-400" aria-hidden="true" /> Sentinel</h2>
                  <p className="text-xs text-zinc-400">Continuously scores the live audit stream and session state for behavioral anomalies, then drives an adaptive response.</p>
                </div>
                <label className="flex items-center gap-2 ui-mono text-xs text-zinc-400 cursor-pointer">
                  <input type="checkbox" checked={sentinelArmed} onChange={e => setSentinelArmed(e.target.checked)} className="accent-amber-400" /> engine armed
                </label>
              </div>

              <div className="grid grid-cols-1 lg:grid-cols-3 gap-5">
                {/* threat gauge */}
                <Panel className="p-6 flex flex-col items-center justify-center text-center">
                  <Eyebrow>Threat level</Eyebrow>
                  <RiskGauge score={threatScore} tone={threatBand.tone} />
                  <span className={`ui-mono text-sm font-bold text-${threatBand.tone}-400`}>{threatBand.label}</span>
                  <span className="ui-mono text-[10px] text-zinc-500 mt-1">{allSignals.length} active signal(s)</span>
                </Panel>

                {/* adaptive response + blast radius */}
                <div className="lg:col-span-2 space-y-5">
                  <Panel className={`p-5 border ${threatBand.tone === 'rose' ? 'border-rose-500/40' : threatBand.tone === 'amber' ? 'border-amber-500/40' : 'border-zinc-800'}`}>
                    <div className="flex items-center justify-between mb-2">
                      <Eyebrow>Adaptive response</Eyebrow>
                      <span className={`ui-mono text-xs font-bold px-2 py-0.5 rounded border bg-${threatBand.tone}-500/10 text-${threatBand.tone}-400 border-${threatBand.tone}-500/25`}>{adaptiveResponse.action}</span>
                    </div>
                    <p className="text-xs text-zinc-400">{adaptiveResponse.desc}</p>
                    <div className="flex flex-wrap gap-2 mt-3">
                      {adaptiveResponse.action === 'STEP-UP MFA' && !stepUpSatisfied && (
                        <button onClick={satisfyStepUp} className="px-4 py-2 rounded-lg bg-amber-400 hover:bg-amber-300 text-zinc-950 font-bold text-xs ui-mono transition-colors flex items-center gap-1.5"><Fingerprint className="w-3.5 h-3.5" aria-hidden="true" /> Complete MFA challenge</button>
                      )}
                      {threatScore >= 75 && (
                        <button onClick={executeLockdown} className="px-4 py-2 rounded-lg bg-rose-500/15 hover:bg-rose-500/25 border border-rose-500/40 text-rose-300 font-bold text-xs ui-mono transition-colors flex items-center gap-1.5"><Siren className="w-3.5 h-3.5" aria-hidden="true" /> Execute lockdown</button>
                      )}
                      {stepUpSatisfied && <span className="ui-mono text-xs text-emerald-400 flex items-center gap-1.5"><ShieldCheck className="w-3.5 h-3.5" aria-hidden="true" /> MFA satisfied · risk reduced</span>}
                      {allSignals.length === 0 && <span className="ui-mono text-xs text-emerald-400 flex items-center gap-1.5"><CheckCircle2 className="w-3.5 h-3.5" aria-hidden="true" /> No anomalies — baseline normal</span>}
                    </div>
                  </Panel>

                  <Panel className="p-5">
                    <div className="flex items-center justify-between mb-3">
                      <Eyebrow>Blast radius · current identity</Eyebrow>
                      <span className={`ui-mono text-xs font-bold ${blastLevel === 'Severe' ? 'text-rose-400' : blastLevel === 'Broad' ? 'text-amber-400' : blastLevel === 'Limited' ? 'text-sky-400' : 'text-emerald-400'}`}>{blastLevel}</span>
                    </div>
                    <div className="grid grid-cols-3 gap-3 text-center">
                      <div className="p-3 bg-zinc-950 rounded-lg border border-zinc-800"><div className="ui-display text-xl font-bold text-zinc-100">{heldScopes.length}</div><div className="ui-mono text-[10px] text-zinc-500">scopes held</div></div>
                      <div className="p-3 bg-zinc-950 rounded-lg border border-zinc-800"><div className="ui-display text-xl font-bold text-sky-400">{readableDocs}</div><div className="ui-mono text-[10px] text-zinc-500">docs readable</div></div>
                      <div className="p-3 bg-zinc-950 rounded-lg border border-zinc-800"><div className={`ui-display text-xl font-bold ${deletableDocs ? 'text-rose-400' : 'text-zinc-100'}`}>{deletableDocs}</div><div className="ui-mono text-[10px] text-zinc-500">docs deletable</div></div>
                    </div>
                    <p className="ui-mono text-[10px] text-zinc-500 mt-2">If this identity were compromised, the above is the maximum reachable surface under the active policy.</p>
                  </Panel>
                </div>
              </div>

              {/* attack scenarios */}
              <Panel className="p-5">
                <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 mb-3">
                  <div className="flex items-center gap-2"><Crosshair className="w-4 h-4 text-amber-400" aria-hidden="true" /><Eyebrow>Simulate an attack</Eyebrow></div>
                  {sentinelInjected.length > 0 && <button onClick={clearThreats} className="ui-mono text-xs px-3 py-1.5 rounded-lg bg-zinc-800 hover:bg-zinc-700 border border-zinc-700 text-zinc-300 transition-colors flex items-center gap-1.5"><Trash2 className="w-3.5 h-3.5" aria-hidden="true" /> clear signals</button>}
                </div>
                <div className="flex flex-wrap gap-2">
                  {SENTINEL_SCENARIOS.map(s => (
                    <button key={s.id} onClick={() => simulateThreat(s)}
                      className="ui-mono text-xs px-3.5 py-2 rounded-lg bg-zinc-950 border border-zinc-800 text-zinc-200 hover:border-rose-500/40 hover:text-rose-300 transition-colors">
                      ▶ {s.label}
                    </button>
                  ))}
                </div>
              </Panel>

              {/* signal timeline */}
              <Panel className="p-5">
                <div className="flex items-center gap-2 mb-3"><Activity className="w-4 h-4 text-amber-400" aria-hidden="true" /><Eyebrow>Signal timeline</Eyebrow></div>
                {allSignals.length === 0 ? (
                  <div className="p-8 text-center ui-mono text-xs text-zinc-600 italic">No active threat signals. Change roles to trigger a SoD breach, or run a simulated attack above.</div>
                ) : (
                  <div className="space-y-1.5 max-h-80 overflow-y-auto">
                    {allSignals.map((s, i) => (
                      <div key={s.id || i} className="flex items-start gap-3 p-2.5 rounded-lg bg-zinc-950 border border-zinc-800">
                        <span className={`mt-0.5 h-2 w-2 rounded-full shrink-0 ${s.sev === 'critical' ? 'bg-rose-500' : s.sev === 'high' ? 'bg-amber-400' : s.sev === 'med' ? 'bg-sky-400' : 'bg-emerald-400'}`} />
                        <div className="min-w-0 flex-1">
                          <span className="text-xs text-zinc-300">{s.text}</span>
                          <div className="ui-mono text-[9px] text-zinc-600 mt-0.5">{s.ts === 'live' ? 'live · rule engine' : `${s.ts} · ${s.scenario || 'injected'}`}</div>
                        </div>
                        <span className={`ui-mono text-[9px] uppercase px-1.5 py-0.5 rounded border shrink-0 ${s.sev === 'critical' ? 'bg-rose-500/10 text-rose-400 border-rose-500/25' : s.sev === 'high' ? 'bg-amber-500/10 text-amber-400 border-amber-500/25' : s.sev === 'med' ? 'bg-sky-500/10 text-sky-400 border-sky-500/25' : 'bg-emerald-500/10 text-emerald-400 border-emerald-500/25'}`}>{s.sev}</span>
                      </div>
                    ))}
                  </div>
                )}
              </Panel>
            </div>
          )}

          {/* POSTURE DASHBOARD */}
          {activeTab === 'posture' && (
            <div className="p-6 max-w-7xl mx-auto w-full space-y-6 animate-fadeIn">
              <div className="flex flex-col md:flex-row md:items-end justify-between gap-3 border-b border-zinc-800 pb-4">
                <div>
                  <Eyebrow>Zero Trust posture</Eyebrow>
                  <h2 className="ui-display text-2xl font-bold text-zinc-100 mt-1">Identity control room</h2>
                  <p className="text-xs text-zinc-400">Live metrics derived from the current session, directory, and policy state.</p>
                </div>
                <button onClick={() => downloadAudit('csv')}
                  className="self-start md:self-auto flex items-center gap-2 px-4 py-2 rounded-lg bg-zinc-800 hover:bg-zinc-700 border border-zinc-700 ui-mono text-xs text-zinc-200 transition-colors">
                  <Download className="w-3.5 h-3.5" /> Export audit
                </button>
              </div>

              <div className="grid grid-cols-1 lg:grid-cols-3 gap-5">
                {/* Risk gauge */}
                <Panel className="p-6 flex flex-col items-center justify-center text-center">
                  <Eyebrow>Trust score</Eyebrow>
                  <RiskGauge score={posture.score} tone={posture.band.tone} />
                  <span className={`ui-mono text-xs font-bold text-${posture.band.tone}-400`}>{posture.band.label} posture</span>
                </Panel>

                {/* Risk factors */}
                <Panel className="p-6 lg:col-span-2 space-y-3">
                  <div className="flex items-center gap-2"><Gauge className="w-4 h-4 text-amber-400" /><h3 className="ui-mono text-xs font-bold uppercase text-zinc-200">Active risk signals</h3></div>
                  <div className="space-y-2">
                    {posture.factors.map((f, i) => (
                      <div key={i} className="flex items-center justify-between p-3 bg-zinc-950 rounded-lg border border-zinc-800">
                        <span className="flex items-center gap-2 text-xs text-zinc-300">
                          <span className={`h-2 w-2 rounded-full ${f.severity === 'high' ? 'bg-rose-400' : f.severity === 'med' ? 'bg-amber-400' : f.severity === 'low' ? 'bg-sky-400' : 'bg-emerald-400'}`} />
                          {f.label}
                        </span>
                        <span className="ui-mono text-[11px] text-zinc-500">{f.impact ? `−${f.impact}` : '✓'}</span>
                      </div>
                    ))}
                  </div>
                </Panel>
              </div>

              {/* KPI tiles */}
              <div className="grid grid-cols-2 lg:grid-cols-5 gap-4">
                {[
                  { label: 'Active claims', value: activeUserRoles.length, sub: activeUserRoles.join(', '), icon: Users },
                  { label: 'SoD violations', value: currentViolations.length, sub: currentViolations.length ? currentViolations[0].severity : 'none', icon: AlertTriangle, tone: currentViolations.length ? 'rose' : 'emerald' },
                  { label: 'Indexed chunks', value: documents.reduce((a, d) => a + (d.chunks || 0), 0), sub: `${documents.length} docs`, icon: FolderLock },
                  { label: 'Audit events', value: auditLogs.length, sub: 'this session', icon: Activity },
                  { label: 'PAM vault', value: pamLeaseActive ? `${pamLeaseTimeLeft}s` : 'Locked', sub: pamProvider, icon: KeyRound, tone: pamLeaseActive ? 'emerald' : 'zinc' }
                ].map((k, i) => (
                  <Panel key={i} className="p-4">
                    <div className="flex items-center justify-between mb-2">
                      <Eyebrow>{k.label}</Eyebrow>
                      <k.icon className={`w-4 h-4 text-${k.tone || 'amber'}-400`} />
                    </div>
                    <div className={`ui-display text-2xl font-bold text-${k.tone || 'zinc'}-${k.tone ? '400' : '100'}`}>{k.value}</div>
                    <div className="ui-mono text-[10px] text-zinc-500 truncate mt-0.5">{k.sub}</div>
                  </Panel>
                ))}
              </div>

              {/* Charts */}
              <div className="grid grid-cols-1 lg:grid-cols-2 gap-5">
                <Panel className="p-6">
                  <h3 className="ui-mono text-xs font-bold uppercase text-zinc-200 mb-4">Audit outcomes</h3>
                  <ResponsiveContainer width="100%" height={220}>
                    <BarChart data={auditChart}>
                      <XAxis dataKey="name" stroke="#71717a" fontSize={11} tickLine={false} axisLine={false} />
                      <YAxis stroke="#71717a" fontSize={11} tickLine={false} axisLine={false} allowDecimals={false} />
                      <Tooltip cursor={{ fill: '#27272a55' }} contentStyle={{ background: '#18181b', border: '1px solid #3f3f46', borderRadius: 8, fontSize: 12, fontFamily: 'JetBrains Mono' }} />
                      <Bar dataKey="value" radius={[6, 6, 0, 0]}>
                        {auditChart.map((e, i) => <Cell key={i} fill={e.fill} />)}
                      </Bar>
                    </BarChart>
                  </ResponsiveContainer>
                </Panel>
                <Panel className="p-6">
                  <h3 className="ui-mono text-xs font-bold uppercase text-zinc-200 mb-4">Granted scopes ({heldScopes.length}/{scopeUniverse.length})</h3>
                  <ResponsiveContainer width="100%" height={220}>
                    <PieChart>
                      <Pie data={scopeChart.map(s => ({ ...s, value: 1 }))} dataKey="value" nameKey="name" innerRadius={50} outerRadius={90} paddingAngle={2}>
                        {scopeChart.map((e, i) => <Cell key={i} fill={e.fill} />)}
                      </Pie>
                      <Tooltip contentStyle={{ background: '#18181b', border: '1px solid #3f3f46', borderRadius: 8, fontSize: 12, fontFamily: 'JetBrains Mono' }}
                        formatter={(v, n) => [heldScopes.includes(n) ? 'granted' : 'denied', n]} />
                    </PieChart>
                  </ResponsiveContainer>
                </Panel>
              </div>
            </div>
          )}

          {/* UNIFIED CONTROL PLANE */}
          {activeTab === 'controlplane' && (
            <div className="p-6 max-w-7xl mx-auto w-full space-y-6 animate-fadeIn">
              <div className="border-b border-zinc-800 pb-4 flex flex-col md:flex-row md:items-end justify-between gap-3">
                <div>
                  <Eyebrow>One pane of glass</Eyebrow>
                  <h2 className="ui-display text-2xl font-bold text-zinc-100 mt-1">IAM control plane</h2>
                  <p className="text-xs text-zinc-400">Every connected platform and action in one place — Okta, Entra, SailPoint, Saviynt, Ping, ForgeRock, and CyberArk.</p>
                </div>
                <div className="ui-mono text-xs text-zinc-400 bg-zinc-900 border border-zinc-800 rounded-lg px-3 py-2">
                  <span className="text-emerald-400 font-bold">{connectedCount}</span> / {IAM_TOOLS_CATALOG.length} connectors linked
                </div>
              </div>

              {/* global search */}
              <div className="relative">
                <Search aria-hidden="true" className="w-4 h-4 text-zinc-500 absolute left-3.5 top-1/2 -translate-y-1/2" />
                <input value={cpSearch} onChange={e => setCpSearch(e.target.value)}
                  aria-label="Search every IAM action across all tools"
                  placeholder="Search every action across all platforms — e.g. 'rotate', 'provision', 'SoD', 'SAML'…"
                  className="w-full bg-zinc-900 border border-zinc-800 focus:border-amber-400 rounded-xl pl-11 pr-4 py-3 text-sm text-zinc-100 placeholder-zinc-600" />
              </div>

              {/* search results OR tool grid */}
              {cpSearch ? (
                <Panel className="p-2">
                  <ul className="divide-y divide-zinc-800/60" aria-label="Search results">
                    {cpResults.length === 0 && <li className="p-6 text-center text-zinc-600 text-sm">No actions match "{cpSearch}".</li>}
                    {cpResults.map(({ tool, action }) => (
                      <li key={`${tool.id}-${action.id}`}>
                        <button onClick={() => openCpAction(tool.id, action.id)}
                          disabled={!connections[tool.id]}
                          className="w-full flex items-center gap-3 p-3 rounded-lg text-left hover:bg-amber-400/10 disabled:opacity-40 disabled:hover:bg-transparent transition-colors">
                          <span className="h-8 w-8 rounded-lg bg-zinc-800 flex items-center justify-center text-zinc-300 ui-mono text-[10px] font-bold shrink-0">{tool.name.substring(0, 2).toUpperCase()}</span>
                          <span className="min-w-0 flex-1">
                            <span className="block text-sm text-zinc-200">{action.name}</span>
                            <span className="block ui-mono text-[10px] text-zinc-500 truncate">{tool.name} · {action.endpoint}</span>
                          </span>
                          {!connections[tool.id] && <span className="ui-mono text-[9px] text-rose-400">not connected</span>}
                          <ChevronRight aria-hidden="true" className="w-4 h-4 text-zinc-600" />
                        </button>
                      </li>
                    ))}
                  </ul>
                </Panel>
              ) : (
                <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-4">
                  {IAM_TOOLS_CATALOG.map(tool => {
                    const on = connections[tool.id];
                    return (
                      <Panel key={tool.id} className="p-5 space-y-3">
                        <div className="flex items-start justify-between gap-2">
                          <div className="flex items-center gap-2.5 min-w-0">
                            <span className="h-9 w-9 rounded-lg bg-zinc-800 flex items-center justify-center text-zinc-200 ui-mono text-xs font-bold shrink-0">{tool.name.substring(0, 2).toUpperCase()}</span>
                            <div className="min-w-0">
                              <h3 className="text-sm font-bold text-zinc-100 truncate">{tool.name}</h3>
                              <p className="ui-mono text-[10px] text-zinc-500 truncate">{tool.category}</p>
                            </div>
                          </div>
                          <button onClick={() => toggleConnection(tool.id)}
                            role="switch" aria-checked={on} aria-label={`${on ? 'Disconnect' : 'Connect'} ${tool.name}`}
                            className={`shrink-0 flex items-center gap-1.5 px-2.5 py-1 rounded-full ui-mono text-[10px] font-bold border transition-colors ${on ? 'bg-emerald-500/10 text-emerald-400 border-emerald-500/25' : 'bg-zinc-800 text-zinc-400 border-zinc-700'}`}>
                            <span className={`h-2 w-2 rounded-full ${on ? 'bg-emerald-400' : 'bg-zinc-500'}`} />
                            {on ? 'Connected' : 'Connect'}
                          </button>
                        </div>
                        <div className="flex flex-wrap gap-1.5">
                          {tool.actions.map(a => (
                            <button key={a.id} onClick={() => openCpAction(tool.id, a.id)} disabled={!on}
                              className={`ui-mono text-[11px] px-2.5 py-1.5 rounded-lg border transition-colors ${cpSelected?.toolId === tool.id && cpSelected?.actionId === a.id ? 'bg-amber-400 text-zinc-950 font-bold border-amber-400' : 'bg-zinc-950 border-zinc-800 text-zinc-300 hover:border-amber-400/40 disabled:opacity-40'}`}>
                              {a.name}
                            </button>
                          ))}
                        </div>
                      </Panel>
                    );
                  })}
                </div>
              )}

              {/* broadcast across all connected systems */}
              <Panel className="p-5 space-y-3">
                <div className="flex items-center gap-2"><Waypoints aria-hidden="true" className="w-4 h-4 text-amber-400" /><Eyebrow>Broadcast — one action, every connected system</Eyebrow></div>
                <p className="text-xs text-zinc-400">Fan a single org-wide operation across all {connectedCount} connected platform(s) at once. Disconnected tools are skipped and noted.</p>
                <div className="flex flex-wrap gap-2" role="group" aria-label="Broadcast operations">
                  {BROADCAST_OPS.map(op => (
                    <button key={op.id} onClick={() => runBroadcast(op)} disabled={cpBusy}
                      className={`ui-mono text-xs px-3.5 py-2 rounded-lg border transition-colors disabled:opacity-50 ${op.id === 'lock' ? 'bg-rose-500/10 border-rose-500/30 text-rose-300 hover:bg-rose-500/20' : 'bg-zinc-950 border-zinc-800 text-zinc-200 hover:border-amber-400/40'}`}>
                      {op.id === 'lock' && <span aria-hidden="true">⛔ </span>}{op.label}
                    </button>
                  ))}
                </div>
              </Panel>

              {/* runner + activity feed */}
              <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
                <Panel className="p-5 space-y-3">
                  <Eyebrow>Action runner</Eyebrow>
                  {cpSelObj ? (
                    <>
                      <div className="flex items-center justify-between">
                        <span className="text-sm font-bold text-zinc-100">{cpSelObj.action.name}</span>
                        <span className="ui-mono text-[10px] text-zinc-500">{cpSelObj.tool.name}</span>
                      </div>
                      <div className="bg-zinc-950 border border-zinc-800 rounded-lg px-3 py-2 ui-mono text-xs text-amber-400 truncate">POST {cpSelObj.action.endpoint}</div>
                      <label className="block">
                        <span className="sr-only">JSON request body</span>
                        <textarea value={cpPayload} onChange={e => setCpPayload(e.target.value)} aria-label="JSON request body"
                          className="w-full h-32 bg-zinc-950 border border-zinc-800 rounded-lg p-3 ui-mono text-xs text-zinc-200 resize-none focus:border-amber-400" />
                      </label>
                      <button onClick={runCpAction} disabled={cpBusy}
                        className="w-full py-2.5 rounded-lg bg-amber-400 hover:bg-amber-300 disabled:opacity-50 text-zinc-950 font-bold text-xs transition-colors">
                        {cpBusy ? 'Running…' : `Run on ${cpSelObj.tool.name}`}
                      </button>
                    </>
                  ) : (
                    <div className="p-8 text-center text-zinc-600 text-sm">Pick an action from any platform above to load its request here.</div>
                  )}
                </Panel>

                <Panel className="p-5 space-y-3">
                  <div className="flex items-center gap-2"><Activity aria-hidden="true" className="w-4 h-4 text-amber-400" /><Eyebrow>Unified activity feed</Eyebrow></div>
                  <div aria-live="polite" className="space-y-1.5 max-h-64 overflow-y-auto">
                    {cpFeed.length === 0 && <div className="p-6 text-center text-zinc-600 text-sm">Actions you run land here, across every connector.</div>}
                    {cpFeed.map((f, i) => (
                      <div key={i} className="flex items-start gap-2 ui-mono text-[11px]">
                        {f.ok ? <CheckCircle2 aria-hidden="true" className="w-3.5 h-3.5 text-emerald-400 shrink-0 mt-0.5" /> : <XCircle aria-hidden="true" className="w-3.5 h-3.5 text-rose-400 shrink-0 mt-0.5" />}
                        <span className="text-zinc-500">{f.ts.substring(11)}</span>
                        <span className={f.ok ? 'text-zinc-300' : 'text-rose-400'}>{f.text}</span>
                      </div>
                    ))}
                  </div>
                </Panel>
              </div>
            </div>
          )}

          {/* OVERVIEW */}
          {activeTab === 'overview' && (
            <div className="p-6 max-w-7xl mx-auto w-full space-y-6 animate-fadeIn">
              <Panel className="p-8 relative overflow-hidden bg-gradient-to-br from-amber-400/10 via-zinc-900/40 to-zinc-900">
                <div className="absolute -right-10 -top-10 w-72 h-72 bg-amber-400/10 rounded-full blur-3xl pointer-events-none" />
                <div className="relative z-10 flex flex-col lg:flex-row justify-between gap-6">
                  <div className="space-y-3 max-w-2xl">
                    <Eyebrow>Cyber security · IAM professional services</Eyebrow>
                    <h1 className="ui-display text-3xl font-bold tracking-tight text-zinc-50">
                      Directory architecture, Zero Trust, and identity governance — operated, not described.
                    </h1>
                    <p className="text-sm text-zinc-400 leading-relaxed">
                      Every tab in this console runs a working simulation: federated SSO handshakes, JML lifecycles,
                      SoD enforcement, PAM checkout, IAM policy evaluation, and a RAG brain gated by those same policies.
                    </p>
                  </div>
                  <div className="shrink-0 flex flex-col gap-2 ui-mono text-xs">
                    <span className="px-3.5 py-1.5 bg-zinc-800/60 border border-zinc-700 text-zinc-300 rounded-full">SOC2 / ISO specialist</span>
                    <span className="px-3.5 py-1.5 bg-amber-400/10 border border-amber-400/30 text-amber-300 rounded-full">Zero Trust practitioner</span>
                  </div>
                </div>
              </Panel>

              <div className="grid grid-cols-1 md:grid-cols-3 gap-5">
                <Panel className="p-6 space-y-4">
                  <div className="flex items-center gap-2 border-b border-zinc-800 pb-3"><Fingerprint className="w-4 h-4 text-amber-400" /><h3 className="ui-mono text-xs font-bold uppercase tracking-wider text-zinc-200">Core directory security</h3></div>
                  <ul className="space-y-3 text-xs text-zinc-400">
                    <li className="flex gap-2"><CheckCircle2 className="w-4 h-4 text-amber-400 shrink-0" /><span><strong className="text-zinc-200">SSO & federation:</strong> credential mapping, cross-origin redirect controls.</span></li>
                    <li className="flex gap-2"><CheckCircle2 className="w-4 h-4 text-amber-400 shrink-0" /><span><strong className="text-zinc-200">Protocols:</strong> SAML 2.0 assertions, OAuth2 scopes, OIDC JWT claims.</span></li>
                    <li className="flex gap-2"><CheckCircle2 className="w-4 h-4 text-amber-400 shrink-0" /><span><strong className="text-zinc-200">JML:</strong> automated Joiner-Mover-Leaver triggers.</span></li>
                  </ul>
                </Panel>
                <Panel className="p-6 space-y-4">
                  <div className="flex items-center gap-2 border-b border-zinc-800 pb-3"><Workflow className="w-4 h-4 text-amber-400" /><h3 className="ui-mono text-xs font-bold uppercase tracking-wider text-zinc-200">Toolset coverage</h3></div>
                  <div className="grid grid-cols-2 gap-2 text-xs">
                    {[['Entra ID','95'],['Okta / OIDC','92'],['SailPoint IIQ','88'],['PingFederate','85'],['CyberArk PAM','90'],['Saviynt IGA','84']].map(([name, r]) => (
                      <div key={name} className="p-2.5 bg-zinc-950 rounded-xl border border-zinc-800">
                        <span className="block ui-mono text-[11px] text-zinc-300 truncate">{name}</span>
                        <div className="w-full bg-zinc-800 h-1 rounded-full mt-1.5 overflow-hidden"><div className="bg-amber-400 h-full" style={{ width: `${r}%` }} /></div>
                      </div>
                    ))}
                  </div>
                </Panel>
                <Panel className="p-6 space-y-4">
                  <div className="flex items-center gap-2 border-b border-zinc-800 pb-3"><Cpu className="w-4 h-4 text-amber-400" /><h3 className="ui-mono text-xs font-bold uppercase tracking-wider text-zinc-200">Automation & infra</h3></div>
                  <ul className="space-y-3 text-xs text-zinc-400">
                    <li className="flex gap-2"><Zap className="w-4 h-4 text-amber-400 shrink-0" /><span><strong className="text-zinc-200">PowerShell:</strong> AzureAD deployments, CyberArk safe queries.</span></li>
                    <li className="flex gap-2"><Zap className="w-4 h-4 text-amber-400 shrink-0" /><span><strong className="text-zinc-200">Python REST:</strong> bulk directory transfers, JWT extraction.</span></li>
                    <li className="flex gap-2"><Zap className="w-4 h-4 text-amber-400 shrink-0" /><span><strong className="text-zinc-200">API security:</strong> Spring Boot APIs, JWKS verification.</span></li>
                  </ul>
                </Panel>
              </div>

              <Panel className="p-6 text-center space-y-2">
                <Eyebrow>Proof of skill</Eyebrow>
                <p className="text-xs text-zinc-400 max-w-3xl mx-auto leading-relaxed">
                  Trace SAML/OIDC handshakes in <button onClick={() => setActiveTab('protocols')} className="text-amber-400 hover:underline">Protocols</button>,
                  run onboarding in <button onClick={() => setActiveTab('scripts')} className="text-amber-400 hover:underline">Automation scripts</button>,
                  or test policy verdicts in <button onClick={() => setActiveTab('security')} className="text-amber-400 hover:underline">Identity mesh</button>.
                </p>
              </Panel>
            </div>
          )}

          {/* OPERATOR CONSOLE */}
          {activeTab === 'operations' && (
            <div className="p-6 max-w-7xl mx-auto w-full space-y-6 animate-fadeIn">
              <div className="border-b border-zinc-800 pb-4">
                <h2 className="ui-display text-xl font-bold text-zinc-100">Multi-tool operator console</h2>
                <p className="text-xs text-zinc-400">Run administrative calls across SSO, CIAM, IGA, and PAM endpoints.</p>
              </div>
              <div className="grid grid-cols-1 lg:grid-cols-12 gap-6">
                <Panel className="lg:col-span-4 p-5 space-y-3">
                  <Eyebrow>1 · Choose system</Eyebrow>
                  <div className="space-y-2">
                    {IAM_TOOLS_CATALOG.map(tool => (
                      <button key={tool.id} onClick={() => handleSelectOpTool(tool)}
                        className={`w-full p-3 rounded-xl border text-left transition-colors flex items-center gap-3 ${
                          selectedOpTool.id === tool.id ? 'bg-amber-400/10 border-amber-400/40' : 'bg-zinc-950 border-zinc-800 hover:border-zinc-700'
                        }`}>
                        <div className="h-8 w-8 rounded-lg bg-zinc-800 flex items-center justify-center text-zinc-300 ui-mono font-bold text-xs shrink-0">{tool.name.substring(0,2).toUpperCase()}</div>
                        <div className="min-w-0">
                          <span className={`block text-xs font-bold ${selectedOpTool.id === tool.id ? 'text-amber-300' : 'text-zinc-300'}`}>{tool.name}</span>
                          <span className="block ui-mono text-[10px] text-zinc-500 truncate">{tool.category}</span>
                        </div>
                      </button>
                    ))}
                  </div>
                </Panel>

                <Panel className="lg:col-span-8 p-6 flex flex-col min-h-[500px] bg-zinc-900/40">
                  <div className="border-b border-zinc-800 pb-3 flex justify-between items-center ui-mono text-xs text-zinc-500">
                    <span>2 · Endpoint & payload</span><span className="text-amber-400 flex items-center gap-1"><Lock className="w-3 h-3" /> TLS enforced</span>
                  </div>
                  <div className="space-y-4 flex-1 pt-4">
                    <div className="space-y-1.5">
                      <Eyebrow>REST action</Eyebrow>
                      <div className="flex flex-wrap gap-2">
                        {selectedOpTool.actions.map(act => (
                          <button key={act.id} onClick={() => handleSelectOpAction(act)}
                            className={`px-3 py-2 rounded-lg ui-mono text-xs border transition-colors ${
                              selectedOpAction.id === act.id ? 'bg-amber-400 text-zinc-950 font-bold border-amber-400' : 'bg-zinc-900 text-zinc-400 border-zinc-800 hover:text-zinc-200'
                            }`}>{act.name}</button>
                        ))}
                      </div>
                    </div>
                    <div className="space-y-1">
                      <Eyebrow>Target URL</Eyebrow>
                      <div className="bg-zinc-950 border border-zinc-800 p-2.5 rounded-lg ui-mono text-xs text-amber-400 truncate">POST {selectedOpAction.endpoint}</div>
                    </div>
                    <div className="space-y-1.5">
                      <Eyebrow>JSON body</Eyebrow>
                      <textarea value={opPayloadJson} onChange={e => setOpPayloadJson(e.target.value)}
                        className="w-full h-28 bg-zinc-950 border border-zinc-800 rounded-lg p-3 ui-mono text-xs text-zinc-200 resize-none focus:border-amber-400" />
                    </div>
                    {opExecutionLogs.length > 0 && (
                      <div className="space-y-1.5">
                        <Eyebrow>Output</Eyebrow>
                        <div className="bg-zinc-950 border border-zinc-800 p-3 rounded-lg ui-mono text-[10px] space-y-1 max-h-36 overflow-y-auto">
                          {opExecutionLogs.map((l, i) => (
                            <div key={i} className={l.startsWith('✓') ? 'text-emerald-400 font-bold' : l.startsWith('✕') ? 'text-rose-400 font-bold' : l.startsWith('📡') ? 'text-amber-400' : 'text-zinc-400'}>{l}</div>
                          ))}
                        </div>
                      </div>
                    )}
                  </div>
                  <div className="border-t border-zinc-800 pt-4 mt-4 flex justify-between items-center ui-mono">
                    <span className="text-[11px] text-zinc-500">claims: [ {activeUserRoles.join(', ')} ]</span>
                    <button onClick={executeOperatorAction} disabled={opIsRunning}
                      className="px-6 py-2.5 rounded-lg bg-amber-400 hover:bg-amber-300 disabled:opacity-50 text-zinc-950 font-bold text-xs transition-colors">
                      {opIsRunning ? 'Running…' : 'Run operation'}
                    </button>
                  </div>
                </Panel>
              </div>
            </div>
          )}

          {/* PROTOCOLS */}
          {activeTab === 'protocols' && (
            <div className="p-6 max-w-7xl mx-auto w-full space-y-6 animate-fadeIn">
              <div className="border-b border-zinc-800 pb-4 flex flex-col md:flex-row justify-between gap-3 md:items-center">
                <div>
                  <h2 className="ui-display text-xl font-bold text-zinc-100">SAML 2.0 vs OIDC flow simulator</h2>
                  <p className="text-xs text-zinc-400">Step through federated token exchange and metadata handshakes.</p>
                </div>
                <div className="flex bg-zinc-900 p-1 border border-zinc-800 rounded-lg ui-mono text-xs">
                  {['OIDC','SAML'].map(p => (
                    <button key={p} onClick={() => { setSelectedProtocol(p); setProtocolStep(0); setProtocolTrace([]); }}
                      aria-pressed={selectedProtocol === p}
                      className={`px-4 py-1.5 rounded-md transition-colors ${selectedProtocol === p ? 'bg-amber-400 text-zinc-950 font-bold' : 'text-zinc-400 hover:text-zinc-200'}`}>
                      {p === 'OIDC' ? 'OpenID Connect' : 'SAML 2.0'}
                    </button>
                  ))}
                </div>
              </div>
              <div className="grid grid-cols-1 lg:grid-cols-12 gap-6">
                <Panel className="lg:col-span-4 p-6 flex flex-col justify-between gap-6">
                  <div className="space-y-4">
                    <Eyebrow>Trace flow</Eyebrow>
                    <div className="relative space-y-4 pl-6 border-l border-zinc-800">
                      {[1,2,3,4].map(n => (
                        <div key={n} className="relative">
                          <span className={`absolute -left-[31px] top-0 h-4 w-4 rounded-full border ui-mono text-[9px] flex items-center justify-center font-bold ${
                            protocolStep === n ? 'bg-amber-400 border-amber-300 text-zinc-950' :
                            protocolStep > n ? 'bg-emerald-500 border-emerald-400 text-zinc-950' : 'bg-zinc-950 border-zinc-700 text-zinc-600'
                          }`}>{n}</span>
                          <span className={`text-xs font-bold ${protocolStep === n ? 'text-amber-400' : 'text-zinc-400'}`}>
                            {selectedProtocol === 'OIDC'
                              ? ['Authorization redirect','User auth & MFA','Code exchange','ID token validation'][n-1]
                              : ['SP AuthnRequest','IdP authenticate','Assertion signed','ACS validation'][n-1]}
                          </span>
                        </div>
                      ))}
                    </div>
                  </div>
                  <button onClick={runProtocolStep}
                    className="w-full py-3 bg-amber-400 hover:bg-amber-300 text-zinc-950 font-bold text-xs rounded-lg flex items-center justify-center gap-2 transition-colors">
                    {protocolStep === 4 ? 'Reset simulator' : 'Next exchange step'} <ArrowRight className="w-4 h-4" />
                  </button>
                </Panel>
                <Panel className="lg:col-span-8 p-6 flex flex-col min-h-[350px] bg-zinc-900/40">
                  <div className="border-b border-zinc-800 pb-3 flex justify-between items-center ui-mono text-xs text-zinc-500">
                    <span>Federated output log</span><span className="text-amber-400">ACS listener active</span>
                  </div>
                  <div className="flex-1 p-2 ui-mono text-[11px] leading-relaxed space-y-1.5 overflow-y-auto">
                    {protocolTrace.length === 0
                      ? <div className="text-zinc-600 italic text-center p-12">Click "Next exchange step" to inspect the handshake.</div>
                      : protocolTrace.map((l, i) => <div key={i} className={l.startsWith('✓') ? 'text-emerald-400 font-bold' : l.startsWith('👉') || l.startsWith('👈') ? 'text-amber-400' : 'text-zinc-300'}>{l}</div>)}
                  </div>
                </Panel>
              </div>
            </div>
          )}

          {/* SCRIPTS */}
          {activeTab === 'scripts' && (
            <div className="p-6 max-w-7xl mx-auto w-full space-y-6 animate-fadeIn">
              <div className="border-b border-zinc-800 pb-4">
                <h2 className="ui-display text-xl font-bold text-zinc-100">Automation sandbox</h2>
                <p className="text-xs text-zinc-400">Simulated PowerShell, Python, and Microsoft Graph runs against directories.</p>
              </div>
              <div className="grid grid-cols-1 lg:grid-cols-12 gap-6">
                <Panel className="lg:col-span-4 p-5 space-y-3">
                  <Eyebrow>Task library</Eyebrow>
                  <div className="space-y-2">
                    {[
                      { id:'okta-onboarding', title:'Okta bulk onboarding', lang:'Python', desc:'Syncs Joiner accounts to workforce SSO.' },
                      { id:'cyberark-vault', title:'CyberArk safe creation', lang:'PowerShell', desc:'Allocates admin safes, rotates credentials.' },
                      { id:'entra-audit', title:'Entra group audit', lang:'MS Graph', desc:'Iterates members, alerts on SoD.' }
                    ].map(s => (
                      <button key={s.id} onClick={() => { setSelectedScript(s.id); setScriptConsoleOutput([]); }}
                        className={`w-full p-4 rounded-xl border text-left transition-colors ${selectedScript === s.id ? 'bg-amber-400/10 border-amber-400/40' : 'bg-zinc-950 border-zinc-800 hover:border-zinc-700'}`}>
                        <div className="flex justify-between items-center mb-1">
                          <span className="ui-mono text-[10px] bg-zinc-800 px-1.5 py-0.5 rounded text-zinc-300">{s.lang}</span>
                          <span className={`h-2 w-2 rounded-full ${selectedScript === s.id ? 'bg-amber-400' : 'bg-zinc-700'}`} />
                        </div>
                        <span className={`block text-xs font-bold mb-1 ${selectedScript === s.id ? 'text-amber-300' : 'text-zinc-200'}`}>{s.title}</span>
                        <p className="text-[10px] text-zinc-500 leading-relaxed">{s.desc}</p>
                      </button>
                    ))}
                  </div>
                  <button onClick={runAutomationScript} disabled={scriptRunning}
                    className="w-full py-3 bg-amber-400 hover:bg-amber-300 disabled:opacity-50 text-zinc-950 font-bold text-xs rounded-lg transition-colors">
                    {scriptRunning ? 'Executing…' : 'Run script task'}
                  </button>
                </Panel>
                <Panel className="lg:col-span-8 p-6 flex flex-col justify-between min-h-[450px] bg-zinc-900/40">
                  <div className="border-b border-zinc-800 pb-3 flex justify-between items-center ui-mono text-xs text-zinc-500">
                    <span>Terminal output</span><span className="text-amber-400">script engine</span>
                  </div>
                  <div className="flex-1 p-2 ui-mono text-[11px] leading-relaxed space-y-1.5 overflow-y-auto">
                    {consoleOutput.length === 0
                      ? <div className="text-zinc-600 italic text-center p-16">Click "Run script task" to simulate the operation.</div>
                      : consoleOutput.map((l, i) => (
                        <div key={i} className={l.startsWith('✓') ? 'text-emerald-400 font-bold' : l.startsWith('⚡') ? 'text-amber-400' : l.startsWith('⚠️') ? 'text-amber-400' : 'text-zinc-300'}>
                          <span className="text-zinc-600">PS&gt;</span> {l}
                        </div>
                      ))}
                  </div>
                  <div className="border-t border-zinc-800 pt-3 ui-mono text-[10px] text-zinc-500">
                    <span>Target endpoint:</span>
                    <code className="block text-amber-400 bg-zinc-950 p-2 rounded border border-zinc-800 mt-1.5 truncate">
                      {selectedScript === 'okta-onboarding' && 'requests.post("https://api.okta.com/v1/users", headers={"Authorization": "SSWS ***"})'}
                      {selectedScript === 'cyberark-vault' && 'New-PASSafe -SafeName "OMNI_PROD_VAULT" -CPMName "CPM_Core_01"'}
                      {selectedScript === 'entra-audit' && 'Get-MgGroupMember -GroupId "entra-prod-admins-id-9528"'}
                    </code>
                  </div>
                </Panel>
              </div>
            </div>
          )}

          {/* IDENTITY MESH */}
          {activeTab === 'security' && (
            <div className="p-6 max-w-7xl mx-auto w-full space-y-6 animate-fadeIn">
              <div className="border-b border-zinc-800 pb-4 flex flex-col lg:flex-row justify-between gap-4 lg:items-center">
                <div>
                  <h2 className="ui-display text-xl font-bold text-zinc-100">Identity mesh hub</h2>
                  <p className="text-xs text-zinc-400">Directory bridges, SSO constraints, JML lifecycle, and governance.</p>
                </div>
                <div className="flex flex-wrap bg-zinc-900 border border-zinc-800 p-1 rounded-lg ui-mono">
                  {[['federation','Federation & PAM'],['lifecycle-jml','JML lifecycle'],['certifications','Attestations'],['policies','Policy JSON']].map(([id, label]) => (
                    <button key={id} onClick={() => setSecuritySubTab(id)}
                      aria-pressed={securitySubTab === id}
                      className={`px-3 py-1.5 rounded-md text-xs transition-colors ${securitySubTab === id ? 'bg-amber-400 text-zinc-950 font-bold' : 'text-zinc-400 hover:text-zinc-200'}`}>{label}</button>
                  ))}
                </div>
              </div>

              {securitySubTab === 'federation' && (
                <div className="space-y-6 animate-fadeIn">
                  <div className="grid grid-cols-1 lg:grid-cols-4 gap-4">
                    <Panel className="p-5 space-y-3">
                      <div className="flex items-center justify-between"><Eyebrow>Workforce SSO</Eyebrow><span className="ui-mono text-[10px] bg-zinc-800 text-zinc-400 px-1.5 py-0.5 rounded">AM</span></div>
                      <div className="space-y-1.5 ui-mono">
                        {['Okta','PingID'].map(p => (
                          <button key={p} onClick={() => { setSsoProvider(p); setCiamMode(false); }}
                            className={`w-full py-2 px-3 rounded-lg text-xs text-left flex items-center justify-between transition-colors ${ssoProvider === p && !ciamMode ? 'bg-amber-400 text-zinc-950 font-bold' : 'bg-zinc-950 border border-zinc-800 text-zinc-400 hover:text-zinc-200'}`}>
                            <span>{p === 'Okta' ? 'Okta Workforce' : 'PingFederate'}</span>{ssoProvider === p && !ciamMode && <CheckCircle2 className="w-3.5 h-3.5" />}
                          </button>
                        ))}
                      </div>
                    </Panel>
                    <Panel className="p-5 space-y-3">
                      <div className="flex items-center justify-between"><Eyebrow>Consumer (CIAM)</Eyebrow><span className="ui-mono text-[10px] bg-zinc-800 text-zinc-400 px-1.5 py-0.5 rounded">CIAM</span></div>
                      <div className="space-y-1.5 ui-mono">
                        {['ForgeRock','PingCIAM'].map(p => (
                          <button key={p} onClick={() => { setCiamProvider(p); setCiamMode(true); }}
                            className={`w-full py-2 px-3 rounded-lg text-xs text-left flex items-center justify-between transition-colors ${ciamProvider === p && ciamMode ? 'bg-amber-400 text-zinc-950 font-bold' : 'bg-zinc-950 border border-zinc-800 text-zinc-400 hover:text-zinc-200'}`}>
                            <span>{p === 'ForgeRock' ? 'ForgeRock CIAM' : 'Ping CIAM'}</span>{ciamProvider === p && ciamMode && <CheckCircle2 className="w-3.5 h-3.5" />}
                          </button>
                        ))}
                      </div>
                    </Panel>
                    <Panel className="p-5 lg:col-span-2 flex flex-col justify-between">
                      <div>
                        <Eyebrow>Decoded OAuth2 bearer claims</Eyebrow>
                        <div className="p-3 bg-zinc-950 rounded-lg border border-zinc-800 mt-2 ui-mono text-[11px] leading-relaxed text-zinc-400 max-h-36 overflow-y-auto space-y-1">
                          <div><span className="text-amber-400">"iss":</span> "https://auth.{activeDir.toLowerCase()}.com/oauth2/default"</div>
                          <div><span className="text-amber-400">"roles":</span> {JSON.stringify(activeUserRoles)}</div>
                          <div><span className="text-amber-400">"scope":</span> "{aggregateScopes(activeUserRoles).join(' ')}"</div>
                          <div><span className="text-sky-400">"lifecycle":</span> "{userLifecycleStatus}"</div>
                          <div className="text-zinc-600 truncate pt-1 border-t border-zinc-800">jwt: {jwtToken}</div>
                        </div>
                      </div>
                      <button onClick={triggerSSORedirectSim} disabled={ssoInProgress}
                        className="mt-3 w-full py-2 bg-zinc-800 hover:bg-zinc-700 disabled:opacity-50 text-zinc-200 ui-mono rounded-lg text-xs transition-colors">
                        {ssoInProgress ? 'Redirecting…' : 'Force OIDC claims refresh'}
                      </button>
                    </Panel>
                  </div>

                  {/* JWT INSPECTOR */}
                  {(() => {
                    const j = decodeJwt(jwtToken);
                    const exp = j.payload?.exp;
                    const secsLeft = exp ? Math.max(0, exp - Math.floor(nowTick / 1000)) : null;
                    const expired = secsLeft === 0;
                    return (
                      <Panel className="p-6 space-y-4">
                        <div className="flex items-center justify-between">
                          <div className="flex items-center gap-2"><Eye className="w-4 h-4 text-amber-400" /><h3 className="ui-mono text-sm font-bold uppercase text-zinc-200">JWT inspector</h3></div>
                          {secsLeft !== null && (
                            <span className={`ui-mono text-[11px] px-2 py-0.5 rounded border ${expired ? 'bg-rose-500/10 text-rose-400 border-rose-500/25' : 'bg-emerald-500/10 text-emerald-400 border-emerald-500/25'}`}>
                              {expired ? 'token expired' : `expires in ${Math.floor(secsLeft / 60)}m ${secsLeft % 60}s`}
                            </span>
                          )}
                        </div>
                        <div className="bg-zinc-950 border border-zinc-800 rounded-lg p-3 ui-mono text-[11px] break-all leading-relaxed">
                          <span className="text-rose-400">{jwtToken.split('.')[0]}</span>
                          <span className="text-zinc-600">.</span>
                          <span className="text-amber-400">{jwtToken.split('.')[1]}</span>
                          <span className="text-zinc-600">.</span>
                          <span className="text-sky-400">{jwtToken.split('.')[2]}</span>
                        </div>
                        <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                          <div>
                            <Eyebrow><span className="text-rose-400">Header</span></Eyebrow>
                            <pre className="mt-1 bg-zinc-950 border border-zinc-800 rounded-lg p-3 ui-mono text-[11px] text-zinc-300 overflow-x-auto">{JSON.stringify(j.header, null, 2)}</pre>
                          </div>
                          <div>
                            <Eyebrow><span className="text-amber-400">Payload</span></Eyebrow>
                            <pre className="mt-1 bg-zinc-950 border border-zinc-800 rounded-lg p-3 ui-mono text-[11px] text-zinc-300 overflow-x-auto">{JSON.stringify(j.payload, null, 2)}</pre>
                          </div>
                        </div>
                        <p className="ui-mono text-[10px] text-zinc-500">Signature verified locally against the {activeDir} JWKS public key. Claims regenerate on every role change or SSO refresh.</p>
                      </Panel>
                    );
                  })()}

                  <Panel className="p-6 flex flex-col lg:flex-row justify-between gap-6">
                    <div className="flex-1 space-y-3 lg:border-r border-zinc-800 lg:pr-6">
                      <div className="flex items-center gap-2 border-b border-zinc-800 pb-2"><Lock className="w-4 h-4 text-amber-400" /><h3 className="ui-mono text-sm font-bold uppercase text-zinc-200">{pamProvider} ephemeral safe</h3></div>
                      <p className="text-xs text-zinc-400 leading-relaxed">Destructive actions (like document deletes) require a temporary token lease. Credentials auto-expire.</p>
                      <Eyebrow>Justification</Eyebrow>
                      <select value={selectedPamReason} onChange={e => setSelectedPamReason(e.target.value)}
                        className="w-full bg-zinc-950 border border-zinc-800 px-3 py-2 rounded-lg text-zinc-300 text-xs">
                        <option>Emergency production hotfix remediation</option>
                        <option>Quarterly data audit & pruning campaign</option>
                      </select>
                    </div>
                    <div className="w-full lg:w-80 bg-zinc-950 border border-zinc-800 p-4 rounded-xl flex flex-col justify-between gap-3">
                      <div className="text-center p-2">
                        <Eyebrow>Vault status</Eyebrow>
                        <div className={`ui-mono text-sm font-bold mt-1 ${pamLeaseActive ? 'text-emerald-400' : 'text-rose-400'}`}>{pamLeaseActive ? `ACTIVE · ${pamLeaseTimeLeft}s` : 'LOCKED'}</div>
                      </div>
                      <button onClick={triggerPamLeaseRequest} disabled={pamApprovalRequested}
                        className="w-full py-2 bg-amber-400 hover:bg-amber-300 disabled:opacity-50 text-zinc-950 ui-mono rounded-lg text-xs font-bold transition-colors">
                        {pamApprovalRequested ? 'Authorizing…' : pamLeaseActive ? 'Rotate credentials' : 'Checkout safe token'}
                      </button>
                    </div>
                  </Panel>
                </div>
              )}

              {securitySubTab === 'lifecycle-jml' && (
                <div className="space-y-6 animate-fadeIn">
                  <Panel className="p-6 space-y-4">
                    <div><h3 className="ui-mono text-sm font-bold uppercase text-zinc-200">Joiner-Mover-Leaver engine</h3><p className="text-xs text-zinc-400">Trigger provisioning workflows: birthright claims, SoD re-eval, or termination.</p></div>
                    <div className="grid grid-cols-1 md:grid-cols-4 gap-3">
                      {[
                        { id:'Active Workforce', icon:'👤', desc:'Standard admin role with certified claims.' },
                        { id:'New Hire Onboarding', icon:'🌱', desc:'Joiner birthright → ROLE_ANALYST.' },
                        { id:'Role Transfer', icon:'💼', desc:'Mover event, triggers SoD re-eval.' },
                        { id:'Terminated', icon:'⛔', desc:'Leaver event, instant deprovisioning.' }
                      ].map(s => (
                        <button key={s.id} onClick={() => executeLifecycleTransition(s.id)}
                          className={`p-4 rounded-xl border text-left transition-colors ${userLifecycleStatus === s.id ? 'bg-amber-400/10 border-amber-400/40' : 'bg-zinc-950 border-zinc-800 hover:border-zinc-700'}`}>
                          <div className="flex justify-between items-center mb-2"><span className="text-xl">{s.icon}</span><span className={`h-2 w-2 rounded-full ${userLifecycleStatus === s.id ? 'bg-amber-400' : 'bg-zinc-700'}`} /></div>
                          <span className={`block text-xs font-bold mb-1 ${userLifecycleStatus === s.id ? 'text-amber-300' : 'text-zinc-300'}`}>{s.id}</span>
                          <p className="text-[10px] text-zinc-500 leading-relaxed">{s.desc}</p>
                        </button>
                      ))}
                    </div>
                    {jmlTransitioning && (
                      <div className="p-4 bg-zinc-950 rounded-xl border border-zinc-800 space-y-3">
                        <div className="flex justify-between ui-mono text-xs text-zinc-400"><span>Provisioning hook…</span><span>Step {jmlStep}/3</span></div>
                        <div className="w-full bg-zinc-800 h-1 rounded-full overflow-hidden"><div className="bg-amber-400 h-full transition-all duration-500" style={{ width: `${(jmlStep/3)*100}%` }} /></div>
                        <div className="grid grid-cols-3 text-center ui-mono text-[10px] text-zinc-500">
                          <span className={jmlStep >= 1 ? 'text-amber-400 font-bold' : ''}>1 · Revoke scopes</span>
                          <span className={jmlStep >= 2 ? 'text-amber-400 font-bold' : ''}>2 · Sync {igaProvider}</span>
                          <span className={jmlStep >= 3 ? 'text-amber-400 font-bold' : ''}>3 · Regen JWT</span>
                        </div>
                      </div>
                    )}
                  </Panel>

                  <Panel className="p-6 space-y-4">
                    <div><h3 className="ui-mono text-sm font-bold uppercase text-zinc-200">{igaProvider} access request</h3><p className="text-xs text-zinc-400">Request roles. The engine enforces SoD before approval.</p></div>
                    <div className="grid grid-cols-1 md:grid-cols-2 gap-4 text-xs">
                      <div className="space-y-3">
                        <div><Eyebrow>Target role</Eyebrow>
                          <select value={targetRequestRole} onChange={e => setTargetRequestRole(e.target.value)}
                            className="w-full bg-zinc-950 border border-zinc-800 rounded-lg px-3 py-2 mt-1 ui-mono text-amber-400 font-bold">
                            <option value="ROLE_DATA_ENGINEER">ROLE_DATA_ENGINEER</option>
                            <option value="ROLE_COMPLIANCE">ROLE_COMPLIANCE</option>
                            <option value="ROLE_ANALYST">ROLE_ANALYST</option>
                            <option value="ROLE_ADMIN">ROLE_ADMIN</option>
                          </select>
                        </div>
                        <div><Eyebrow>Justification</Eyebrow>
                          <input value={requestJustification} onChange={e => setRequestJustification(e.target.value)}
                            className="w-full bg-zinc-950 border border-zinc-800 rounded-lg px-3 py-2 mt-1 text-zinc-300" />
                        </div>
                        <button onClick={requestAccessProvisioning} className="w-full py-2 bg-amber-400 hover:bg-amber-300 text-zinc-950 ui-mono font-bold rounded-lg transition-colors">Submit request</button>
                      </div>
                      <div className="bg-zinc-950 border border-zinc-800 p-4 rounded-xl">
                        <Eyebrow>Feedback</Eyebrow>
                        {requestStatusMsg
                          ? <div className={`mt-2 p-3 rounded-lg border text-xs ui-mono ${requestStatusMsg.type === 'success' ? 'bg-emerald-500/10 border-emerald-500/20 text-emerald-400' : requestStatusMsg.type === 'error' ? 'bg-rose-500/10 border-rose-500/20 text-rose-400' : 'bg-zinc-900 border-zinc-800 text-zinc-400'}`}>{requestStatusMsg.text}</div>
                          : <div className="p-8 text-center text-zinc-600 ui-mono text-xs italic">Awaiting submission…</div>}
                      </div>
                    </div>
                  </Panel>
                </div>
              )}

              {securitySubTab === 'certifications' && (
                <Panel className="p-6 space-y-4 animate-fadeIn">
                  <div><h3 className="ui-mono text-sm font-bold uppercase text-zinc-200">Access attestation review</h3><p className="text-xs text-zinc-400">Revoking an entitlement strips the scope from the active session.</p></div>
                  <div className="overflow-x-auto">
                    <table className="w-full text-left text-xs ui-mono">
                      <thead><tr className="border-b border-zinc-800 text-zinc-500 text-[10px] uppercase">
                        <th className="py-2">Scope</th><th className="py-2">Certifier</th><th className="py-2">State</th><th className="py-2 text-right">Actions</th>
                      </tr></thead>
                      <tbody className="divide-y divide-zinc-800/60">
                        {attestations.map(a => (
                          <tr key={a.id} className="hover:bg-zinc-900/40">
                            <td className="py-3 text-amber-400 font-bold">{a.role}</td>
                            <td className="py-3 text-zinc-400">{a.certifier}</td>
                            <td className="py-3"><StatusPill status={a.status} /></td>
                            <td className="py-3 text-right">
                              <div className="flex justify-end gap-1.5">
                                <button onClick={() => attestationAction(a.id, 'Certified', a.role)} className="px-2 py-1 bg-emerald-500/10 hover:bg-emerald-500/20 text-emerald-400 border border-emerald-500/25 rounded transition-colors">Approve</button>
                                <button onClick={() => attestationAction(a.id, 'Revoked', a.role)} className="px-2 py-1 bg-rose-500/10 hover:bg-rose-500/20 text-rose-400 border border-rose-500/25 rounded transition-colors">Revoke</button>
                              </div>
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </Panel>
              )}

              {securitySubTab === 'policies' && (
                <div className="grid grid-cols-1 lg:grid-cols-12 gap-6 animate-fadeIn">
                  <Panel className="lg:col-span-7 overflow-hidden flex flex-col min-h-[400px]">
                    <div className="p-4 bg-zinc-900 border-b border-zinc-800 flex justify-between items-center">
                      <span className="ui-mono text-xs font-bold text-zinc-200">IAM policy editor</span>
                      <div className="flex items-center gap-2">
                        <StatusPill status={policyParseStatus.valid ? 'Clean' : 'Denied'} />
                        <button onClick={() => saveVersion()} disabled={!policyParseStatus.valid}
                          className="flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-amber-400 hover:bg-amber-300 disabled:opacity-40 text-zinc-950 ui-mono text-[11px] font-bold transition-colors">
                          <Save className="w-3 h-3" /> Save version
                        </button>
                      </div>
                    </div>
                    <textarea value={policyDoc}
                      onChange={e => { setPolicyDoc(e.target.value); try { JSON.parse(e.target.value); setPolicyParseStatus({ valid: true, error: null }); } catch (err) { setPolicyParseStatus({ valid: false, error: err.message }); } }}
                      className="flex-1 p-4 bg-zinc-950 ui-mono text-xs leading-relaxed text-zinc-300 resize-none" spellCheck={false} />
                    {!policyParseStatus.valid && <div className="p-2 bg-rose-950/40 border-t border-rose-500/30 ui-mono text-[10px] text-rose-300">JSON error: {policyParseStatus.error}</div>}
                  </Panel>
                  <Panel className="lg:col-span-5 p-6 space-y-4">
                    <div className="flex items-center justify-between">
                      <Eyebrow>Policy sandbox</Eyebrow>
                      <select value={simRole} onChange={e => setSimRole(e.target.value)}
                        className="bg-zinc-950 border border-zinc-800 rounded-lg px-2 py-1 text-[11px] text-zinc-300 ui-mono">
                        <option value="live">Live session</option>
                        {ENTERPRISE_ROLES.map(r => <option key={r.id} value={r.id}>as {r.id}</option>)}
                      </select>
                    </div>
                    <p className="ui-mono text-[11px] text-zinc-500">Evaluating as [ {simEffectiveRoles.join(', ')} ]</p>
                    <div className="grid grid-cols-2 gap-2">
                      <div><label className="block ui-mono text-[10px] text-zinc-500 mb-1">Resource</label>
                        <select value={evalResource} onChange={e => setEvalResource(e.target.value)} className="w-full bg-zinc-950 border border-zinc-800 rounded-lg px-3 py-2 text-xs text-zinc-300 ui-mono">
                          {documents.map(d => <option key={d.id} value={d.id}>{d.name}</option>)}
                          <option value="*">* (all)</option>
                        </select>
                      </div>
                      <div><label className="block ui-mono text-[10px] text-zinc-500 mb-1">Action</label>
                        <select value={evalAction} onChange={e => setEvalAction(e.target.value)} className="w-full bg-zinc-950 border border-zinc-800 rounded-lg px-3 py-2 text-xs text-zinc-300 ui-mono">
                          <option value="document:read">document:read</option>
                          <option value="document:query">document:query</option>
                          <option value="document:write">document:write</option>
                          <option value="document:delete">document:delete</option>
                          <option value="document:generate_embeddings">document:generate_embeddings</option>
                        </select>
                      </div>
                    </div>
                    {(() => {
                      const v = evaluatePolicy(evalAction, evalResource, simEffectiveRoles, policyDoc);
                      return (
                        <div className="p-4 bg-zinc-950 rounded-xl border border-zinc-800 space-y-2 text-xs">
                          <div className="flex justify-between items-center pb-2 border-b border-zinc-800">
                            <span className="text-zinc-500">Verdict</span>
                            <span className={`ui-mono font-bold px-2 py-0.5 rounded border ${v.effect === 'Allow' ? 'bg-emerald-500/10 text-emerald-400 border-emerald-500/25' : 'bg-rose-500/10 text-rose-400 border-rose-500/25'}`}>{v.effect}</span>
                          </div>
                          <div className="flex justify-between"><span className="text-zinc-500">Rule</span><span className="ui-mono text-amber-400">{v.ruleSid}</span></div>
                          <div className="pt-1 space-y-0.5">{v.trace.map((t, i) => <div key={i} className="ui-mono text-[10px] text-zinc-400">{t}</div>)}</div>
                        </div>
                      );
                    })()}
                  </Panel>

                  {/* Permission matrix */}
                  <Panel className="lg:col-span-12 p-6 space-y-4">
                    <div className="flex items-center gap-2"><Grid3x3 className="w-4 h-4 text-amber-400" /><h3 className="ui-mono text-xs font-bold uppercase text-zinc-200">Permission matrix · resource {evalResource}</h3></div>
                    <div className="overflow-x-auto">
                      <table className="w-full text-left ui-mono text-[11px]">
                        <thead><tr className="border-b border-zinc-800 text-zinc-500 text-[10px] uppercase">
                          <th className="py-2 pr-3">Role</th>
                          {MATRIX_ACTIONS.map(a => <th key={a} className="py-2 px-2 text-center">{a.split(':')[1]}</th>)}
                        </tr></thead>
                        <tbody className="divide-y divide-zinc-800/60">
                          {matrixRoles.map(role => (
                            <tr key={role} className={activeUserRoles.includes(role) ? 'bg-amber-400/5' : ''}>
                              <td className="py-2 pr-3 text-amber-400 font-bold">{role}{activeUserRoles.includes(role) && <span className="text-zinc-500"> ●</span>}</td>
                              {MATRIX_ACTIONS.map(a => {
                                const eff = evaluatePolicy(a, evalResource, [role], policyDoc).effect;
                                return <td key={a} className="py-2 px-2 text-center">
                                  <span className={eff === 'Allow' ? 'text-emerald-400' : 'text-rose-500/60'}>{eff === 'Allow' ? '✓' : '✕'}</span>
                                </td>;
                              })}
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                    <p className="ui-mono text-[10px] text-zinc-500">● marks roles held in the live session. Edit the JSON on the left and the matrix recomputes instantly.</p>
                  </Panel>

                  {/* Version history + diff */}
                  <Panel className="lg:col-span-12 p-6 space-y-4">
                    <div className="flex items-center gap-2"><History className="w-4 h-4 text-amber-400" /><h3 className="ui-mono text-xs font-bold uppercase text-zinc-200">Policy version history</h3></div>
                    <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
                      <div className="space-y-2">
                        {policyVersions.map((v, idx) => (
                          <div key={v.id} className={`p-3 rounded-lg border flex items-center justify-between gap-2 ${diffVersionId === v.id ? 'bg-amber-400/5 border-amber-400/30' : 'bg-zinc-950 border-zinc-800'}`}>
                            <div className="min-w-0">
                              <div className="flex items-center gap-2"><span className="ui-mono text-xs text-amber-400 font-bold">{v.id}</span>{idx === 0 && <span className="ui-mono text-[9px] bg-zinc-800 text-zinc-400 px-1.5 rounded">latest</span>}<span className="text-xs text-zinc-300 truncate">{v.label}</span></div>
                              <div className="ui-mono text-[10px] text-zinc-500">{v.ts}</div>
                            </div>
                            <div className="flex gap-1.5 shrink-0">
                              <button onClick={() => setDiffVersionId(diffVersionId === v.id ? null : v.id)}
                                className="px-2 py-1 ui-mono text-[10px] rounded bg-zinc-800 hover:bg-zinc-700 text-zinc-300 transition-colors flex items-center gap-1"><FileClock className="w-3 h-3" /> diff</button>
                              <button onClick={() => restoreVersion(v)}
                                className="px-2 py-1 ui-mono text-[10px] rounded bg-amber-400/10 hover:bg-amber-400/20 text-amber-300 border border-amber-400/25 transition-colors flex items-center gap-1"><RotateCcw className="w-3 h-3" /> restore</button>
                            </div>
                          </div>
                        ))}
                      </div>
                      <div className="bg-zinc-950 border border-zinc-800 rounded-lg p-3 min-h-[160px] overflow-x-auto">
                        {diff ? (
                          <pre className="ui-mono text-[11px] leading-relaxed">
                            <div className="text-zinc-500 mb-2">{diffVersionId} → current</div>
                            {diff.map((l, i) => (
                              <div key={i} className={l.type === 'add' ? 'text-emerald-400 bg-emerald-500/5' : l.type === 'del' ? 'text-rose-400 bg-rose-500/5' : 'text-zinc-500'}>
                                {l.type === 'add' ? '+ ' : l.type === 'del' ? '− ' : '  '}{l.text}
                              </div>
                            ))}
                          </pre>
                        ) : (
                          <div className="ui-mono text-xs text-zinc-600 italic text-center p-8">Click "diff" on any version to compare it against the current policy.</div>
                        )}
                      </div>
                    </div>
                  </Panel>
                </div>
              )}

              {/* AUDIT LOG */}
              <Panel className="p-6 space-y-4">
                <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                  <div className="flex items-center gap-2"><ScrollText className="w-4 h-4 text-amber-400" /><h3 className="ui-mono text-sm font-bold uppercase text-zinc-200">Identity audit log</h3></div>
                  <div className="flex items-center gap-2">
                    <div className="relative">
                      <Search className="w-3.5 h-3.5 text-zinc-500 absolute left-2.5 top-1/2 -translate-y-1/2" />
                      <input value={auditFilter} onChange={e => setAuditFilter(e.target.value)} placeholder="Filter events…"
                        className="bg-zinc-950 border border-zinc-800 rounded-lg pl-8 pr-3 py-1.5 ui-mono text-xs text-zinc-200 focus:border-amber-400 w-44" />
                    </div>
                    <button onClick={() => downloadAudit('csv')} className="flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-zinc-800 hover:bg-zinc-700 border border-zinc-700 ui-mono text-xs text-zinc-300 transition-colors"><Download className="w-3.5 h-3.5" /> CSV</button>
                    <button onClick={() => downloadAudit('json')} className="flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-zinc-800 hover:bg-zinc-700 border border-zinc-700 ui-mono text-xs text-zinc-300 transition-colors"><Download className="w-3.5 h-3.5" /> JSON</button>
                  </div>
                </div>
                <div className="overflow-x-auto">
                  <table className="w-full text-left text-xs ui-mono">
                    <thead><tr className="border-b border-zinc-800 text-zinc-500 text-[10px] uppercase">
                      <th className="py-2">Timestamp</th><th className="py-2">Node</th><th className="py-2">Event</th><th className="py-2">Status</th><th className="py-2">Context</th>
                    </tr></thead>
                    <tbody className="divide-y divide-zinc-800/60">
                      {filteredAudit.map((log, i) => (
                        <tr key={i} className="hover:bg-zinc-900/40">
                          <td className="py-2.5 text-zinc-500">{log.timestamp}</td>
                          <td className="py-2.5 text-amber-400 font-bold">{log.system}</td>
                          <td className="py-2.5 text-zinc-300">{log.event}</td>
                          <td className="py-2.5"><StatusPill status={log.status} /></td>
                          <td className="py-2.5 text-zinc-400 max-w-xs truncate">{log.detail}</td>
                        </tr>
                      ))}
                      {filteredAudit.length === 0 && (
                        <tr><td colSpan={5} className="py-6 text-center text-zinc-600 italic">No events match "{auditFilter}".</td></tr>
                      )}
                    </tbody>
                  </table>
                </div>
              </Panel>
            </div>
          )}

          {/* BRAIN CHAT */}
          {activeTab === 'brain' && (
            <div className="flex-1 flex flex-col lg:flex-row">
              <div className="flex-1 flex flex-col border-r border-zinc-800 h-[calc(100vh-180px)] md:h-[calc(100vh-110px)]">
                <div className="px-6 py-4 border-b border-zinc-800 bg-zinc-900/40 shrink-0">
                  <h2 className="ui-display text-base font-bold text-zinc-100">Semantic query room</h2>
                  <p className="text-xs text-zinc-500">Access-control gates enforced over retrieved chunks.</p>
                </div>
                <div className="flex-1 overflow-y-auto p-6 space-y-4">
                  {chatMessages.map(msg => (
                    <div key={msg.id} className={`flex flex-col max-w-3xl ${msg.role === 'user' ? 'ml-auto items-end' : 'mr-auto items-start'}`}>
                      <div className={`p-4 rounded-2xl text-sm leading-relaxed ${
                        msg.role === 'user' ? 'bg-amber-400 text-zinc-950 rounded-br-none font-medium'
                        : msg.role === 'system'
                          ? msg.content.startsWith('ACCESS DENIED') ? 'bg-rose-500/10 border border-rose-500/30 text-rose-300 rounded-bl-none' : 'bg-zinc-900 border border-zinc-800 text-zinc-400 italic rounded-bl-none'
                          : 'bg-zinc-900 border border-zinc-800 text-zinc-200 rounded-bl-none'
                      }`}>
                        <div className="whitespace-pre-line">{msg.content}</div>
                        {msg.sources?.length > 0 && (
                          <div className="mt-3 pt-2 border-t border-zinc-800 flex flex-wrap gap-1 items-center">
                            <span className="ui-mono text-[10px] text-zinc-500">sources:</span>
                            {msg.sources.map((s, i) => <span key={i} className="ui-mono text-[10px] bg-amber-400/10 text-amber-400 border border-amber-400/20 rounded px-1.5">{s}</span>)}
                          </div>
                        )}
                      </div>
                      <span className="ui-mono text-[10px] text-zinc-600 mt-1 px-1">{msg.role === 'user' ? 'You' : msg.role === 'system' ? 'Identity sentinel' : 'OmniBrain'}</span>
                    </div>
                  ))}
                  {chatMessages.length <= 1 && (
                    <div className="flex flex-wrap gap-2 pt-2">
                      {SUGGESTED_QUERIES.map((q, i) => (
                        <button key={i} onClick={() => handleSendMessage(q)} className="ui-mono text-[11px] bg-zinc-900 border border-zinc-800 hover:border-amber-400/40 text-zinc-400 hover:text-amber-300 rounded-full px-3 py-1.5 transition-colors">{q}</button>
                      ))}
                    </div>
                  )}
                  {isGenerating && (
                    <div className="flex items-start mr-auto max-w-3xl">
                      <div className="bg-zinc-900 border border-zinc-800 p-4 rounded-2xl rounded-bl-none flex items-center gap-3">
                        <div className="flex space-x-1.5">
                          {[0,150,300].map(d => <span key={d} className="h-2 w-2 bg-amber-400 rounded-full animate-bounce" style={{ animationDelay: `${d}ms` }} />)}
                        </div>
                        <span className="ui-mono text-xs text-zinc-500">Applying policy constraints & retrieving…</span>
                      </div>
                    </div>
                  )}
                  <div ref={messagesEndRef} />
                </div>
                <div className="p-4 border-t border-zinc-800 bg-zinc-900/30 shrink-0">
                  <form onSubmit={e => { e.preventDefault(); handleSendMessage(inputMessage); }} className="flex gap-2">
                    <input value={inputMessage} onChange={e => setInputMessage(e.target.value)}
                      placeholder="Ask about architecture, vector logic, or a specific document…"
                      className="flex-1 bg-zinc-950 border border-zinc-800 focus:border-amber-400 rounded-xl px-4 py-3 text-sm text-zinc-200 placeholder-zinc-600" />
                    <button type="submit" disabled={isGenerating || !inputMessage.trim()}
                      className="px-5 py-3 rounded-xl bg-amber-400 hover:bg-amber-300 disabled:opacity-50 text-zinc-950 font-bold text-sm transition-colors flex items-center gap-1.5">
                      <Send className="w-4 h-4" /> Retrieve
                    </button>
                  </form>
                  <p className="ui-mono text-[10px] text-zinc-600 mt-2 text-center flex items-center justify-center gap-1.5">
                    <span className="h-2 w-2 rounded-full bg-emerald-500 animate-pulse" />
                    claims [ {activeUserRoles.join(', ')} ] · lifecycle {userLifecycleStatus}
                  </p>
                </div>
              </div>
              <div className="w-full lg:w-80 p-6 bg-zinc-900/20 space-y-5 overflow-y-auto">
                <Panel className="p-4 space-y-3">
                  <Eyebrow>Federation context</Eyebrow>
                  <div className="space-y-1.5 text-xs ui-mono">
                    <div className="flex justify-between border-b border-zinc-800 pb-1.5"><span className="text-zinc-500">SSO</span><span className="text-amber-400">{activeDir}</span></div>
                    <div className="flex justify-between border-b border-zinc-800 pb-1.5"><span className="text-zinc-500">Governed by</span><span className="text-sky-400">{igaProvider}</span></div>
                    <div className="flex justify-between"><span className="text-zinc-500">Vault</span><span className={pamLeaseActive ? 'text-emerald-400' : 'text-rose-400'}>{pamProvider} {pamLeaseActive ? '(open)' : '(locked)'}</span></div>
                  </div>
                </Panel>
                <Panel className="p-4 space-y-2 bg-amber-400/5 border-amber-400/20">
                  <Eyebrow>Privileged checkout</Eyebrow>
                  <p className="text-xs text-zinc-400 leading-relaxed">Document deletes require a CyberArk lease. As ROLE_GUEST, queries are denied entirely — try the JML tab.</p>
                  <button onClick={() => { setActiveTab('security'); setSecuritySubTab('federation'); }}
                    className="w-full py-2 rounded-lg bg-amber-400 hover:bg-amber-300 text-zinc-950 text-xs font-bold ui-mono transition-colors">Open PAM safe</button>
                </Panel>
              </div>
            </div>
          )}

          {/* VAULT */}
          {activeTab === 'vault' && (
            <div className="p-6 max-w-7xl mx-auto w-full grid grid-cols-1 lg:grid-cols-3 gap-6 animate-fadeIn">
              <div className="lg:col-span-2 space-y-6">
                <div onDragOver={e => { e.preventDefault(); setIsDragging(true); }} onDragLeave={() => setIsDragging(false)} onDrop={handleDrop}
                  className={`border-2 border-dashed rounded-2xl p-8 text-center transition-colors ${isDragging ? 'border-amber-400 bg-amber-400/5' : 'border-zinc-800 bg-zinc-900/20 hover:border-zinc-700'}`}>
                  <Upload className="w-9 h-9 text-zinc-500 mx-auto mb-3" />
                  <h3 className="text-sm font-bold text-zinc-200">Ingest knowledge base assets</h3>
                  <p className="text-xs text-zinc-500 mt-1 mb-4">Drag files here, or use a sample. Parsed under the active directory security context.</p>
                  <div className="flex justify-center gap-3 ui-mono">
                    <button onClick={() => addNewMockDocument('custom_knowledge_base.txt', '148 KB')} className="px-4 py-2 rounded-lg bg-zinc-800 hover:bg-zinc-700 text-zinc-200 text-xs border border-zinc-700 transition-colors">+ TXT</button>
                    <button onClick={() => addNewMockDocument('marketing_analytics.pdf', '1.7 MB')} className="px-4 py-2 rounded-lg bg-amber-400 hover:bg-amber-300 text-zinc-950 text-xs font-bold transition-colors">+ PDF</button>
                  </div>
                </div>
                <div><h2 className="ui-display text-lg font-bold text-zinc-100">Document index</h2><p className="text-xs text-zinc-400">Enforcing {igaProvider} retention settings.</p></div>
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                  {documents.map(doc => (
                    <div key={doc.id} onClick={() => setSelectedDoc(doc)}
                      className={`p-4 rounded-2xl border transition-colors cursor-pointer flex flex-col justify-between ${selectedDoc?.id === doc.id ? 'bg-amber-400/5 border-amber-400/40' : 'bg-zinc-900/60 border-zinc-800 hover:border-zinc-700'}`}>
                      <div>
                        <div className="flex justify-between items-start gap-2 mb-3">
                          <div className="flex items-center gap-2.5 min-w-0">
                            <span className={`h-8 w-8 rounded-lg flex items-center justify-center shrink-0 ui-mono text-[10px] font-bold uppercase ${doc.name.endsWith('.pdf') ? 'bg-rose-500/10 text-rose-400' : 'bg-sky-500/10 text-sky-400'}`}>{doc.name.split('.').pop()}</span>
                            <div className="min-w-0"><h4 className="text-xs font-bold truncate text-zinc-200">{doc.name}</h4><p className="ui-mono text-[10px] text-zinc-500">{doc.size} · {doc.chunks} chunks</p></div>
                          </div>
                          <span className={`ui-mono text-[9px] px-2 py-0.5 rounded border ${doc.confidentiality === 'Restricted' ? 'bg-rose-500/10 text-rose-400 border-rose-500/20' : doc.confidentiality === 'Internal' ? 'bg-amber-500/10 text-amber-400 border-amber-500/20' : 'bg-emerald-500/10 text-emerald-400 border-emerald-500/20'}`}>{doc.confidentiality}</span>
                        </div>
                        <p className="text-xs text-zinc-400 leading-relaxed mb-3 line-clamp-2 h-8">{doc.summary}</p>
                      </div>
                      <div className="pt-2 border-t border-zinc-800 flex justify-between items-center ui-mono text-[10px]">
                        <span className="text-zinc-500 flex items-center gap-1">{doc.status === 'Indexing' ? <><Clock className="w-3 h-3 text-sky-400" /> indexing…</> : `${doc.retentionDays}d retention`}</span>
                        <button onClick={e => { e.stopPropagation(); handleDeleteDocument(doc.id, doc.name); }}
                          className="px-2.5 py-1 rounded bg-rose-500/10 hover:bg-rose-500/25 border border-rose-500/30 text-rose-300 flex items-center gap-1 transition-colors"><Trash2 className="w-3 h-3" /> Delete</button>
                      </div>
                    </div>
                  ))}
                </div>
              </div>
              <Panel className="p-6 space-y-6 h-fit">
                <div>
                  <Eyebrow>Inspecting node</Eyebrow>
                  {selectedDoc ? (
                    <div className="p-4 bg-zinc-950 rounded-xl border border-zinc-800 flex items-center gap-3 mt-2">
                      <span className="h-10 w-10 bg-amber-400 rounded-lg flex items-center justify-center text-zinc-950 font-bold ui-mono">{selectedDoc.name.substring(0,2).toUpperCase()}</span>
                      <div><h4 className="text-sm font-bold text-zinc-200 ui-mono">{selectedDoc.name}</h4><p className="ui-mono text-xs text-zinc-500">{selectedDoc.status}</p></div>
                    </div>
                  ) : <p className="text-xs text-zinc-500 mt-2">No document selected.</p>}
                </div>
                {selectedDoc && (
                  <>
                    <div><Eyebrow>Abstract</Eyebrow><p className="text-xs text-zinc-300 leading-relaxed bg-zinc-950 p-3 rounded-lg border border-zinc-800 mt-1">{selectedDoc.summary}</p></div>
                    <div><Eyebrow>Lifecycle metadata</Eyebrow>
                      <div className="p-3 bg-zinc-950 rounded-lg border border-zinc-800 space-y-2 text-xs ui-mono mt-1">
                        <div className="flex justify-between"><span className="text-zinc-500">Retention</span><span className="text-zinc-300 font-bold">{selectedDoc.retentionDays} days</span></div>
                        <div className="flex justify-between"><span className="text-zinc-500">Clearance</span><span className="text-amber-400 font-bold">{selectedDoc.confidentiality}</span></div>
                      </div>
                    </div>
                    <button onClick={() => { setActiveTab('brain'); handleSendMessage(`Summarize key aspects of ${selectedDoc.name}`); }}
                      className="w-full py-2.5 rounded-lg bg-amber-400 hover:bg-amber-300 text-zinc-950 font-bold text-xs ui-mono transition-colors">Query this document</button>
                  </>
                )}
              </Panel>
            </div>
          )}

          {/* ACCESS GRAPH */}
          {activeTab === 'graph' && (
            <div className="p-6 max-w-7xl mx-auto w-full space-y-6 animate-fadeIn">
              <div className="border-b border-zinc-800 pb-4 flex flex-col md:flex-row md:items-center justify-between gap-3">
                <div>
                  <Eyebrow>Entitlement topology</Eyebrow>
                  <h2 className="ui-display text-xl font-bold text-zinc-100 mt-1">Access graph</h2>
                  <p className="text-xs text-zinc-400">Identity → roles → scopes → resources. Lit paths reflect the live session; hover any node to trace its reach.</p>
                </div>
                <div className="flex flex-wrap gap-3 ui-mono text-[10px] text-zinc-400">
                  <span className="flex items-center gap-1.5"><span className="h-2.5 w-2.5 rounded-full bg-amber-400" /> held</span>
                  <span className="flex items-center gap-1.5"><span className="h-2.5 w-2.5 rounded-full bg-zinc-700" /> not held</span>
                  <span className="flex items-center gap-1.5"><span className="h-0.5 w-4 bg-amber-400 inline-block" /> active edge</span>
                </div>
              </div>

              <Panel className="p-2 overflow-x-auto">
                <svg viewBox={`0 0 ${GRAPH_W} 620`} role="img" aria-label={`Access graph. Identity holds roles ${activeUserRoles.join(', ')}, granting scopes ${heldScopes.join(', ') || 'none'}.`} className="w-full min-w-[760px]" onMouseLeave={() => setGraphHover(null)}>
                  {/* column headers */}
                  {['IDENTITY', 'ROLES', 'SCOPES', 'RESOURCES'].map((t, i) => (
                    <text key={t} x={COL_X[i]} y="28" textAnchor="middle" fill="#71717a" fontSize="11" fontFamily="'JetBrains Mono',monospace" letterSpacing="2">{t}</text>
                  ))}

                  {/* edges: identity → roles */}
                  {gRoles.map((role, ri) => {
                    const on = activeUserRoles.includes(role);
                    const hi = isHi('role', role);
                    return <line key={`ir-${role}`} x1={COL_X[0] + 24} y1="310" x2={COL_X[1] - 70} y2={rolesY[ri]}
                      stroke={hi ? '#fbbf24' : on ? '#fbbf2455' : '#27272a'} strokeWidth={hi ? 2 : 1} />;
                  })}
                  {/* edges: role → scope */}
                  {gRoles.map((role, ri) => (rolesCatalog.find(r => r.id === role)?.scopes || []).map(sc => {
                    const si = gScopes.indexOf(sc); if (si < 0) return null;
                    const on = activeUserRoles.includes(role);
                    const hi = (isHi('role', role) || isHi('scope', sc)) && (rolesCatalog.find(r => r.id === role)?.scopes || []).includes(sc);
                    return <line key={`rs-${role}-${sc}`} x1={COL_X[1] + 70} y1={rolesY[ri]} x2={COL_X[2] - 60} y2={scopesY[si]}
                      stroke={hi ? '#fbbf24' : on ? '#fbbf2433' : '#27272a'} strokeWidth={hi ? 2 : 1} />;
                  }))}
                  {/* edges: scope → resource */}
                  {scopeResEdges.map(([sc, res], i) => {
                    const si = gScopes.indexOf(sc), rj = gResources.indexOf(res); if (si < 0 || rj < 0) return null;
                    const held = heldScopes.includes(sc);
                    const hi = isHi('scope', sc) || isHi('resource', res);
                    return <line key={`sr-${i}`} x1={COL_X[2] + 60} y1={scopesY[si]} x2={COL_X[3] - 38} y2={resY[rj]}
                      stroke={hi ? '#34d399' : held ? '#34d39933' : '#27272a'} strokeWidth={hi ? 2 : 1} />;
                  })}

                  {/* identity node */}
                  <g onMouseEnter={() => setGraphHover(['identity', 'me'])} style={{ cursor: 'pointer' }}>
                    <circle cx={COL_X[0]} cy="310" r="24" fill="#1c1917" stroke="#fbbf24" strokeWidth="2" />
                    <text x={COL_X[0]} y="315" textAnchor="middle" fill="#fbbf24" fontSize="14" fontFamily="'JetBrains Mono',monospace">ME</text>
                    <text x={COL_X[0]} y="350" textAnchor="middle" fill="#a1a1aa" fontSize="9" fontFamily="'JetBrains Mono',monospace">msharsha565</text>
                  </g>

                  {/* role nodes */}
                  {gRoles.map((role, ri) => {
                    const on = activeUserRoles.includes(role);
                    const hi = isHi('role', role);
                    return (
                      <g key={role} onMouseEnter={() => setGraphHover(['role', role])} style={{ cursor: 'pointer' }}>
                        <rect x={COL_X[1] - 68} y={rolesY[ri] - 13} width="136" height="26" rx="6"
                          fill={on ? '#fbbf2415' : '#09090b'} stroke={hi ? '#fbbf24' : on ? '#fbbf2466' : '#27272a'} strokeWidth={hi ? 2 : 1} />
                        <text x={COL_X[1]} y={rolesY[ri] + 4} textAnchor="middle" fill={on ? '#fcd34d' : '#a1a1aa'} fontSize="9.5" fontFamily="'JetBrains Mono',monospace">{role.replace('ROLE_', '')}</text>
                      </g>
                    );
                  })}

                  {/* scope nodes */}
                  {gScopes.map((sc, si) => {
                    const held = heldScopes.includes(sc);
                    const hi = isHi('scope', sc);
                    return (
                      <g key={sc} onMouseEnter={() => setGraphHover(['scope', sc])} style={{ cursor: 'pointer' }}>
                        <circle cx={COL_X[2]} cy={scopesY[si]} r="7" fill={held ? '#fbbf24' : '#3f3f46'} stroke={hi ? '#fbbf24' : 'none'} strokeWidth="2" />
                        <text x={COL_X[2] + 14} y={scopesY[si] + 3.5} fill={held ? '#e4e4e7' : '#71717a'} fontSize="9.5" fontFamily="'JetBrains Mono',monospace">{sc}</text>
                      </g>
                    );
                  })}

                  {/* resource nodes */}
                  {gResources.map((res, rj) => {
                    const doc = documents.find(d => d.id === res);
                    const label = res === '*' ? '* (all)' : (doc ? doc.name : res);
                    const restricted = doc?.confidentiality === 'Restricted';
                    const hi = isHi('resource', res);
                    return (
                      <g key={res} onMouseEnter={() => setGraphHover(['resource', res])} style={{ cursor: 'pointer' }}>
                        <rect x={COL_X[3] - 36} y={resY[rj] - 12} width="78" height="24" rx="5"
                          fill="#09090b" stroke={hi ? '#34d399' : restricted ? '#fb718566' : '#27272a'} strokeWidth={hi ? 2 : 1} />
                        <text x={COL_X[3] + 3} y={resY[rj] + 3.5} textAnchor="middle" fill={restricted ? '#fda4af' : '#a1a1aa'} fontSize="8.5" fontFamily="'JetBrains Mono',monospace">{label.length > 11 ? label.slice(0, 10) + '…' : label}</text>
                      </g>
                    );
                  })}
                </svg>
              </Panel>

              <Panel className="p-4">
                <p className="ui-mono text-[11px] text-zinc-400">
                  {graphHover
                    ? <>Tracing <span className="text-amber-400">{graphHover[0]}: {graphHover[1]}</span>. Reachable paths are lit; everything else dims.</>
                    : <>Hover a role to see the scopes it grants, or a scope to see which resources it unlocks under the current policy. Change roles in the JML tab and the lit paths update live.</>}
                </p>
              </Panel>
            </div>
          )}

          {/* BACKEND */}
          {activeTab === 'backend' && (
            <div className="p-6 max-w-7xl mx-auto w-full space-y-6 animate-fadeIn">
              <div className="border-b border-zinc-800 pb-4">
                <h2 className="ui-display text-xl font-bold text-zinc-100">Spring Boot integration</h2>
                <p className="text-xs text-zinc-400">Webhook controller receiving real-time JML signals from SailPoint, Okta, or Saviynt.</p>
              </div>
              <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
                <Panel className="overflow-hidden flex flex-col">
                  <div className="p-4 bg-zinc-900 border-b border-zinc-800 flex items-center gap-2">
                    <span className="h-2.5 w-2.5 rounded-full bg-rose-400" /><span className="ui-mono text-xs font-bold text-zinc-200">IdentityWebhookController.java</span>
                  </div>
                  <pre className="flex-1 p-4 bg-zinc-950 ui-mono text-[11px] leading-relaxed text-zinc-400 overflow-x-auto">{`package com.omnibrain.backend.security;

import org.springframework.web.bind.annotation.*;
import org.springframework.http.ResponseEntity;

@RestController
@RequestMapping("/api/v1/identity/lifecycle")
public class IdentityWebhookController {

    private final IdentityDirectoryService directoryService;

    @PostMapping("/event")
    public ResponseEntity<String> handle(
        @RequestHeader("X-Identity-Signature") String sig,
        @RequestBody LifecycleEventDto event) {

      if (!directoryService.verifySignature(sig, event))
        return ResponseEntity.status(401).body("Invalid signature");

      switch (event.getEventType().toUpperCase()) {
        case "JOINER":
          directoryService.provisionBirthrights(event.getUserId());
          break;
        case "MOVER":
          directoryService.evaluateSodAndSwapClaims(
            event.getUserId(), event.getNewRole());
          break;
        case "LEAVER":
          directoryService.instantDeprovisionAndLock(event.getUserId());
          break;
        default:
          return ResponseEntity.badRequest().body("Unknown trigger");
      }
      return ResponseEntity.ok("Lifecycle synchronized");
    }
}`}</pre>
                </Panel>
                <Panel className="p-5 space-y-3 h-fit">
                  <h3 className="ui-mono text-xs font-bold uppercase text-zinc-300">pom.xml dependencies</h3>
                  <p className="text-xs text-zinc-400">Spring Security + OAuth2 resource server to validate tenant tokens.</p>
                  <pre className="p-3.5 bg-zinc-950 rounded-lg border border-zinc-800 ui-mono text-[11px] text-amber-400 overflow-x-auto">{`<dependency>
  <groupId>org.springframework.boot</groupId>
  <artifactId>spring-boot-starter-security</artifactId>
</dependency>
<dependency>
  <groupId>org.springframework.boot</groupId>
  <artifactId>spring-boot-starter-oauth2-resource-server</artifactId>
</dependency>`}</pre>
                </Panel>
              </div>
            </div>
          )}

        </main>
      </div>

      {/* COMMAND PALETTE */}
      {cmdOpen && (
        <div role="dialog" aria-modal="true" aria-label="Command palette" className="fixed inset-0 bg-zinc-950/70 backdrop-blur-sm flex items-start justify-center pt-24 p-4 z-50 animate-fadeIn" onClick={() => setCmdOpen(false)}>
          <div className="bg-zinc-900 border border-zinc-700 rounded-2xl w-full max-w-lg overflow-hidden shadow-2xl" onClick={e => e.stopPropagation()}>
            <div className="flex items-center gap-2 px-4 py-3 border-b border-zinc-800">
              <Command className="w-4 h-4 text-amber-400" />
              <input autoFocus value={cmdQuery} onChange={e => setCmdQuery(e.target.value)} placeholder="Jump to a tab or run an action…"
                className="flex-1 bg-transparent text-sm text-zinc-100 placeholder-zinc-600" />
              <span className="ui-mono text-[10px] text-zinc-600">esc</span>
            </div>
            <div className="max-h-80 overflow-y-auto p-2">
              {filteredCommands.length === 0 && <div className="p-4 text-center text-zinc-600 text-sm">No matching commands.</div>}
              {filteredCommands.map((c, i) => (
                <button key={i} onClick={() => { c.run(); setCmdOpen(false); setCmdQuery(''); }}
                  className="w-full flex items-center gap-3 px-3 py-2.5 rounded-lg text-left text-sm text-zinc-300 hover:bg-amber-400/10 hover:text-amber-300 transition-colors">
                  <c.icon className="w-4 h-4 text-zinc-500" />
                  <span>{c.label}</span>
                  <ChevronRight className="w-4 h-4 ml-auto text-zinc-700" />
                </button>
              ))}
            </div>
          </div>
        </div>
      )}

      {/* MODEL MODAL */}
      {showApiKeyModal && (
        <div role="dialog" aria-modal="true" aria-label="Model endpoint settings" className="fixed inset-0 bg-zinc-950/80 backdrop-blur-sm flex items-center justify-center p-4 z-50 animate-fadeIn">
          <Panel className="p-6 max-w-md w-full space-y-4 bg-zinc-900">
            <div className="flex justify-between items-start">
              <div><h3 className="ui-display text-base font-bold text-zinc-100">Model endpoint</h3><p className="text-xs text-zinc-400">Brain chat already runs on a built-in model — no key needed. A key is optional.</p></div>
              <button onClick={() => setShowApiKeyModal(false)} aria-label="Close settings" className="text-zinc-500 hover:text-zinc-300 text-lg">✕</button>
            </div>
            <div className="space-y-2">
              <label className="block ui-mono text-xs text-zinc-400">Optional API key</label>
              <input type="password" value={customApiKey} onChange={e => setCustomApiKey(e.target.value)} placeholder="sk-… or AIzaSy…"
                className="w-full bg-zinc-950 border border-zinc-800 rounded-lg px-4 py-2.5 text-sm text-zinc-200 ui-mono focus:border-amber-400" />
              <div className="p-3 bg-zinc-950 rounded-lg border border-zinc-800 flex justify-between items-center text-xs">
                <span className="text-zinc-400">Detected provider</span>
                <span className="ui-mono font-bold text-amber-400">{currentProvider}</span>
              </div>
              <p className="ui-mono text-[10px] text-zinc-600 leading-relaxed">Never paste a production key into a browser app — anything shipped client-side is publicly readable.</p>
            </div>
            <div className="flex justify-end gap-2 pt-2">
              {customApiKey && <button onClick={() => { setCustomApiKey(''); }} className="px-4 py-2 rounded-lg text-xs bg-rose-500/10 hover:bg-rose-500/25 border border-rose-500/30 text-rose-300 transition-colors">Clear</button>}
              <button onClick={() => setShowApiKeyModal(false)} className="px-5 py-2 rounded-lg text-xs bg-amber-400 hover:bg-amber-300 text-zinc-950 font-bold transition-colors">Done</button>
            </div>
          </Panel>
        </div>
      )}
    </div>
  );
}
