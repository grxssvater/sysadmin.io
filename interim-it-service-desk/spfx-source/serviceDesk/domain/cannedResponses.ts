export interface ICannedMacro {
  id: string;
  category: 'Verification' | 'ERP' | 'Banking' | 'Hardware' | 'Identity' | 'Software';
  title: string;
  template: string;
}

export interface IMacroContext {
  requesterName?: string;
  ticketRef?: string;
  agentName?: string;
}

export const CANNED_MACROS: ICannedMacro[] = [
  {
    id: 'confirm_fix',
    category: 'Verification',
    title: 'Awaiting Verification',
    template: 'Hi {requesterName}, we have implemented the resolution for this issue. Could you please test and confirm that everything is working as expected on your end?'
  },
  {
    id: 'netsuite_provisioned',
    category: 'ERP',
    title: 'NetSuite Role Ready',
    template: 'Hi {requesterName}, your requested role in Oracle NetSuite has been provisioned. Please log out of NetSuite, clear your browser session cache, and log back in to access your new permissions.'
  },
  {
    id: 'seabas_peerless',
    category: 'Banking',
    title: 'SeaBas Escalated to Peerless',
    template: 'Hi {requesterName}, this core banking incident has been escalated to Peerless Vendor Support under reference {ticketRef}. The engineering team is actively tracking resolution.'
  },
  {
    id: 'hardware_ready',
    category: 'Hardware',
    title: 'Equipment Ready for Collection',
    template: 'Hi {requesterName}, your approved equipment is configured and ready for collection at the IT Service Desk. Please bring your employee ID card when collecting.'
  },
  {
    id: 'entra_mfa_reset',
    category: 'Identity',
    title: 'Entra ID Password / MFA Reset',
    template: 'Hi {requesterName}, temporary credentials have been generated and sent to your registered line manager / alternate phone. Please log in to Microsoft 365 and configure your MFA.'
  },
  {
    id: 'licence_assigned',
    category: 'Software',
    title: 'Software Licence Allocated',
    template: 'Hi {requesterName}, your software licence has been assigned in the admin portal. The application is now ready for use.'
  }
];

export function interpolateMacro(template: string, context?: IMacroContext): string {
  if (!template) return '';
  const requester = (context?.requesterName || '').trim() || 'Requester';
  const nameMatch = requester.match(/^([^<@\s]+)/);
  const firstName = nameMatch ? nameMatch[1] : requester;

  const ticket = (context?.ticketRef || '').trim() || 'your ticket';
  const agent = (context?.agentName || '').trim() || 'IT Support';

  return template
    .replace(/\{requesterName\}/g, firstName)
    .replace(/\{ticketRef\}/g, ticket)
    .replace(/\{agentName\}/g, agent);
}
