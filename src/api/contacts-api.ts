/**
 * Contacts API operations via Microsoft Graph.
 */

import { graphRequest } from './graph-client.js';
import { type Result, ok, err } from '../types/result.js';

export interface ContactSummary {
  entry_id: string;
  name: string;
  email: string;
  job_title?: string;
  department?: string;
  company_name?: string;
  mobile_phone?: string;
}

export async function searchContacts(options: {
  query: string;
  limit?: number;
}): Promise<Result<ContactSummary[]>> {
  const limit = Math.min(options.limit ?? 20, 100);
  const params = new URLSearchParams();
  params.set('$top', String(limit));
  params.set('$search', `"${options.query}"`);
  params.set('$select', 'id,displayName,emailAddresses,jobTitle,department,companyName,mobilePhone');

  const res = await graphRequest<any>(`/me/contacts?${params.toString()}`);
  if (!res.ok) {
    // Fallback to /me/people if /me/contacts returns error
    const peopleRes = await graphRequest<any>(`/me/people?$search="${encodeURIComponent(options.query)}"&$top=${limit}`);
    if (peopleRes.ok) {
      const people = (peopleRes.value.value || []).map((p: any) => ({
        entry_id: p.id,
        name: p.displayName || '',
        email: p.scoredEmailAddresses?.[0]?.address || '',
        job_title: p.jobTitle || '',
        department: p.department || '',
        company_name: p.companyName || '',
      }));
      return ok(people);
    }
    return res;
  }

  const contacts = (res.value.value || []).map((c: any) => ({
    entry_id: c.id,
    name: c.displayName || '',
    email: c.emailAddresses?.[0]?.address || '',
    job_title: c.jobTitle || '',
    department: c.department || '',
    company_name: c.companyName || '',
    mobile_phone: c.mobilePhone || '',
  }));

  return ok(contacts);
}

export async function getContactDetails(options: { entryId: string }): Promise<Result<ContactSummary>> {
  const res = await graphRequest<any>(`/me/contacts/${encodeURIComponent(options.entryId)}`);
  if (!res.ok) {
    const peopleRes = await graphRequest<any>(`/me/people/${encodeURIComponent(options.entryId)}`);
    if (peopleRes.ok) {
      const p = peopleRes.value;
      return ok({
        entry_id: p.id,
        name: p.displayName || '',
        email: p.scoredEmailAddresses?.[0]?.address || '',
        job_title: p.jobTitle || '',
        department: p.department || '',
        company_name: p.companyName || '',
      });
    }
    return res;
  }

  const c = res.value;
  return ok({
    entry_id: c.id,
    name: c.displayName || '',
    email: c.emailAddresses?.[0]?.address || '',
    job_title: c.jobTitle || '',
    department: c.department || '',
    company_name: c.companyName || '',
    mobile_phone: c.mobilePhone || '',
  });
}
