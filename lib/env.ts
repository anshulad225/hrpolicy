// Type-safe env accessor — validated at runtime inside request handlers via Zod where needed.
// Not validated at module-load time to avoid build-time failures in Next.js.
export const env = {
  NEXTAUTH_SECRET: process.env.NEXTAUTH_SECRET as string,
  AZURE_AD_CLIENT_ID: process.env.AZURE_AD_CLIENT_ID as string,
  AZURE_AD_CLIENT_SECRET: process.env.AZURE_AD_CLIENT_SECRET as string,
  AZURE_AD_TENANT_ID: process.env.AZURE_AD_TENANT_ID as string,
  SHAREPOINT_SITE_ID: process.env.SHAREPOINT_SITE_ID as string,
  SHAREPOINT_DRIVE_ID: process.env.SHAREPOINT_DRIVE_ID as string,
  SHAREPOINT_FOLDER_ID: process.env.SHAREPOINT_FOLDER_ID as string,
  NEXT_PUBLIC_SUPABASE_URL: process.env.NEXT_PUBLIC_SUPABASE_URL as string,
  NEXT_PUBLIC_SUPABASE_ANON_KEY: process.env.NEXT_PUBLIC_SUPABASE_ANON_KEY as string,
  SUPABASE_SERVICE_ROLE_KEY: process.env.SUPABASE_SERVICE_ROLE_KEY as string,
  ORG_DOMAIN: process.env.ORG_DOMAIN as string,
  DEFAULT_ORG_ID: process.env.DEFAULT_ORG_ID as string,
};
