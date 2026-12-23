export const ENTRA_USERS_URL = "https://entra.microsoft.com/#view/Microsoft_AAD_UsersAndTenants/UserManagementMenuBlade/~/AllUsers/menuId/";
export const AZURE_USERS_URL = "https://portal.azure.com/#view/Microsoft_AAD_IAM/ActiveDirectoryMenuBlade/~/Users";

export function directoryPortal(url: string | undefined): string {
  if (url?.startsWith("https://entra.microsoft.com/")) return "Microsoft Entra";
  if (url?.startsWith("https://portal.azure.com/")) return "Microsoft Azure";
  return "";
}
