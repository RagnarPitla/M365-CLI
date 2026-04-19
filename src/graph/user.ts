import { fetchOne } from "./client.js";
import type { GraphUser } from "../types/index.js";

export async function getMe(): Promise<GraphUser> {
  return fetchOne<GraphUser>("/me", "id,displayName,mail,userPrincipalName,jobTitle");
}
