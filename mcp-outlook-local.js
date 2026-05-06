/**
 * MCP Outlook Local Server (Windows-only, no Azure App Registration)
 *
 * This server exposes local Outlook (COM) capabilities to Claude Code via MCP over stdio.
 * It DOES NOT use Microsoft Graph or any Azure App Registration.
 *
 * Requirements (create a project folder and run):
 *   1) Node.js 18+
 *   2) npm init -y
 *   3) npm install @modelcontextprotocol/sdk winax
 *   4) Add to package.json: { "type": "module" }
 *   5) Save this file as mcp-outlook-local.js
 *
 * Configure Claude Desktop/Claude Code (settings > Tools > MCP):
 *   {
 *     "mcpServers": {
 *       "outlook-local": {
 *         "command": "node",
 *         "args": ["/ABSOLUTE/PATH/TO/mcp-outlook-local.js"],
 *         "env": {}
 *       }
 *     }
 *   }
 *
 * Exposed tools:
 *   - list_emails({ folder = "inbox"|"sent"|"drafts", top = 20, query? })
 *   - send_email({ to, subject, body, html = false, cc?, bcc?, attachments? = [] })
 *   - list_events({ start, end, top = 50 })  // ISO dates
 *   - create_event({ subject, start, end, location?, body?, requiredAttendees? = [] })
 *
 * Security:
 *   - Runs locally. Uses your already-authenticated Outlook profile via COM.
 *   - No external network calls. No tokens stored.
 *
 * Notes:
 *   - Windows-only (COM automation via winax).
 *   - Outlook must be installed and logged-in.
 */

import { Server } from "@modelcontextprotocol/sdk/server/index.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { CallToolRequestSchema, ListToolsRequestSchema } from "@modelcontextprotocol/sdk/types.js";
import * as fs from "fs";

// Variables globales
let winax;
let server;

// Outlook Default Folder IDs
const FOLDERS = {
  inbox: 6,
  sent: 5,
  drafts: 16,
  calendar: 9,
};

function getOutlookNamespace(profileName = null) {
  try {
    const outlookApp = new winax.Object("Outlook.Application");
    const mapi = outlookApp.GetNamespace("MAPI");
    
    // Si un profil spécifique est demandé, essayer de le sélectionner
    if (profileName) {
      try {
        // Logon avec un profil spécifique
        mapi.Logon(profileName);
      } catch (profileErr) {
        console.error(`[MCP Outlook] Attention: Impossible de sélectionner le profil '${profileName}', utilisation du profil par défaut`);
      }
    }
    
    return { outlookApp, mapi };
  } catch (err) {
    throw new Error(
      "Unable to access Outlook via COM. Ensure Outlook is installed and you have a configured profile.\n" +
        String(err)
    );
  }
}

function toStringSafe(v) {
  if (v === null || v === undefined) return "";
  return String(v);
}

function buildDateFilter(startISO, endISO, fieldName = "[Start]") {
  return { start: new Date(startISO), end: new Date(endISO) };
}

(async () => {
  try {
    // Vérifier si le mode debug est activé
    const debugMode = process.argv.includes('--debug');
    
    console.error("[MCP Outlook] Démarrage du serveur MCP...");
    if (debugMode) {
      console.error("[MCP Outlook] Mode DEBUG activé - outils de diagnostic disponibles");
    }

    // Lazy import pour winax
    try {
      const winaxModule = await import("winax");
      winax = winaxModule.default || winaxModule;
    } catch (e) {
      console.error(
        "[MCP Outlook] Missing dependency 'winax' ou plateforme non supportée. Run: npm install winax (Windows only)."
      );
      process.exit(1);
    }

    // Test COM rapide
    const outlookTest = new winax.Object("Outlook.Application");
    console.error("[MCP Outlook] COM Outlook accessible !");

    // Création du serveur MCP
    server = new Server(
      { name: "outlook-local", version: "0.1.0" },
      { capabilities: { tools: {} } }
    );

    // Handler pour lister les outils
    server.setRequestHandler(ListToolsRequestSchema, async () => {
      const baseTools = [
          {
            name: "list_emails",
            description: "List emails from a local Outlook folder. Supports inbox/sent/drafts with filtering options.",
            inputSchema: {
              type: "object",
              properties: {
                folder: {
                  type: "string",
                  enum: ["inbox", "sent", "drafts"],
                  default: "inbox",
                },
                top: { type: "number", minimum: 1, maximum: 200, default: 20 },
                query: {
                  type: "string",
                  description: "Optional substring filter applied to Subject or SenderName (case-insensitive)",
                },
                profile: {
                  type: "string",
                  description: "Outlook profile name (e.g., 'user@email.com'). If not specified, uses default profile.",
                },
                unreadOnly: {
                  type: "boolean",
                  description: "If true, returns only unread emails",
                  default: false,
                },
                fromSender: {
                  type: "string",
                  description: "Filter emails from specific sender (email address or name)",
                },
              },
              required: [],
            },
          },
          {
            name: "send_email",
            description: "Send an email using local Outlook. Supports text or HTML body and attachments.",
            inputSchema: {
              type: "object",
              properties: {
                to: { type: "string", description: "Comma/semicolon-separated recipients" },
                cc: { type: "string" },
                bcc: { type: "string" },
                subject: { type: "string" },
                body: { type: "string" },
                html: { type: "boolean", default: false },
                attachments: {
                  type: "array",
                  items: { type: "string" },
                  description: "Absolute file paths to attach",
                  default: [],
                },
                draft: {
                  type: "boolean",
                  description: "If true, save to Drafts instead of sending",
                  default: false,
                },
                profile: {
                  type: "string",
                  description: "Outlook profile name to send from. If not specified, uses default profile.",
                },
              },
              required: ["to", "subject"],
            },
          },
          {
            name: "list_events",
            description: "List calendar events in a date range from local Outlook.",
            inputSchema: {
              type: "object",
              properties: {
                start: { type: "string", description: "ISO date/time" },
                end: { type: "string", description: "ISO date/time" },
                top: { type: "number", minimum: 1, maximum: 500, default: 50 },
                profile: {
                  type: "string",
                  description: "Outlook profile name. If not specified, uses default profile.",
                },
              },
              required: ["start", "end"],
            },
          },
          {
            name: "create_event",
            description: "Create a calendar event/meeting in local Outlook. Use ISO datetimes.",
            inputSchema: {
              type: "object",
              properties: {
                subject: { type: "string" },
                start: { type: "string", description: "ISO date/time" },
                end: { type: "string", description: "ISO date/time" },
                location: { type: "string" },
                body: { type: "string" },
                requiredAttendees: {
                  type: "array",
                  items: { type: "string" },
                  description: "Email addresses",
                  default: [],
                },
                asMeeting: {
                  type: "boolean",
                  description: "If true, marks as a meeting with attendees",
                  default: true,
                },
                profile: {
                  type: "string",
                  description: "Outlook profile name. If not specified, uses default profile.",
                },
              },
              required: ["subject", "start", "end"],
            },
          },
        ];

      // Ajouter les outils de diagnostic si en mode debug
      if (debugMode) {
        baseTools.push(
        {
          name: "list_accounts",
          description: "List all Outlook accounts/stores configured",
          inputSchema: {
            type: "object",
            properties: {},
            required: [],
          },
        },
        {
          name: "list_folders",
          description: "List all folders in Outlook with unread count",
          inputSchema: {
            type: "object", 
            properties: {
              profile: {
                type: "string",
                description: "Outlook profile/account name (optional)"
              }
            },
            required: [],
          },
        },
        {
          name: "scan_unread_emails",
          description: "Scan all folders for unread emails",
            inputSchema: {
              type: "object",
              properties: {
                profile: {
                  type: "string",
                  description: "Outlook profile/account name (optional)"
                },
                maxResults: {
                  type: "number",
                  description: "Maximum number of unread emails to return",
                  default: 50
                }
              },
              required: [],
            },
          },
          {
            name: "list_emails_by_path",
            description: "List emails from a specific folder path",
            inputSchema: {
              type: "object",
              properties: {
                folderPath: {
                  type: "string",
                  description: "Full folder path (e.g., 'user@email.com/Boîte de réception')"
                },
                top: { 
                  type: "number", 
                  minimum: 1, 
                  maximum: 200, 
                  default: 20 
                },
                unreadOnly: {
                  type: "boolean",
                  description: "If true, returns only unread emails",
                  default: false
                },
                sortOrder: {
                  type: "string",
                  enum: ["newest_first", "oldest_first"],
                  description: "Sort order: 'newest_first' (default) or 'oldest_first'",
                  default: "newest_first"
                },
                profile: {
                  type: "string",
                  description: "Outlook profile/account name (optional)"
                }
              },
              required: ["folderPath"],
            },
          }
        );
      }

      return {
        tools: baseTools,
      };
    });

    // Handler pour appeler un outil
    server.setRequestHandler(CallToolRequestSchema, async (request) => {
      const { name, arguments: args } = request.params;
      
      if (name === "list_emails") {
        const { folder = "inbox", top = 20, query, profile, unreadOnly = false, fromSender } = args;
        const { mapi } = getOutlookNamespace(profile);
        const fId = FOLDERS[folder] ?? FOLDERS.inbox;
        const olFolder = mapi.GetDefaultFolder(fId);
        const items = olFolder.Items;

        // Sort by ReceivedTime desc if available
        try {
          items.Sort("[ReceivedTime]", true);
        } catch (_) {}

        const max = Math.min(Number(top) || 20, 200);
        const q = query ? String(query).toLowerCase() : null;
        const fromSenderFilter = fromSender ? String(fromSender).toLowerCase() : null;
        const results = [];

        // Items is 1-based in COM; after Sort("[ReceivedTime]", true) the
        // collection is in descending order (newest first), so iterate from 1
        // upwards. We scan up to max*10 items to leave room for filter misses
        // (unreadOnly / fromSender / query) without giving up too early.
        const count = items.Count;
        const limit = Math.min(count, Math.max(max * 10, max));
        for (let i = 1; i <= limit; i++) {
          if (results.length >= max) break;
          try {
            const mail = items.Item(i);
            // Filter by MessageClass to avoid meeting items here
            const cls = toStringSafe(mail.MessageClass);
            if (!cls.startsWith("IPM.Note")) continue;

            // Filtre emails non lus
            if (unreadOnly && mail.UnRead !== true) continue;

            const subject = toStringSafe(mail.Subject);
            const sender = toStringSafe(mail.SenderName || mail.Sender?.Name);
            const fromAddr = toStringSafe(mail.SenderEmailAddress || mail.Sender?.Address);
            const received = toStringSafe(mail.ReceivedTime);

            // Filtre par expéditeur spécifique
            if (fromSenderFilter) {
              const senderText = (sender + "\n" + fromAddr).toLowerCase();
              if (!senderText.includes(fromSenderFilter)) continue;
            }

            // Filtre par query générale
            if (q) {
              const hay = (subject + "\n" + sender + "\n" + fromAddr).toLowerCase();
              if (!hay.includes(q)) continue;
            }

            results.push({
              subject,
              sender,
              from: fromAddr,
              receivedTime: received,
              to: toStringSafe(mail.To),
              cc: toStringSafe(mail.CC),
              hasAttachments: Boolean(mail.Attachments?.Count > 0),
              entryId: toStringSafe(mail.EntryID),
              bodyPreview: toStringSafe(mail.Body).slice(0, 280),
              isUnread: Boolean(mail.UnRead),
            });
          } catch (_) {
            // skip any problematic items
          }
        }

        const profileInfo = profile ? ` (profil: ${profile})` : " (profil par défaut)";
        const filterInfo = [];
        if (unreadOnly) filterInfo.push("non lus uniquement");
        if (fromSender) filterInfo.push(`de: ${fromSender}`);
        if (query) filterInfo.push(`recherche: ${query}`);
        const filterText = filterInfo.length > 0 ? ` - Filtres: ${filterInfo.join(", ")}` : "";

        return {
          content: [
            {
              type: "text",
              text: JSON.stringify({ 
                folder: folder + profileInfo + filterText, 
                count: results.length, 
                items: results 
              }, null, 2),
            },
          ],
        };
      }
      
      if (name === "send_email") {
        const { to, cc, bcc, subject, body = "", html = false, attachments = [], draft = false, profile } = args;
        const { outlookApp } = getOutlookNamespace(profile);
        const mail = outlookApp.CreateItem(0); // olMailItem

        if (to) mail.To = to;
        if (cc) mail.CC = cc;
        if (bcc) mail.BCC = bcc;
        mail.Subject = subject ?? "";
        if (html) mail.HTMLBody = body ?? "";
        else mail.Body = body ?? "";

        if (attachments && Array.isArray(attachments)) {
          for (const p of attachments) {
            try {
              if (p && fs.existsSync(p)) mail.Attachments.Add(p);
            } catch (_) {}
          }
        }

        if (draft) {
          mail.Save();
          return { content: [{ type: "text", text: "Draft saved in Outlook." }] };
        } else {
          mail.Send();
          return { content: [{ type: "text", text: "Email sent via Outlook." }] };
        }
      }
      
      if (name === "list_events") {
        const { start, end, top = 50, profile } = args;
        const { mapi } = getOutlookNamespace(profile);
        const cal = mapi.GetDefaultFolder(FOLDERS.calendar);
        const items = cal.Items;

        // Important: For calendar, include recurrences and sort by start
        try {
          items.IncludeRecurrences = true;
          items.Sort("[Start]");
        } catch (_) {}

        const { start: s, end: e } = buildDateFilter(start, end, "[Start]");
        const max = Math.min(Number(top) || 50, 500);

        const results = [];
        const count = items.Count;
        for (let i = 1; i <= count; i++) {
          if (results.length >= max) break;
          try {
            const it = items.Item(i);
            const cls = toStringSafe(it.MessageClass);
            if (!cls.startsWith("IPM.Appointment")) continue;

            const st = new Date(toStringSafe(it.Start));
            const en = new Date(toStringSafe(it.End));
            if (isNaN(st) || isNaN(en)) continue;
            if (st < s || st > e) continue;

            results.push({
              subject: toStringSafe(it.Subject),
              start: st.toISOString(),
              end: en.toISOString(),
              location: toStringSafe(it.Location),
              organizer: toStringSafe(it.Organizer),
              requiredAttendees: toStringSafe(it.RequiredAttendees),
              entryId: toStringSafe(it.EntryID),
            });
          } catch (_) {}
        }

        return {
          content: [
            {
              type: "text",
              text: JSON.stringify({ start, end, count: results.length, items: results }, null, 2),
            },
          ],
        };
      }
      
      if (name === "create_event") {
        const { subject, start, end, location = "", body = "", requiredAttendees = [], asMeeting = true, profile } = args;
        const { outlookApp } = getOutlookNamespace(profile);
        const appt = outlookApp.CreateItem(1); // olAppointmentItem

        appt.Subject = subject;
        appt.Start = new Date(start);
        appt.End = new Date(end);
        appt.Location = location;
        appt.Body = body;

        if (asMeeting && requiredAttendees && requiredAttendees.length > 0) {
          for (const addr of requiredAttendees) {
            try {
              const rec = appt.Recipients.Add(addr);
              rec.Type = 1; // Required
            } catch (_) {}
          }
          appt.MeetingStatus = 1; // olMeeting
        }

        appt.Save();
        if (asMeeting && requiredAttendees.length > 0) {
          appt.Send();
          return { content: [{ type: "text", text: "Meeting created and invitations sent." }] };
        } else {
          return { content: [{ type: "text", text: "Appointment created in calendar." }] };
        }
      }
      
      // Outils de diagnostic (mode debug uniquement)
      if (debugMode) {
        if (name === "list_accounts") {
          try {
            const { mapi } = getOutlookNamespace();
            const stores = mapi.Stores;
            const accounts = [];
            
            const count = stores.Count;
            for (let i = 1; i <= count; i++) {
              try {
                const store = stores.Item(i);
                accounts.push({
                  displayName: toStringSafe(store.DisplayName),
                  filePath: toStringSafe(store.FilePath),
                  storeId: toStringSafe(store.StoreID),
                  isOpen: Boolean(store.IsOpen),
                  exchangeStoreType: store.ExchangeStoreType || 0
                });
              } catch (e) {
                console.error(`[DEBUG] Erreur store ${i}:`, e.message);
              }
            }

            return {
              content: [{ 
                type: "text", 
                text: JSON.stringify({ accounts, count: accounts.length }, null, 2) 
              }]
            };
          } catch (err) {
            return {
              content: [{ 
                type: "text", 
                text: `Erreur lors de la récupération des comptes: ${err.message}` 
              }]
            };
          }
        }

        if (name === "list_folders") {
          try {
            const { profile } = args;
            const { mapi } = getOutlookNamespace(profile);
            
            // Fonction récursive pour lister tous les dossiers
            function getFoldersRecursively(parentFolder, path = "") {
              const folders = [];
              try {
                const subFolders = parentFolder.Folders;
                const count = subFolders.Count;
                
                for (let i = 1; i <= count; i++) {
                  try {
                    const folder = subFolders.Item(i);
                    const folderName = toStringSafe(folder.Name);
                    const fullPath = path ? `${path}/${folderName}` : folderName;
                    const itemCount = folder.Items?.Count || 0;
                    const unreadCount = folder.UnReadItemCount || 0;
                    
                    folders.push({
                      name: folderName,
                      path: fullPath,
                      totalItems: itemCount,
                      unreadItems: unreadCount,
                      defaultItemType: folder.DefaultItemType || 0,
                      entryId: toStringSafe(folder.EntryID)
                    });
                    
                    // Récursion pour les sous-dossiers
                    const subSubFolders = getFoldersRecursively(folder, fullPath);
                    folders.push(...subSubFolders);
                    
                  } catch (e) {
                    console.error(`[DEBUG] Erreur folder ${i}:`, e.message);
                  }
                }
              } catch (e) {
                console.error(`[DEBUG] Erreur lors du parcours des dossiers:`, e.message);
              }
              return folders;
            }
            
            // Commencer par le dossier racine de chaque store
            const allFolders = [];
            const stores = mapi.Stores;
            const storeCount = stores.Count;
            
            for (let s = 1; s <= storeCount; s++) {
              try {
                const store = stores.Item(s);
                const storeName = toStringSafe(store.DisplayName);
                const rootFolder = store.GetRootFolder();
                
                const storeFolders = getFoldersRecursively(rootFolder, storeName);
                allFolders.push(...storeFolders);
              } catch (e) {
                console.error(`[DEBUG] Erreur store ${s}:`, e.message);
              }
            }

            return {
              content: [{ 
                type: "text", 
                text: JSON.stringify({ 
                  folders: allFolders, 
                  totalFolders: allFolders.length,
                  foldersWithUnread: allFolders.filter(f => f.unreadItems > 0)
                }, null, 2) 
              }]
            };
          } catch (err) {
            return {
              content: [{ 
                type: "text", 
                text: `Erreur lors de la récupération des dossiers: ${err.message}` 
              }]
            };
          }
        }

        if (name === "scan_unread_emails") {
          try {
            const { profile, maxResults = 50 } = args;
            const { mapi } = getOutlookNamespace(profile);
            
            const unreadEmails = [];
            const stores = mapi.Stores;
            const storeCount = stores.Count;
            
            for (let s = 1; s <= storeCount && unreadEmails.length < maxResults; s++) {
              try {
                const store = stores.Item(s);
                const storeName = toStringSafe(store.DisplayName);
                
                // Fonction récursive pour scanner les dossiers
                function scanFolderForUnread(folder, folderPath) {
                  try {
                    const items = folder.Items;
                    const itemCount = items.Count;
                    
                    // Parcourir les items du dossier
                    for (let i = itemCount; i >= 1 && unreadEmails.length < maxResults; i--) {
                      try {
                        const item = items.Item(i);
                        if (item.UnRead === true) {
                          unreadEmails.push({
                            subject: toStringSafe(item.Subject),
                            sender: toStringSafe(item.SenderName || item.Sender?.Name),
                            from: toStringSafe(item.SenderEmailAddress || item.Sender?.Address),
                            receivedTime: toStringSafe(item.ReceivedTime),
                            folder: folderPath,
                            store: storeName,
                            bodyPreview: toStringSafe(item.Body).slice(0, 150),
                            hasAttachments: Boolean(item.Attachments?.Count > 0)
                          });
                        }
                      } catch (e) {
                        // Skip problematic items
                      }
                    }
                    
                    // Parcourir les sous-dossiers
                    const subFolders = folder.Folders;
                    const subCount = subFolders.Count;
                    for (let j = 1; j <= subCount && unreadEmails.length < maxResults; j++) {
                      try {
                        const subFolder = subFolders.Item(j);
                        const subFolderName = toStringSafe(subFolder.Name);
                        scanFolderForUnread(subFolder, `${folderPath}/${subFolderName}`);
                      } catch (e) {
                        // Skip problematic subfolders
                      }
                    }
                  } catch (e) {
                    console.error(`[DEBUG] Erreur scan folder ${folderPath}:`, e.message);
                  }
                }
                
                const rootFolder = store.GetRootFolder();
                scanFolderForUnread(rootFolder, storeName);
                
              } catch (e) {
                console.error(`[DEBUG] Erreur scan store ${s}:`, e.message);
              }
            }

            return {
              content: [{ 
                type: "text", 
                text: JSON.stringify({ 
                  unreadEmails,
                  count: unreadEmails.length,
                  profileUsed: profile || "profil par défaut"
                }, null, 2) 
              }]
            };
          } catch (err) {
            return {
              content: [{ 
                type: "text", 
                text: `Erreur lors du scan des emails non lus: ${err.message}` 
              }]
            };
          }
        }

        if (name === "list_emails_by_path") {
          try {
            const { folderPath, top = 20, unreadOnly = false, sortOrder = "newest_first", profile } = args;
            const { mapi } = getOutlookNamespace(profile);
            
            // Fonction pour trouver un dossier par son chemin complet
            function findFolderByPath(targetPath) {
              const stores = mapi.Stores;
              const storeCount = stores.Count;
              
              for (let s = 1; s <= storeCount; s++) {
                try {
                  const store = stores.Item(s);
                  const storeName = toStringSafe(store.DisplayName);
                  const rootFolder = store.GetRootFolder();
                  
                  // Si le chemin commence par ce store
                  if (targetPath.startsWith(storeName)) {
                    const remainingPath = targetPath.slice(storeName.length);
                    if (remainingPath === "" || remainingPath === "/") {
                      return rootFolder;
                    }
                    
                    // Naviguer dans l'arborescence
                    const pathParts = remainingPath.split('/').filter(part => part.length > 0);
                    let currentFolder = rootFolder;
                    
                    for (const part of pathParts) {
                      const subFolders = currentFolder.Folders;
                      const subCount = subFolders.Count;
                      let found = false;
                      
                      for (let f = 1; f <= subCount; f++) {
                        try {
                          const subFolder = subFolders.Item(f);
                          if (toStringSafe(subFolder.Name) === part) {
                            currentFolder = subFolder;
                            found = true;
                            break;
                          }
                        } catch (e) {
                          // Skip problematic folders
                        }
                      }
                      
                      if (!found) {
                        return null; // Folder not found
                      }
                    }
                    
                    return currentFolder;
                  }
                } catch (e) {
                  console.error(`[DEBUG] Erreur store ${s}:`, e.message);
                }
              }
              return null;
            }
            
            const targetFolder = findFolderByPath(folderPath);
            if (!targetFolder) {
              return {
                content: [{ 
                  type: "text", 
                  text: `Dossier non trouvé: ${folderPath}` 
                }]
              };
            }
            
            const items = targetFolder.Items;
            const max = Math.min(Number(top) || 20, 200);
            const results = [];
            
            // Sort by ReceivedTime based on sortOrder parameter
            try {
              const descending = sortOrder === "newest_first";
              items.Sort("[ReceivedTime]", descending);
            } catch (_) {}
            
            // Items is 1-based in COM
            const count = items.Count;
            
            let startIndex, endIndex, increment;
            startIndex = 1;
            endIndex = Math.min(count, max * 5);
            increment = 1;
            
            for (let i = startIndex; (increment > 0 ? i <= endIndex : i >= endIndex); i += increment) {
              if (results.length >= max) break;
              try {
                const mail = items.Item(i);
                // Filter by MessageClass to avoid meeting items
                const cls = toStringSafe(mail.MessageClass);
                if (!cls.startsWith("IPM.Note")) continue;

                // Filter unread emails
                if (unreadOnly && mail.UnRead !== true) continue;

                const subject = toStringSafe(mail.Subject);
                const sender = toStringSafe(mail.SenderName || mail.Sender?.Name);
                const fromAddr = toStringSafe(mail.SenderEmailAddress || mail.Sender?.Address);
                const received = toStringSafe(mail.ReceivedTime);

                results.push({
                  subject,
                  sender,
                  from: fromAddr,
                  receivedTime: received,
                  to: toStringSafe(mail.To),
                  cc: toStringSafe(mail.CC),
                  hasAttachments: Boolean(mail.Attachments?.Count > 0),
                  entryId: toStringSafe(mail.EntryID),
                  bodyPreview: toStringSafe(mail.Body).slice(0, 280),
                  isUnread: Boolean(mail.UnRead),
                });
              } catch (_) {
                // skip any problematic items
              }
            }

            const filterInfo = [];
            if (unreadOnly) filterInfo.push("non lus uniquement");
            const filterText = filterInfo.length > 0 ? ` - Filtres: ${filterInfo.join(", ")}` : "";

            return {
              content: [
                {
                  type: "text",
                  text: JSON.stringify({ 
                    folder: folderPath + filterText, 
                    count: results.length, 
                    items: results 
                  }, null, 2),
                },
              ],
            };
          } catch (err) {
            return {
              content: [{ 
                type: "text", 
                text: `Erreur lors de la récupération des emails par chemin: ${err.message}` 
              }]
            };
          }
        }
      }
      
      throw new Error(`Unknown tool: ${name}`);
    });

    // Start MCP over stdio
    const transport = new StdioServerTransport();
    await server.connect(transport);

    console.error("[MCP Outlook] Server is running over stdio (local, COM-based). Ready.");

  } catch (err) {
    console.error("[MCP Outlook] ERREUR:", err);
  }
})();
