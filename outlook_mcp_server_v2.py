import datetime
import calendar
import os
import win32com.client
from typing import List, Optional, Dict, Any
from mcp.server.fastmcp import FastMCP, Context

# Constants
MAX_DAYS = 365
# Email cache for storing retrieved emails by number
email_cache = {}

# Server transport configuration (supports Streamable HTTP)
MCP_TRANSPORT = os.getenv("MCP_TRANSPORT", "streamablehttp").lower()
MCP_HTTP_HOST = os.getenv("MCP_HTTP_HOST", "127.0.0.1")
MCP_HTTP_PORT = int(os.getenv("MCP_HTTP_PORT", "8050"))
MCP_HTTP_PATH = os.getenv("MCP_HTTP_PATH", "/mcp")

# Initialize FastMCP server (HTTP params passed via constructor)
mcp = FastMCP(
    "outlook-assistant",
    host=MCP_HTTP_HOST,
    port=MCP_HTTP_PORT,
    streamable_http_path=MCP_HTTP_PATH,
)

# Helper functions
def connect_to_outlook():
    """Connect to Outlook application using COM"""
    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
        namespace = outlook.GetNamespace("MAPI")
        return outlook, namespace
    except Exception as e:
        raise Exception(f"Failed to connect to Outlook: {str(e)}")

def get_folder_by_name(namespace, folder_name: str):
    """Get a specific Outlook folder by name"""
    try:
        # First check inbox subfolder
        inbox = namespace.GetDefaultFolder(6)  # 6 is the index for inbox folder
        
        # Check inbox subfolders first (most common)
        for folder in inbox.Folders:
            if folder.Name.lower() == folder_name.lower():
                return folder
                
        # Then check all folders at root level
        for folder in namespace.Folders:
            if folder.Name.lower() == folder_name.lower():
                return folder
            
            # Also check subfolders
            for subfolder in folder.Folders:
                if subfolder.Name.lower() == folder_name.lower():
                    return subfolder
                    
        # If not found
        return None
    except Exception as e:
        raise Exception(f"Failed to access folder {folder_name}: {str(e)}")

def format_email(mail_item) -> Dict[str, Any]:
    """Format an Outlook mail item into a structured dictionary"""
    try:
        # Extract recipients
        recipients = []
        if mail_item.Recipients:
            for i in range(1, mail_item.Recipients.Count + 1):
                recipient = mail_item.Recipients(i)
                try:
                    recipients.append(f"{recipient.Name} <{recipient.Address}>")
                except:
                    recipients.append(f"{recipient.Name}")
        
        # Format the email data
        email_data = {
            "id": mail_item.EntryID,
            "conversation_id": mail_item.ConversationID if hasattr(mail_item, 'ConversationID') else None,
            "subject": mail_item.Subject,
            "sender": mail_item.SenderName,
            "sender_email": mail_item.SenderEmailAddress,
            "received_time": mail_item.ReceivedTime.strftime("%Y-%m-%d %H:%M:%S") if mail_item.ReceivedTime else None,
            "recipients": recipients,
            "body": mail_item.Body,
            "has_attachments": mail_item.Attachments.Count > 0,
            "attachment_count": mail_item.Attachments.Count if hasattr(mail_item, 'Attachments') else 0,
            "unread": mail_item.UnRead if hasattr(mail_item, 'UnRead') else False,
            "importance": mail_item.Importance if hasattr(mail_item, 'Importance') else 1,
            "categories": mail_item.Categories if hasattr(mail_item, 'Categories') else ""
        }
        return email_data
    except Exception as e:
        raise Exception(f"Failed to format email: {str(e)}")

def clear_email_cache():
    """Clear the email cache"""
    global email_cache
    email_cache = {}

def _parse_date_input(date_str: str) -> Optional[datetime.datetime]:
    """Parse a date string in formats YYYY-MM or YYYY-MM-DD into a datetime at 00:00."""
    if not date_str:
        return None
    date_str = date_str.strip()
    try:
        if len(date_str) == 7:
            # YYYY-MM (month granularity)
            dt = datetime.datetime.strptime(date_str, "%Y-%m")
            return datetime.datetime(dt.year, dt.month, 1, 0, 0, 0)
        # Default: YYYY-MM-DD
        dt = datetime.datetime.strptime(date_str, "%Y-%m-%d")
        return datetime.datetime(dt.year, dt.month, dt.day, 0, 0, 0)
    except Exception:
        return None

def _end_of_month(dt: datetime.datetime) -> datetime.datetime:
    """Return the last moment (23:59:59.999999) of the month for the given datetime."""
    last_day = calendar.monthrange(dt.year, dt.month)[1]
    return datetime.datetime(dt.year, dt.month, last_day, 23, 59, 59, 999999)

def parse_date_range_inputs(
    start_date_str: Optional[str], end_date_str: Optional[str]
) -> (Optional[datetime.datetime], Optional[datetime.datetime], Optional[str]):
    """Convert user-provided date strings to a datetime range.

    Supports:
    - YYYY-MM (interpreted as the whole month)
    - YYYY-MM-DD (the specific day)

    Returns:
        (start_dt, end_dt, human_label)
    """
    start_dt = _parse_date_input(start_date_str) if start_date_str else None
    end_dt = _parse_date_input(end_date_str) if end_date_str else None

    # If only month provided (YYYY-MM), infer end of that month
    if start_date_str and not end_date_str and len(start_date_str.strip()) == 7 and start_dt:
        end_dt = _end_of_month(start_dt)

    if end_date_str and not start_date_str and len(end_date_str.strip()) == 7 and end_dt:
        start_dt = datetime.datetime(end_dt.year, end_dt.month, 1, 0, 0, 0)

    # If both not None and in wrong order, swap
    if start_dt and end_dt and start_dt > end_dt:
        start_dt, end_dt = end_dt, start_dt

    label = None
    if start_dt and end_dt:
        label = f"from {start_dt.strftime('%Y-%m-%d')} to {end_dt.strftime('%Y-%m-%d')}"
    elif start_dt:
        label = f"since {start_dt.strftime('%Y-%m-%d')}"
    elif end_dt:
        label = f"up to {end_dt.strftime('%Y-%m-%d')}"

    return start_dt, end_dt, label

def get_emails_from_folder(
    folder,
    days: int,
    search_term: Optional[str] = None,
    start_date: Optional[datetime.datetime] = None,
    end_date: Optional[datetime.datetime] = None,
):
    """Get emails from a folder with optional search and date-range filters

    Args:
        folder: Outlook folder COM object
        days: Fallback number of days to look back if no date range provided
        search_term: Optional text to search for
        start_date: Optional start datetime (inclusive)
        end_date: Optional end datetime (inclusive)
    """
    emails_list = []
    
    # Calculate the date threshold
    now = datetime.datetime.now()
    threshold_date = now - datetime.timedelta(days=days)

    # Normalize end_date to be exclusive upper-bound for simpler comparison
    end_exclusive: Optional[datetime.datetime] = None
    if end_date is not None:
        # If time component is midnight, include the entire day by moving to next day start
        if (
            end_date.hour == 0
            and end_date.minute == 0
            and end_date.second == 0
            and end_date.microsecond == 0
        ):
            end_exclusive = end_date + datetime.timedelta(days=1)
        else:
            # Use a small delta to make inclusive check simpler
            end_exclusive = end_date + datetime.timedelta(microseconds=1)
    
    try:
        # Set up filtering
        folder_items = folder.Items
        folder_items.Sort("[ReceivedTime]", True)  # Sort by received time, newest first
        
        # If we have a search term, apply it
        if search_term:
            # Handle OR operators in search term
            search_terms = [term.strip() for term in search_term.split(" OR ")]
            
            # Try to create a filter for subject, sender name or body
            try:
                # Build SQL filter with OR conditions for each search term
                sql_conditions = []
                for term in search_terms:
                    sql_conditions.append(f"\"urn:schemas:httpmail:subject\" LIKE '%{term}%'")
                    sql_conditions.append(f"\"urn:schemas:httpmail:fromname\" LIKE '%{term}%'")
                    sql_conditions.append(f"\"urn:schemas:httpmail:textdescription\" LIKE '%{term}%'")
                
                filter_term = f"@SQL=" + " OR ".join(sql_conditions)
                folder_items = folder_items.Restrict(filter_term)
            except:
                # If filtering fails, we'll do manual filtering later
                pass
        
        # Process emails
        count = 0
        for item in folder_items:
            try:
                if hasattr(item, 'ReceivedTime') and item.ReceivedTime:
                    # Convert to naive datetime for comparison
                    received_time = item.ReceivedTime.replace(tzinfo=None)
                    
                    # Date-range filtering
                    if start_date is not None and received_time < start_date:
                        continue

                    if end_exclusive is not None and received_time >= end_exclusive:
                        continue

                    # Fallback threshold when no explicit start_date provided
                    if start_date is None and received_time < threshold_date:
                        continue
                    
                    # Manual search filter if needed
                    if search_term and folder_items == folder.Items:  # If we didn't apply filter earlier
                        # Handle OR operators in search term for manual filtering
                        search_terms = [term.strip().lower() for term in search_term.split(" OR ")]
                        
                        # Check if any of the search terms match
                        found_match = False
                        for term in search_terms:
                            if (term in item.Subject.lower() or 
                                term in item.SenderName.lower() or 
                                term in item.Body.lower()):
                                found_match = True
                                break
                        
                        if not found_match:
                            continue
                    
                    # Format and add the email
                    email_data = format_email(item)
                    emails_list.append(email_data)
                    count += 1
            except Exception as e:
                print(f"Warning: Error processing email: {str(e)}")
                continue
                
    except Exception as e:
        print(f"Error retrieving emails: {str(e)}")
        
    return emails_list

# MCP Tools
@mcp.tool()
def list_folders() -> str:
    """
    List all available mail folders in Outlook
    
    Returns:
        A list of available mail folders
    """
    try:
        # Connect to Outlook
        _, namespace = connect_to_outlook()
        
        result = "Available mail folders:\n\n"
        
        # List all root folders and their subfolders
        for folder in namespace.Folders:
            result += f"- {folder.Name}\n"
            
            # List subfolders
            for subfolder in folder.Folders:
                result += f"  - {subfolder.Name}\n"
                
                # List subfolders (one more level)
                try:
                    for subsubfolder in subfolder.Folders:
                        result += f"    - {subsubfolder.Name}\n"
                except:
                    pass
        
        return result
    except Exception as e:
        return f"Error listing mail folders: {str(e)}"

@mcp.tool()
def list_recent_emails(
    days: int = 7,
    folder_name: Optional[str] = None,
    start_date: Optional[str] = None,
    end_date: Optional[str] = None,
) -> str:
    """
    List email titles from the specified number of days or a date range
    
    Args:
        days: Number of days to look back for emails (max 365). Ignored if date range provided.
        folder_name: Name of the folder to check (if not specified, checks the Inbox)
        start_date: Start date (YYYY-MM or YYYY-MM-DD)
        end_date: End date (YYYY-MM or YYYY-MM-DD)
        
    Returns:
        Numbered list of email titles with sender information
    """
    if not (start_date or end_date):
        if not isinstance(days, int) or days < 1 or days > MAX_DAYS:
            return f"Error: 'days' must be an integer between 1 and {MAX_DAYS}"
    
    try:
        # Connect to Outlook
        _, namespace = connect_to_outlook()
        
        # Get the appropriate folder
        if folder_name:
            folder = get_folder_by_name(namespace, folder_name)
            if not folder:
                return f"Error: Folder '{folder_name}' not found"
        else:
            folder = namespace.GetDefaultFolder(6)  # Default inbox
        
        # Clear previous cache
        clear_email_cache()
        
        # Parse date range if provided
        start_dt = end_dt = None
        if start_date or end_date:
            start_dt, end_dt, _ = parse_date_range_inputs(start_date, end_date)
            if start_date and start_dt is None:
                return "Error: Invalid start_date format. Use YYYY-MM or YYYY-MM-DD."
            if end_date and end_dt is None:
                return "Error: Invalid end_date format. Use YYYY-MM or YYYY-MM-DD."

        # Get emails from folder
        emails = get_emails_from_folder(folder, days, None, start_dt, end_dt)
        
        # Format the output and cache emails
        folder_display = f"'{folder_name}'" if folder_name else "Inbox"
        if not emails:
            if start_dt or end_dt:
                _, _, label = parse_date_range_inputs(start_date, end_date)
                label = label or "specified range"
                return f"No emails found in {folder_display} {label}."
            return f"No emails found in {folder_display} from the last {days} days."
        
        if start_dt or end_dt:
            _, _, label = parse_date_range_inputs(start_date, end_date)
            label = label or "specified range"
            result = f"Found {len(emails)} emails in {folder_display} {label}:\n\n"
        else:
            result = f"Found {len(emails)} emails in {folder_display} from the last {days} days:\n\n"
        
        # Cache emails and build result
        for i, email in enumerate(emails, 1):
            # Store in cache
            email_cache[i] = email
            
            # Format for display
            result += f"Email #{i}\n"
            result += f"Subject: {email['subject']}\n"
            result += f"From: {email['sender']} <{email['sender_email']}>\n"
            result += f"Received: {email['received_time']}\n"
            result += f"Read Status: {'Read' if not email['unread'] else 'Unread'}\n"
            result += f"Has Attachments: {'Yes' if email['has_attachments'] else 'No'}\n\n"
        
        result += "To view the full content of an email, use the get_email_by_number tool with the email number."
        return result
    
    except Exception as e:
        return f"Error retrieving email titles: {str(e)}"

@mcp.tool()
def search_emails(
    search_term: str,
    days: int = 7,
    folder_name: Optional[str] = None,
    start_date: Optional[str] = None,
    end_date: Optional[str] = None,
) -> str:
    """
    Search emails by contact name or keyword within a time period or date range
    
    Args:
        search_term: Name or keyword to search for
        days: Number of days to look back (max 365). Ignored if date range provided.
        folder_name: Name of the folder to search (if not specified, searches the Inbox)
        start_date: Start date (YYYY-MM or YYYY-MM-DD)
        end_date: End date (YYYY-MM or YYYY-MM-DD)
        
    Returns:
        Numbered list of matching email titles
    """
    if not search_term:
        return "Error: Please provide a search term"
        
    if not (start_date or end_date):
        if not isinstance(days, int) or days < 1 or days > MAX_DAYS:
            return f"Error: 'days' must be an integer between 1 and {MAX_DAYS}"
    
    try:
        # Connect to Outlook
        _, namespace = connect_to_outlook()
        
        # Get the appropriate folder
        if folder_name:
            folder = get_folder_by_name(namespace, folder_name)
            if not folder:
                return f"Error: Folder '{folder_name}' not found"
        else:
            folder = namespace.GetDefaultFolder(6)  # Default inbox
        
        # Clear previous cache
        clear_email_cache()
        
        # Parse date range if provided
        start_dt = end_dt = None
        if start_date or end_date:
            start_dt, end_dt, _ = parse_date_range_inputs(start_date, end_date)
            if start_date and start_dt is None:
                return "Error: Invalid start_date format. Use YYYY-MM or YYYY-MM-DD."
            if end_date and end_dt is None:
                return "Error: Invalid end_date format. Use YYYY-MM or YYYY-MM-DD."

        # Get emails matching search term
        emails = get_emails_from_folder(folder, days, search_term, start_dt, end_dt)
        
        # Format the output and cache emails
        folder_display = f"'{folder_name}'" if folder_name else "Inbox"
        if not emails:
            if start_dt or end_dt:
                _, _, label = parse_date_range_inputs(start_date, end_date)
                label = label or "specified range"
                return f"No emails matching '{search_term}' found in {folder_display} {label}."
            return f"No emails matching '{search_term}' found in {folder_display} from the last {days} days."
        
        if start_dt or end_dt:
            _, _, label = parse_date_range_inputs(start_date, end_date)
            label = label or "specified range"
            result = f"Found {len(emails)} emails matching '{search_term}' in {folder_display} {label}:\n\n"
        else:
            result = f"Found {len(emails)} emails matching '{search_term}' in {folder_display} from the last {days} days:\n\n"
        
        # Cache emails and build result
        for i, email in enumerate(emails, 1):
            # Store in cache
            email_cache[i] = email
            
            # Format for display
            result += f"Email #{i}\n"
            result += f"Subject: {email['subject']}\n"
            result += f"From: {email['sender']} <{email['sender_email']}>\n"
            result += f"Received: {email['received_time']}\n"
            result += f"Read Status: {'Read' if not email['unread'] else 'Unread'}\n"
            result += f"Has Attachments: {'Yes' if email['has_attachments'] else 'No'}\n\n"
        
        result += "To view the full content of an email, use the get_email_by_number tool with the email number."
        return result
    
    except Exception as e:
        return f"Error searching emails: {str(e)}"

@mcp.tool()
def get_email_by_number(email_number: int) -> str:
    """
    Get detailed content of a specific email by its number from the last listing
    
    Args:
        email_number: The number of the email from the list results
        
    Returns:
        Full details of the specified email
    """
    try:
        if not email_cache:
            return "Error: No emails have been listed yet. Please use list_recent_emails or search_emails first."
        
        if email_number not in email_cache:
            return f"Error: Email #{email_number} not found in the current listing."
        
        email_data = email_cache[email_number]
        
        # Connect to Outlook to get the full email content
        _, namespace = connect_to_outlook()
        
        # Retrieve the specific email
        email = namespace.GetItemFromID(email_data["id"])
        if not email:
            return f"Error: Email #{email_number} could not be retrieved from Outlook."
        
        # Format the output
        result = f"Email #{email_number} Details:\n\n"
        result += f"Subject: {email_data['subject']}\n"
        result += f"From: {email_data['sender']} <{email_data['sender_email']}>\n"
        result += f"Received: {email_data['received_time']}\n"
        result += f"Recipients: {', '.join(email_data['recipients'])}\n"
        result += f"Has Attachments: {'Yes' if email_data['has_attachments'] else 'No'}\n"
        
        if email_data['has_attachments']:
            result += "Attachments:\n"
            for i in range(1, email.Attachments.Count + 1):
                attachment = email.Attachments(i)
                result += f"  - {attachment.FileName}\n"
        
        result += "\nBody:\n"
        result += email_data['body']
        
        result += "\n\nTo reply to this email, use the reply_to_email_by_number tool with this email number."
        
        return result
    
    except Exception as e:
        return f"Error retrieving email details: {str(e)}"

@mcp.tool()
def reply_to_email_by_number(email_number: int, reply_text: str) -> str:
    """
    Reply to a specific email by its number from the last listing
    
    Args:
        email_number: The number of the email from the list results
        reply_text: The text content for the reply
        
    Returns:
        Status message indicating success or failure
    """
    try:
        if not email_cache:
            return "Error: No emails have been listed yet. Please use list_recent_emails or search_emails first."
        
        if email_number not in email_cache:
            return f"Error: Email #{email_number} not found in the current listing."
        
        email_id = email_cache[email_number]["id"]
        
        # Connect to Outlook
        outlook, namespace = connect_to_outlook()
        
        # Retrieve the specific email
        email = namespace.GetItemFromID(email_id)
        if not email:
            return f"Error: Email #{email_number} could not be retrieved from Outlook."
        
        # Create reply
        reply = email.Reply()
        reply.Body = reply_text
        
        # Send the reply
        reply.Send()
        
        return f"Reply sent successfully to: {email.SenderName} <{email.SenderEmailAddress}>"
    
    except Exception as e:
        return f"Error replying to email: {str(e)}"

@mcp.tool()
def compose_email(recipient_email: str, subject: str, body: str, cc_email: Optional[str] = None) -> str:
    """
    Compose and send a new email
    
    Args:
        recipient_email: Email address of the recipient
        subject: Subject line of the email
        body: Main content of the email
        cc_email: Email address for CC (optional)
        
    Returns:
        Status message indicating success or failure
    """
    try:
        # Connect to Outlook
        outlook, _ = connect_to_outlook()
        
        # Create a new email
        mail = outlook.CreateItem(0)  # 0 is the value for a mail item
        mail.Subject = subject
        mail.To = recipient_email
        
        if cc_email:
            mail.CC = cc_email
        
        # Add signature to the body
        mail.Body = body
        
        # Send the email
        mail.Send()
        
        return f"Email sent successfully to: {recipient_email}"
    
    except Exception as e:
        return f"Error sending email: {str(e)}"

# Run the server
if __name__ == "__main__":
    print("Starting Outlook MCP Server...")
    print("Connecting to Outlook...")
    
    try:
        # Test Outlook connection
        outlook, namespace = connect_to_outlook()
        inbox = namespace.GetDefaultFolder(6)  # 6 is inbox
        print(f"Successfully connected to Outlook. Inbox has {inbox.Items.Count} items.")
        
        # Run the MCP server
        print("Starting MCP server. Press Ctrl+C to stop.")
        if MCP_TRANSPORT in ("http", "streamable-http", "streamablehttp"):
            print(f"Configured transport: Streamable HTTP (host={MCP_HTTP_HOST}, port={MCP_HTTP_PORT}, path={MCP_HTTP_PATH})")
            # Host/port/path задаются в конструкторе FastMCP, а не в run()
            try:
                mcp.run(transport="streamable-http")
            except Exception as e:
                print(f"Failed to start Streamable HTTP ({e}). Falling back to stdio.")
                mcp.run()
        else:
            # Default stdio transport
            mcp.run()
    except Exception as e:
        print(f"Error starting server: {str(e)}")
