"""Adaptive semantic PAD UIA adapters. No private storage or cloud API."""
import re
import time
import hashlib
import json
from typing import Annotated, Literal
from pydantic import Field, model_validator
from .models import StrictModel, PadError
from .detection import file_version
from .windows import safe
from .checkpoints import Checkpoints, snapshot_digest
from .native_text import assign_value, validate_native_text

from . import TESTED_VERSION

TITLE = "Power Automate | "
PHASE2_ACTION_NAMES = {
    "Launch Excel", "Read from Excel worksheet", "Write to Excel worksheet", "Save Excel", "Close Excel",
    "Set active Excel worksheet",     "Get first free column/row from Excel worksheet", "Get all Excel worksheets",
    "Add new worksheet", "Get first free row on column from Excel worksheet", "Read from CSV file",
    "Write to CSV file", "Read text from file", "Create new data table", "Insert row into data table",
    "Delete row from data table", "Filter data table", "Sort data table", "Replace text", "Trim text",
    "Change text case", "Get subtext", "Parse text", "Convert text to number", "Convert number to text",
    "Add to datetime", "Subtract dates", "Convert text to datetime", "Remove duplicate items from list",
    "Get subfolders in folder",
}

PHASE3_ACTION_NAMES = {
    "Append line to text", "Create HTML content", "Create random text", "Crop text",
    "Escape text for regular expression", "Join text", "Pad text", "Recognize entities in text", "Reverse text",
    "Clear data table", "Clear list", "Decrease variable", "Filter list", "Merge lists",
    "Remove item from list", "Reverse list", "Shuffle list", "Sort list", "Truncate number",
    "Convert Base64 to file", "Convert binary data to file", "Convert file to Base64", "Convert file to binary data",
    "Copy folder", "Empty folder", "Get special folder", "Rename folder",
    "Clear clipboard contents", "Get clipboard text", "Set clipboard text",
}

PHASE4_ACTION_NAMES = {
    "Update data table item", "Delete duplicate rows from data table",
    "Delete empty rows from data table", "Delete column from data table",
    "Retrieve data table column into list", "Find common list items",
    "Subtract lists", "Convert JSON to custom object",
    "Convert data table to text", "Read from CSV text variable",
    "Insert column into data table", "Merge data tables",
    "Convert custom object to JSON", "Find or replace in data table",
    "Join data tables", "Get temporary file", "Move folder",
    "Wait for file", "Zip files", "Unzip files", "Hash text",
    "Hash from file", "Extract text from PDF",
    "Extract PDF file pages to new PDF file", "Merge PDF files",
    "Extract images from PDF", "Extract tables from PDF",
    "Read XML from file", "Execute XPath expression", "Write XML to file",
}

PHASE5_ACTION_NAMES = {
    "Run .NET script", "Wait for web page content", "Get virtual machines",
    "Modify user", "Hover mouse over UI element in window", "Close terminal session",
    "Analyze text sentiment (Preview)", "Close SAP connection", "Hash from file with key",
    "Create object", "Close SQL connection", "Landmark detection", "Throw custom error",
    "Invoke FTP command", "Close Access", "Move mouse to image", "Set screen resolution",
    "Create volume", "Retrieve email messages", "OCR", "Invoke LLM", "Run application",
    "Safe search detection", "Download file(s) from FTP", "Save PowerPoint",
    "Get available EC2 instances", "Close CMD session", "Remove XML element",
    "Label detection", "Send Exchange email message", "Save Outlook email messages",
    "Get table range from Excel worksheet", "Take screenshot of UI element",
    "Attach to running Excel", "Delete disk", "Update work queue item processing notes",
    "Update work queue item", "Copy Excel worksheet", "If process", "Show desktop",
    "Get group info", "Get selected cell range from Excel worksheet", "End region",
    "Get UI control", "Hash text with key", "Close Outlook", "Change working directory",
    "Stop virtual machine", "Describe image", "Move mouse to text on screen (OCR)",
    "Delete FTP file", "Get screen resolution", "Print document", "Rename object",
    "Click download link on web page", "Move object",
    "Resize columns/rows in Excel worksheet", "Get window", "Insert XML element",
    "Switch", "Stop service", "Start EC2 instance", "Wait for mouse",
    "Create FTP directory", "Press/release key", "Wait for service", "Wait for image",
    "Get column name on Excel worksheet", "Detect language of text (Preview)",
    "Attach disk", "Get password from CyberArk", "Test a desktop flow",
    "Get keyboard identifier", "Run JavaScript function on web page",
    "Classify Image", "Loop condition", "Run desktop flow",
}

# Observed in the running PAD designer. Defaults are native, not guessed.
ADAPTERS = {
    "Set variable": ("Variables", "LanguageConstructs.Assign", {
        "variable": ("EditableText", "Variable"), "value": ("EditableTextBox", "Value:")}),
    "Wait": ("FlowControl", "LanguageConstructs.Wait", {"seconds": ("EditableTextBox", "Duration")}),
    "Get current date and time": ("DateTime", "DateTime.GetCurrentDateTime", {}),
    "Generate random number": ("Variables", "Variables.GenerateRandomNumber", {
        "minimum": ("EditableTextBox", "Minimum value"), "maximum": ("EditableTextBox", "Maximum value")}),
    "Display message": ("Display", "Display.ShowMessageDialog", {
        "title": ("EditableTextBox", "Message box title"), "message": ("EditableTextBox", "Message to display")}),
    "Get files in folder": ("Folder", "Folder.GetFiles", {
        "folder": ("EditableTextBox", "Folder"), "file_filter": ("EditableTextBox", "File filter")}),
    "Copy file(s)": ("File", "File.Copy", {
        "source_files": ("EditableTextBox", "File(s) to copy"), "destination_folder": ("EditableTextBox", "Destination folder")}),
    "Move file(s)": ("File", "File.Move", {
        "source_files": ("EditableTextBox", "File(s) to move"), "destination_folder": ("EditableTextBox", "Destination folder")}),
    "Rename file(s)": ("File", "File.RenameFiles", {
        "source_files": ("EditableTextBox", "File to rename"), "new_filename": ("EditableTextBox", "New file name")}),
    "Delete file(s)": ("File", "File.Delete", {"source_files": ("EditableTextBox", "File(s) to delete")}),
    "If file exists": ("File", "If.File.IfFile", {"file_path": ("EditableTextBox", "File path")}),
    "Get file path part": ("File", "File.GetPathPart", {"file_path": ("EditableTextBox", "File path")}),
    "Create folder": ("Folder", "Folder.Create", {
        "parent_folder": ("EditableTextBox", "Create new folder into"), "folder_name": ("EditableTextBox", "New folder name")}),
    "Delete folder": ("Folder", "Folder.Delete", {"folder_path": ("EditableTextBox", "Folder to delete")}),
    "If folder exists": ("Folder", "If.Folder.IfFolderExists", {"folder_path": ("EditableTextBox", "Folder path")}),
    "If": ("Conditionals", "LanguageConstructs.If", {"first_operand": ("EditableTextBox", "First operand"), "second_operand": ("EditableTextBox", "Second operand")}),
    "Else if": ("Conditionals", "LanguageConstructs.ElseIf", {"first_operand": ("EditableTextBox", "First operand"), "second_operand": ("EditableTextBox", "Second operand")}),
    "Else": ("Conditionals", "LanguageConstructs.Else", {}),
    "For each": ("Loops", "LanguageConstructs.Foreach", {"collection": ("EditableTextBox", "Value to iterate")}),
    "Loop": ("Loops", "LanguageConstructs.Loop", {
        "start": ("EditableTextBox", "Start from"), "end": ("EditableTextBox", "End to"), "increment": ("EditableTextBox", "Increment by")}),
    "Next loop": ("Loops", "LanguageConstructs.Continue", {}),
    "Exit loop": ("Loops", "LanguageConstructs.Break", {}),
    "Increase variable": ("Variables", "Variables.IncreaseVariable", {
        "variable": ("EditableTextBox", "Variable name"), "increment": ("EditableTextBox", "Increase by")}),
    "Create new list": ("Variables", "Variables.CreateNewList", {}),
    "Add item to list": ("Variables", "Variables.AddItemToList", {
        "item": ("EditableTextBox", "Add item"), "list": ("EditableTextBox", "Into list")}),
    "Split text": ("Text", "Text.SplitText", {
        "text": ("EditableTextBox", "Text to split"), "times": ("EditableTextBox", "Times")}),
    "Write text to file": ("File", "File.WriteText", {
        "file_path": ("EditableTextBox", "File path"), "text": ("EditableTextBox", "Text to write")}),
    "Convert datetime to text": ("Text", "Text.ConvertDateTimeToText", {
        "datetime": ("EditableTextBox", "Datetime to convert")}),
    "Label": ("Flow control", "LanguageConstructs.Label", {}),
    "Go to": ("Flow control", "LanguageConstructs.GoTo", {}),
    "Stop flow": ("Flow control", "LanguageConstructs.Exit", {}),
    "On block error": ("Flow control", "LanguageConstructs.Block", {}),
    "Get last error": ("Flow control", "LanguageConstructs.GetLastError", {}),
}

# Phase 2 registry entries.  Fields are present only for controls observed in
# the bundled native dialog evidence.  Entries without a complete field map
# remain catalog/schema entries and fail closed before native mutation.
ADAPTERS.update({
    "Launch Excel": ("Excel", "Excel.LaunchExcel", {
        "instance_variable": ("ActionDialogVariableEditableTextBox", "Produced variable (label not exposed)")}),
    "Read from Excel worksheet": ("Excel", "Excel.ReadFromExcel", {
        "start_column": ("EditableTextBox", "Start column"), "start_row": ("EditableTextBox", "Start row")}),
    "Write to Excel worksheet": ("Excel", "Excel.WriteToExcel", {
        "value": ("EditableTextBox", "Value to write"), "column": ("EditableTextBox", "Column"), "row": ("EditableTextBox", "Row")}),
    "Save Excel": ("Excel", "Excel.SaveExcel", {}),
    "Close Excel": ("Excel", "Excel.CloseExcel", {}),
    "Set active Excel worksheet": ("Excel", "Excel.SetActiveWorksheet", {
        "worksheet": ("EditableTextBox", "Worksheet name")}),
    "Get first free column/row from Excel worksheet": ("Excel", "Excel.GetFirstFreeColumnRow", {}),
    "Get all Excel worksheets": ("Excel", "Excel.GetAllWorksheets", {}),
    "Add new worksheet": ("Excel", "Excel.AddWorksheet", {
        "worksheet_name": ("EditableTextBox", "New worksheet name")}),
    "Get first free row on column from Excel worksheet": ("Excel", "Excel.GetFirstFreeRowOnColumn", {
        "column": ("EditableTextBox", "Column")}),
    "Read from CSV file": ("File", "File.ReadFromCSVFile", {
        "file_path": ("EditableTextBox", "File path")}),
    "Write to CSV file": ("File", "File.WriteToCSVFile", {
        "input_data_table": ("EditableTextBox", "Variable to write"), "file_path": ("EditableTextBox", "File path")}),
    "Read text from file": ("File", "File.ReadTextFromFile", {
        "file_path": ("EditableTextBox", "File path")}),
    "Create new data table": ("Variables", "Variables.CreateNewDatatable", {}),
    "Insert row into data table": ("Variables", "Variables.AddRowToDataTable", {
        "data_table": ("EditableTextBox", "Data table"), "row_values": ("EditableTextBox", "New value(s)")}),
    "Delete row from data table": ("Variables", "Variables.DeleteRowFromDataTable", {
        "data_table": ("EditableTextBox", "Data table"), "row_index": ("EditableTextBox", "Row index")}),
    "Filter data table": ("Variables", "Variables.FilterDataTable", {
        "data_table": ("EditableTextBox", "Data table")}),
    "Sort data table": ("Variables", "Variables.SortDataTable", {
        "data_table": ("EditableTextBox", "Data table"), "column": ("EditableTextBox", "Column name")}),
    "Replace text": ("Text", "Text.Replace", {
        "text": ("EditableTextBox", "Text to parse"), "search_text": ("EditableTextBox", "Text to find"),
        "replacement_text": ("EditableTextBox", "Replace with")}),
    "Trim text": ("Text", "Text.Trim", {"text": ("EditableTextBox", "Text to trim")}),
    "Change text case": ("Text", "Text.ChangeCase", {"text": ("EditableTextBox", "Text to convert")}),
    "Get subtext": ("Text", "Text.GetSubtext", {
        "text": ("EditableTextBox", "Original text"), "start_position": ("EditableTextBox", "Character position"),
        "length": ("EditableTextBox", "Number of chars")}),
    "Parse text": ("Text", "Text.ParseText", {
        "text": ("EditableTextBox", "Text to parse"), "search_text": ("EditableTextBox", "Text to find"),
        "start_position": ("EditableTextBox", "Start parsing at position")}),
    "Convert text to number": ("Text", "Text.ToNumber", {"text": ("EditableTextBox", "Text to convert")}),
    "Convert number to text": ("Text", "Text.FromNumber", {
        "number": ("EditableTextBox", "Number to convert"), "decimal_places": ("EditableTextBox", "Decimal places")}),
    "Add to datetime": ("Date time", "DateTime.Add", {
        "datetime": ("EditableTextBox", "Datetime"), "amount": ("EditableTextBox", "Add")}),
    "Subtract dates": ("Date time", "DateTime.Subtract", {
        "start_datetime": ("EditableTextBox", "From date"), "end_datetime": ("EditableTextBox", "Subtract date")}),
    "Convert text to datetime": ("Text", "Text.ConvertTextToDateTime", {
        "text": ("EditableTextBox", "Text to convert")}),
    "Remove duplicate items from list": ("Variables", "Variables.RemoveDuplicateItemsFromList", {
        "list": ("EditableTextBox", "List to remove duplicate items from")}),
    "Get subfolders in folder": ("Folder", "Folder.GetSubfolders", {
        "parent_folder": ("EditableTextBox", "Folder"), "folder_filter": ("EditableTextBox", "Folder filter")}),
})

ADAPTERS.update({
    "Append line to text": ("Text", "Text.AppendLine", {
        "text": ("EditableTextBox", "Original text"), "line": ("EditableTextBox", "Line to append")}),
    "Create HTML content": ("Text", "Text.CreateHTMLContent", {}),
    "Create random text": ("Text", "Text.Random", {
        "minimum_length": ("EditableTextBox", "Minimum length"), "maximum_length": ("EditableTextBox", "Maximum length")}),
    "Crop text": ("Text", "Text.CropText", {
        "text": ("EditableTextBox", "Original text"),
        "end_text": ("EditableTextBox", "End flag")}),
    "Escape text for regular expression": ("Text", "Text.EscapeForRegularExpression", {
        "text": ("EditableTextBox", "Text to escape")}),
    "Join text": ("Text", "Text.JoinText", {"list": ("EditableTextBox", "Specify the list to join")}),
    "Pad text": ("Text", "Text.Pad", {
        "text": ("EditableTextBox", "Text to pad"), "padding_text": ("EditableTextBox", "Text for padding"),
        "total_length": ("EditableTextBox", "Total length")}),
    "Recognize entities in text": ("Text", "Text.RecognizeEntitiesInText", {
        "text": ("EditableTextBox", "Text to recognize from")}),
    "Reverse text": ("Text", "Text.Reverse", {"text": ("EditableTextBox", "Text to reverse")}),
    "Clear data table": ("Variables", "Variables.ClearDataTable", {
        "data_table": ("EditableTextBox", "Data table")}),
    "Clear list": ("Variables", "Variables.ClearList", {"list": ("EditableTextBox", "List to clear")}),
    "Decrease variable": ("Variables", "Variables.DecreaseVariable", {
        "variable": ("EditableTextBox", "Variable name"), "decrement": ("EditableTextBox", "Decrease by")}),
    "Filter list": ("Variables", "Variables.FilterList", {
        "list": ("EditableTextBox", "List to filter")}),
    "Merge lists": ("Variables", "Variables.MergeLists", {
        "first_list": ("EditableTextBox", "First list"), "second_list": ("EditableTextBox", "Second list")}),
    "Remove item from list": ("Variables", "Variables.RemoveItemFromList", {
        "list": ("EditableTextBox", "From list"), "index": ("EditableTextBox", "At index")}),
    "Reverse list": ("Variables", "Variables.ReverseList", {"list": ("EditableTextBox", "List to reverse")}),
    "Shuffle list": ("Variables", "Variables.ShuffleList", {"list": ("EditableTextBox", "List to shuffle")}),
    "Sort list": ("Variables", "Variables.SortList", {"list": ("EditableTextBox", "List to sort")}),
    "Truncate number": ("Variables", "Variables.TruncateNumber", {"number": ("EditableTextBox", "Number to truncate")}),
    "Convert Base64 to file": ("File", "File.ConvertFromBase64", {
        "base64_text": ("EditableTextBox", "Base64 encoded text"), "file_path": ("EditableTextBox", "File path")}),
    "Convert binary data to file": ("File", "File.ConvertFromBinary", {
        "file_path": ("EditableTextBox", "File path")}),
    "Convert file to Base64": ("File", "File.ConvertToBase64", {"file_path": ("EditableTextBox", "File path")}),
    "Convert file to binary data": ("File", "File.ConvertToBinary", {"file_path": ("EditableTextBox", "File path")}),
    "Copy folder": ("Folder", "Folder.Copy", {
        "source_folder": ("EditableTextBox", "Folder to copy"), "destination_folder": ("EditableTextBox", "Destination folder")}),
    "Empty folder": ("Folder", "Folder.Empty", {"folder": ("EditableTextBox", "Folder to empty")}),
    "Get special folder": ("Folder", "Folder.GetSpecialFolder", {}),
    "Rename folder": ("Folder", "Folder.Rename", {
        "folder": ("EditableTextBox", "Folder to rename"), "new_name": ("EditableTextBox", "New folder name")}),
    "Clear clipboard contents": ("Clipboard", "Clipboard.Clear", {}),
    "Get clipboard text": ("Clipboard", "Clipboard.GetText", {}),
    "Set clipboard text": ("Clipboard", "Clipboard.SetText", {"text": ("EditableTextBox", "Clipboard text")}),
})

# Phase 4 registry entries.  Mappings include only controls observed in the
# source dialog records.  Unknown dialogs, advanced options and unobserved
# inputs remain fail-closed in ACTION_SCHEMAS and add().
ADAPTERS.update({
    "Update data table item": ("Variables", "Variables.ModifyDataTableItem", {
        "data_table": ("EditableTextBox", "Data table"), "column": ("EditableTextBox", "Column"),
        "row": ("EditableTextBox", "Row"), "new_value": ("EditableTextBox", "New value")}),
    "Delete duplicate rows from data table": ("Variables", "Variables.DeleteDuplicateRowsFromDataTable", {
        "data_table": ("EditableTextBox", "Data table")}),
    "Delete empty rows from data table": ("Variables", "Variables.DeleteEmptyRowsFromDataTable", {
        "data_table": ("EditableTextBox", "Data table")}),
    "Delete column from data table": ("Variables", "Variables.DeleteColumnFromDataTable", {
        "data_table": ("EditableTextBox", "Data table"), "column": ("EditableTextBox", "Column name")}),
    "Retrieve data table column into list": ("Variables", "Variables.RetrieveDataTableColumnIntoList", {
        "data_table": ("EditableTextBox", "Data table"), "column": ("EditableTextBox", "Column name or index")}),
    "Find common list items": ("Variables", "Variables.FindCommonListItems", {
        "first_list": ("EditableTextBox", "First list"), "second_list": ("EditableTextBox", "Second list")}),
    "Subtract lists": ("Variables", "Variables.SubtractLists", {
        "first_list": ("EditableTextBox", "First list"), "second_list": ("EditableTextBox", "Second list")}),
    "Convert JSON to custom object": ("Variables", "Variables.ConvertJsonToCustomObject", {
        "json": ("EditableTextBox", "JSON")}),
    "Convert data table to text": ("Variables", "Variables.ConvertDataTableToCSV", {
        "data_table": ("EditableTextBox", "Data table")}),
    "Read from CSV text variable": ("Variables", "Variables.GenerateDataTableFromCSV", {
        "csv_text": ("EditableTextBox", "CSV text")}),
    "Insert column into data table": ("Variables", "Variables.AddColumnToDataTable", {
        "data_table": ("EditableTextBox", "Data table"), "column": ("EditableTextBox", "Column name")}),
    "Merge data tables": ("Variables", "Variables.MergeDataTables", {
        "first_data_table": ("EditableTextBox", "First data table"),
        "second_data_table": ("EditableTextBox", "Second data table")}),
    "Convert custom object to JSON": ("Variables", "Variables.ConvertCustomObjectToJson", {}),
    "Find or replace in data table": ("Variables", "Variables.FindOrReplaceInDataTable", {
        "data_table": ("EditableTextBox", "Data table"), "search_text": ("EditableTextBox", "Text to find")}),
    "Join data tables": ("Variables", "Variables.JoinDataTable", {
        "first_data_table": ("EditableTextBox", "First data table"),
        "second_data_table": ("EditableTextBox", "Second data table")}),
    "Get temporary file": ("File", "File.GetTempPath", {}),
    "Move folder": ("Folder", "Folder.Move", {
        "source_folder": ("EditableTextBox", "Folder to move"),
        "destination_folder": ("EditableTextBox", "Destination folder")}),
    "Wait for file": ("File", "Wait.File.WaitForFile", {"file_path": ("EditableTextBox", "File path")}),
    "Zip files": ("Compression", "Compression.ZipFiles", {
        "archive_path": ("EditableTextBox", "Archive path"),
        "files": ("EditableTextBox", "File(s) to zip"),
        "archive_comment": ("EditableTextBox", "Archive comment")}),
    "Unzip files": ("Compression", "Compression.UnzipFiles", {
        "archive_path": ("EditableTextBox", "Archive path"),
        "destination_folder": ("EditableTextBox", "Destination folder"),
        "include_mask": ("EditableTextBox", "Include mask"),
        "exclude_mask": ("EditableTextBox", "Exclude mask")}),
    "Hash text": ("Cryptography", "Cryptography.HashText", {
        "text": ("EditableTextBox", "Text to hash")}),
    "Hash from file": ("Cryptography", "Cryptography.HashFromFile", {
        "file_path": ("EditableTextBox", "File to hash")}),
    "Extract text from PDF": ("PDF", "Pdf.ExtractTextFromPDF", {
        "pdf_file": ("EditableTextBox", "PDF file")}),
    "Extract PDF file pages to new PDF file": ("PDF", "Pdf.ExtractPages", {
        "pdf_file": ("EditableTextBox", "PDF file"),
        "page_selection": ("EditableTextBox", "Page selection"),
        "destination_pdf": ("EditableTextBox", "Extracted PDF file path")}),
    "Merge PDF files": ("PDF", "Pdf.MergeFiles", {
        "pdf_files": ("EditableTextBox", "PDF files"),
        "destination_pdf": ("EditableTextBox", "Merged PDF path")}),
    "Extract images from PDF": ("PDF", "Pdf.ExtractImagesFromPDF", {
        "pdf_file": ("EditableTextBox", "PDF file"),
        "image_names": ("EditableTextBox", "Image name(s)"),
        "destination_folder": ("EditableTextBox", "Save image(s) to")}),
    "Extract tables from PDF": ("PDF", "Pdf.ExtractTablesFromPDF", {
        "pdf_file": ("EditableTextBox", "PDF file")}),
    "Read XML from file": ("XML", "XML.ReadFromFile", {
        "file_path": ("EditableTextBox", "File path")}),
    "Execute XPath expression": ("XML", "XML.ExecuteXPathQuery", {
        "xml_document": ("EditableTextBox", "XML document to parse"),
        "xpath": ("EditableTextBox", "XPath query")}),
    "Write XML to file": ("XML", "XML.WriteXmlToFile", {
        "file_path": ("EditableTextBox", "File path"),
        "indentation": ("EditableTextBox", "Indentation per level")}),
})

ADAPTERS.update({
    "Run .NET script": ("Scripting", "Scripting.RunDotNetScript", {
        "references_to_be_loaded": ("EditableTextBox", "References to be loaded")}),
    "Wait for web page content": ("Browser automation", "Wait.WebAutomation.WaitForWebPageContent", {}),
    "Get virtual machines": ("Azure", "Azure.GetVirtualMachines", {
        "resource_group": ("EditableTextBox", "Resource group")}),
    "Modify user": ("Active Directory", "ActiveDirectory.ModifyUser", {}),
    "Hover mouse over UI element in window": ("UI automation", "UIAutomation.HoverOnElement", {}),
    "Close terminal session": ("Terminal emulation", "TerminalEmulation.CloseSession", {}),
    "Analyze text sentiment (Preview)": ("AI Builder (Preview)", "LanguageConstructs.SentimentAnalysis", {}),
    "Close SAP connection": ("SAP automation", "SAP.CloseSapConnection", {}),
    "Hash from file with key": ("Cryptography", "Cryptography.HashFromFileWithKey", {
        "file_to_hash": ("EditableTextBox", "File to hash")}),
    "Create object": ("Active Directory", "ActiveDirectory.CreateObject", {}),
    "Close SQL connection": ("Database", "Database.Close", {}),
    "Landmark detection": ("Google cognitive", "GoogleCognitive.LandmarkDetectionGoogle", {
        "image_file_path": ("EditableTextBox", "Image file path")}),
    "Throw custom error": ("Flow control", "FlowControl.ThrowCustomError", {
        "error_message": ("EditableTextBox", "Error message")}),
    "Invoke FTP command": ("FTP", "FTP.InvokeCommand", {
        "ftp_command": ("EditableTextBox", "FTP command"),
        "valid_reply_code_s": ("EditableTextBox", "Valid reply code(s)")}),
    "Close Access": ("Access", "Access.CloseAccess", {}),
    "Move mouse to image": ("Mouse and keyboard", "MouseAndKeyboard.MoveMouseToImage", {}),
    "Set screen resolution": ("Workstation", "Workstation.SetScreenResolution", {
        "monitor_number": ("EditableTextBox", "Monitor number"), "monitor_width": ("EditableTextBox", "Monitor width"),
        "monitor_height": ("EditableTextBox", "Monitor height"), "monitor_bit_count": ("EditableTextBox", "Monitor bit count"),
        "monitor_frequency": ("EditableTextBox", "Monitor frequency")}),
    "Create volume": ("AWS", "AWS.CreateVolume", {}),
    "Retrieve email messages": ("Email", "Email.RetrieveEmails", {
        "imap_server": ("EditableTextBox", "IMAP server"), "port": ("EditableTextBox", "Port"),
        "user_name": ("EditableTextBox", "User name")}),
    "OCR": ("Microsoft cognitive", "MicrosoftCognitive.OCRMicrosoft", {
        "image_file": ("EditableTextBox", "Image file"), "language": ("EditableTextBox", "Language"),
        "detect_orientation": ("EditableTextBox", "Detect orientation")}),
    "Invoke LLM": ("LLM", "LLM.InvokeLLM", {}),
    "Run application": ("System", "System.RunApplication", {
        "application_path": ("EditableTextBox", "Application path"),
        "command_line_arguments": ("EditableTextBox", "Command line arguments"),
        "working_folder": ("EditableTextBox", "Working folder")}),
    "Safe search detection": ("Google cognitive", "GoogleCognitive.SafeSearchDetectionGoogle", {
        "image_file": ("EditableTextBox", "Image file")}),
    "Download file(s) from FTP": ("FTP", "FTP.DownloadFiles", {
        "download_into_folder": ("EditableTextBox", "Download into folder"),
        "file_s_to_download": ("EditableTextBox", "File(s) to download")}),
    "Save PowerPoint": ("PowerPoint", "PowerPoint.SavePowerPoint", {}),
    "Get available EC2 instances": ("AWS", "AWS.GetAvailableEC2Instances", {}),
    "Close CMD session": ("CMD session", "Cmd.Close", {}),
    "Remove XML element": ("XML", "XML.RemoveElement", {"xpath_query": ("EditableTextBox", "XPath query")}),
    "Label detection": ("Google cognitive", "GoogleCognitive.LabelDetectionGoogle", {
        "image_file": ("EditableTextBox", "Image file")}),
    "Send Exchange email message": ("Exchange Server", "Exchange.SendMessage", {
        "from": ("EditableTextBox", "From"), "sender_display_name": ("EditableTextBox", "Sender display name"),
        "to": ("EditableTextBox", "To"), "cc": ("EditableTextBox", "CC"), "bcc": ("EditableTextBox", "BCC"),
        "subject": ("EditableTextBox", "Subject"), "body": ("EditableTextBox", "Body"),
        "attachment_s": ("EditableTextBox", "Attachment(s)")}),
    "Save Outlook email messages": ("Outlook", "Outlook.SaveOutlookEmailMessages", {
        "account": ("EditableTextBox", "Account"), "email_message_s_to_save": ("EditableTextBox", "Email message(s) to save"),
        "save_email_message_s_to": ("EditableTextBox", "Save email message(s) to")}),
    "Get table range from Excel worksheet": ("Excel", "Excel.GetTableRange", {
        "table_name": ("EditableTextBox", "Table Name")}),
    "Take screenshot of UI element": ("UI automation", "UIAutomation.TakeScreenshotOfUIElement", {}),
    "Attach to running Excel": ("Excel", "Excel.Attach", {}),
    "Delete disk": ("Azure", "Azure.DeleteDisk", {
        "disk_name": ("EditableTextBox", "Disk name"), "resource_group": ("EditableTextBox", "Resource group")}),
    "Update work queue item processing notes": ("Work queues", "WorkQueues.UpdateProcessingNotes", {}),
    "Update work queue item": ("Work queues", "WorkQueues.UpdateWorkQueueItem", {}),
    "Copy Excel worksheet": ("Excel", "Excel.CopyExcelWorksheet", {
        "worksheet_name": ("EditableTextBox", "Worksheet name"), "worksheet_new_name": ("EditableTextBox", "Worksheet new name")}),
    "If process": ("System", "If.System.IfProcess", {}),
    "Show desktop": ("Workstation", "Workstation.ShowDesktop", {}),
    "Get group info": ("Active Directory", "ActiveDirectory.GetGroupInfo", {}),
    "Get selected cell range from Excel worksheet": ("Excel", "Excel.GetSelectedCellRange", {}),
    "End region": ("Flow control", "LanguageConstructs.EndRegion", {}),
    "Get UI control": ("UI automation", "UIAutomation.GetUIControl", {}),
    "Hash text with key": ("Cryptography", "Cryptography.HashTextWithKey", {
        "text_to_hash": ("EditableTextBox", "Text to hash")}),
    "Close Outlook": ("Outlook", "Outlook.Close", {}),
    "Change working directory": ("FTP", "FTP.ChangeWorkingDirectory", {
        "set_working_directory_to": ("EditableTextBox", "Set working directory to")}),
    "Stop virtual machine": ("Azure", "Azure.StopVirtualMachine", {
        "virtual_machine_name": ("EditableTextBox", "Virtual machine name"),
        "resource_group": ("EditableTextBox", "Resource group")}),
    "Describe image": ("Microsoft cognitive", "MicrosoftCognitive.DescribeImageMicrosoft", {
        "image_file": ("EditableTextBox", "Image file"), "max_candidates": ("EditableTextBox", "Max candidates")}),
    "Move mouse to text on screen (OCR)": ("Mouse and keyboard", "MouseAndKeyboard.MoveMouseToTextOnScreenWithOCR", {
        "text_to_find": ("EditableTextBox", "Text to find"), "occurrence": ("EditableTextBox", "Occurrence")}),
    "Delete FTP file": ("FTP", "FTP.DeleteFiles", {"files_to_delete": ("EditableTextBox", "Files to delete")}),
    "Get screen resolution": ("Workstation", "Workstation.GetScreenResolution", {
        "monitor_number": ("EditableTextBox", "Monitor number")}),
    "Print document": ("Workstation", "Workstation.PrintDocument", {"document_to_print": ("EditableTextBox", "Document to print")}),
    "Rename object": ("Active Directory", "ActiveDirectory.RenameObject", {}),
    "Click download link on web page": ("Browser automation", "WebAutomation.ClickDownloadLink", {
        "destination_folder": ("EditableTextBox", "Destination folder")}),
    "Move object": ("Active Directory", "ActiveDirectory.MoveObject", {}),
    "Resize columns/rows in Excel worksheet": ("Excel", "Excel.ResizeColumnsOrRows", {
        "column": ("EditableTextBox", "Column")}),
    "Get window": ("UI automation", "UIAutomation.GetWindow", {}),
    "Insert XML element": ("XML", "XML.InsertElement", {
        "xpath_query": ("EditableTextBox", "XPath query"), "xml_element_to_insert": ("EditableTextBox", "XML element to insert")}),
    "Switch": ("Conditionals", "LanguageConstructs.Switch", {"value_to_check": ("EditableTextBox", "Value to check")}),
    "Stop service": ("Windows services", "Services.Stop", {}),
    "Start EC2 instance": ("AWS", "AWS.StartEC2Instance", {}),
    "Wait for mouse": ("Mouse and keyboard", "Wait.MouseAndKeyboard.WaitForMouse", {}),
    "Create FTP directory": ("FTP", "FTP.CreateDirectory", {}),
    "Press/release key": ("Mouse and keyboard", "MouseAndKeyboard.PressReleaseKey", {}),
    "Wait for service": ("Windows services", "Wait.Services.WaitForService", {}),
    "Wait for image": ("UI automation", "Wait.UIAutomation.WaitForImage", {
        "tolerance": ("EditableTextBox", "Tolerance")}),
    "Get column name on Excel worksheet": ("Excel", "Excel.GetColumnName", {
        "column_number": ("EditableTextBox", "Column number")}),
    "Detect language of text (Preview)": ("AI Builder (Preview)", "LanguageConstructs.LanguageDetection", {}),
    "Attach disk": ("Azure", "Azure.AttachDisk", {
        "virtual_machine_name": ("EditableTextBox", "Virtual machine name"),
        "vm_resource_group": ("EditableTextBox", "VM resource group"), "disk_name": ("EditableTextBox", "Disk name"),
        "disk_s_resource_group": ("EditableTextBox", "Disk's resource group")}),
    "Get password from CyberArk": ("CyberArk", "CyberArk.GetPassword", {}),
    "Test a desktop flow": ("Testing", "LanguageConstructs.RunTestFlow", {}),
    "Get keyboard identifier": ("Mouse and keyboard", "MouseAndKeyboard.GetKeyboardLayout", {}),
    "Run JavaScript function on web page": ("Browser automation", "WebAutomation.ExecuteJavascript", {}),
    "Classify Image": ("IBM cognitive", "IBMCognitive.ClassifyImageIBM", {
        "version_date": ("EditableTextBox", "Version date"), "instance_id": ("EditableTextBox", "Instance ID"),
        "image_file_path": ("EditableTextBox", "Image file path"), "owners": ("EditableTextBox", "Owners"),
        "classifier_ids": ("EditableTextBox", "Classifier IDs"), "threshold": ("EditableTextBox", "Threshold"),
        "language": ("EditableTextBox", "Language")}),
    "Loop condition": ("Loops", "LanguageConstructs.While", {
        "first_operand": ("EditableTextBox", "First operand"), "second_operand": ("EditableTextBox", "Second operand")}),
    "Run desktop flow": ("Run flow", "LanguageConstructs.RunFlow", {}),
})

ADAPTER_MATURITY = {
    "Set variable": "native_verified",
    "Wait": "native_verified",
    "Get current date and time": "native_verified",
    "Generate random number": "native_verified",
    "Display message": "native_verified",
}
ADAPTER_MATURITY.update({
    name: "native_compatibility_pending"
    for name in ADAPTERS
    if name not in ADAPTER_MATURITY
})
ADAPTER_MATURITY.update({
    name: "missing_mapping_evidence"
    for name in {
        "Convert custom object to JSON",
        "Merge data tables",
        "Join data tables",
        "Hash text",
        "Hash from file",
        "Write XML to file",
    }
})

ACTION_IDS = {
    "Set variable": "pad.action.a633c97a2e9e1fcfddd0",
    "Wait": "pad.action.d92bdc890816337fe6e9",
    "Get current date and time": "pad.action.419ced964b58581be4d9",
    "Generate random number": "pad.action.3f2a2b8489211fcf708e",
    "Display message": "pad.action.4004cd0409db6f0367b0",
    "Get files in folder": "pad.action.dd90cf251976a5ad025b",
    "Copy file(s)": "pad.action.fbb5e7da8870ae51e1e8",
    "Move file(s)": "pad.action.bbca913a3b1643635ef2",
    "Rename file(s)": "pad.action.f10153233540b61dd95a",
    "Delete file(s)": "pad.action.15d924ceb0e0de790c39",
    "If file exists": "pad.action.dce7b601d0f00de4c441",
    "Get file path part": "pad.action.53f1e6b2fe67439742e0",
    "Create folder": "pad.action.6f46decc2366df57efc9",
    "Delete folder": "pad.action.eec02b8644a15ea8dc0a",
    "If folder exists": "pad.action.6d02a6248c65a41460e4",
    "If": "pad.action.5275f1443c5ba63a5588",
    "Else if": "pad.action.cadf08adde09d70d8afc",
    "Else": "pad.action.761aa32dfd511863803c",
    "For each": "pad.action.41f9c83787b0bd8e0142",
    "Loop": "pad.action.9f2e49df8356ed7a206d",
    "Next loop": "pad.action.7adc8f8e930b16584bb8",
    "Exit loop": "pad.action.e9c1dc32d35cc2c94e29",
    "Increase variable": "pad.action.f0eb5b7e64d29ac5a809",
    "Create new list": "pad.action.06d162b52f0e0923812e",
    "Add item to list": "pad.action.f5970c2f660931ee18bf",
    "Split text": "pad.action.80387650332ed2045cc1",
    "Write text to file": "pad.action.f64398b0a7c37a5f407f",
    "Convert datetime to text": "pad.action.de22a99f7fba16009d96",
    "Label": "pad.action.2316754eea9050818f6f",
    "Go to": "pad.action.6348e31401cbb84b06c8",
    "Stop flow": "pad.action.1fbf2d51d9e3f771fbd6",
    "On block error": "pad.action.a0b09be03fb6a75a2009",
    "Get last error": "pad.action.7dfff499f97b86df595c",
}

ACTION_IDS.update({
    "Launch Excel": "pad.action.66a4a5d01b8500555135",
    "Read from Excel worksheet": "pad.action.c5aabc717c99500435dd",
    "Write to Excel worksheet": "pad.action.c13f13abaac3d2bc9afb",
    "Save Excel": "pad.action.f1d5371c3eef77fe12c7",
    "Close Excel": "pad.action.64abdb1a5712eaea02c9",
    "Set active Excel worksheet": "pad.action.e8a43110de193f21170f",
    "Get first free column/row from Excel worksheet": "pad.action.cb6c30c33e834d1b1f07",
    "Get all Excel worksheets": "pad.action.f80bf297c92c11574797",
    "Add new worksheet": "pad.action.4a8371466703f0a9c1df",
    "Get first free row on column from Excel worksheet": "pad.action.b85485c5aa99deaee514",
    "Read from CSV file": "pad.action.382dbb723dbe022f28e0",
    "Write to CSV file": "pad.action.b227e9b31906cb6e615e",
    "Read text from file": "pad.action.cbb315e6b47b17aee433",
    "Create new data table": "pad.action.eff44186f2d9c187dcbc",
    "Insert row into data table": "pad.action.cdca65a6df5f7cdd60ab",
    "Delete row from data table": "pad.action.054980f69d5ae4ae5f43",
    "Filter data table": "pad.action.61cddee60a2598557514",
    "Sort data table": "pad.action.3fafd2a0947558ff6e38",
    "Replace text": "pad.action.66c32445638fdea2c4bf",
    "Trim text": "pad.action.9870c3f2dc1e29c5727e",
    "Change text case": "pad.action.ca6641df9285b99d10be",
    "Get subtext": "pad.action.149b738b8f96220067a1",
    "Parse text": "pad.action.55ec3c2c8a367b4d5d6d",
    "Convert text to number": "pad.action.67b888d3d05059beda68",
    "Convert number to text": "pad.action.56c7951a9873cb99143d",
    "Add to datetime": "pad.action.a486353ccf2b3850df0a",
    "Subtract dates": "pad.action.5a6fa8997d4930c5140a",
    "Convert text to datetime": "pad.action.fab76c1d4365702bcfe1",
    "Remove duplicate items from list": "pad.action.db156118212ab92c4597",
    "Get subfolders in folder": "pad.action.63dcef5956794a195999",
})

ACTION_IDS.update({
    "Append line to text": "pad.action.fbba7044d5b86cfb9a74",
    "Create HTML content": "pad.action.03ef5ed604f71cc734d8",
    "Create random text": "pad.action.afa19538557218bc2f64",
    "Crop text": "pad.action.e9fead36cd3ae817cbb9",
    "Escape text for regular expression": "pad.action.6ca08b27b257afb60b7f",
    "Join text": "pad.action.f569972c1a6013973433",
    "Pad text": "pad.action.db51d362dace6ac08768",
    "Recognize entities in text": "pad.action.fc7d95455d777bcb56b4",
    "Reverse text": "pad.action.30610a9597f5861fcda4",
    "Clear data table": "pad.action.c07b5b0a8ea81eb5969f",
    "Clear list": "pad.action.ed2198b84dd0991f7e74",
    "Decrease variable": "pad.action.f5d5209d766464439aaa",
    "Filter list": "pad.action.839c9961fb69e28b9374",
    "Merge lists": "pad.action.61c7c994c322b786d351",
    "Remove item from list": "pad.action.671bb0515e985811e218",
    "Reverse list": "pad.action.eff2ef782e30daf854b0",
    "Shuffle list": "pad.action.125b003ece9b53edc090",
    "Sort list": "pad.action.0acca1672fd0f771374a",
    "Truncate number": "pad.action.978312d4038561b20078",
    "Convert Base64 to file": "pad.action.9b613babb8b46cc872dc",
    "Convert binary data to file": "pad.action.b3185bea1826da1d4ac7",
    "Convert file to Base64": "pad.action.5c200b8126aa5e4dbd39",
    "Convert file to binary data": "pad.action.a4dfdbb0676aa05f5b6c",
    "Copy folder": "pad.action.8e19a12f413a21fc7192",
    "Empty folder": "pad.action.9d7f115afb84219e4146",
    "Get special folder": "pad.action.dc6d7ed5d773ed042383",
    "Rename folder": "pad.action.64dbd2c379f0afa5e268",
    "Clear clipboard contents": "pad.action.3b3841f2111011d7255e",
    "Get clipboard text": "pad.action.22fa28319142de78a6be",
    "Set clipboard text": "pad.action.a8be12710689b7b00209",
})

ACTION_IDS.update({
    "Update data table item": "pad.action.14e58d05cb3cf32b25ea",
    "Delete duplicate rows from data table": "pad.action.c941cb4a17fd2c63bec1",
    "Delete empty rows from data table": "pad.action.94bc15fcfcdd22149dc9",
    "Delete column from data table": "pad.action.25ba34c1660f19540a5b",
    "Retrieve data table column into list": "pad.action.dd80691e6e1018e0ce17",
    "Find common list items": "pad.action.aadd3b985a668a4de651",
    "Subtract lists": "pad.action.686e502c647389f1ff68",
    "Convert JSON to custom object": "pad.action.debe166fec739f2711d7",
    "Convert data table to text": "pad.action.3757972eb9e3a3fe1a61",
    "Read from CSV text variable": "pad.action.9ef75ab77b063a727623",
    "Insert column into data table": "pad.action.534d2f10058b4b5b6ddc",
    "Merge data tables": "pad.action.a7e9a0f1d31f874dc2d7",
    "Convert custom object to JSON": "pad.action.adbb9419592b6f978cde",
    "Find or replace in data table": "pad.action.2230dec849945a109ce7",
    "Join data tables": "pad.action.922be209fe2f36e2907f",
    "Get temporary file": "pad.action.59b844b3cd18f33666ba",
    "Move folder": "pad.action.9e7ec7a022d3e6290d76",
    "Wait for file": "pad.action.2a274cd2b6e72f648434",
    "Zip files": "pad.action.9f4f15ef33fa9531f688",
    "Unzip files": "pad.action.2bedca9351a5d813f205",
    "Hash text": "pad.action.6b88f2ca804db334cc94",
    "Hash from file": "pad.action.6067e337ee1f41b654f4",
    "Extract text from PDF": "pad.action.7b4c3f3095dac735aa7b",
    "Extract PDF file pages to new PDF file": "pad.action.ad0b68d61c1c8f0f787e",
    "Merge PDF files": "pad.action.cbd40466dee0b01c2045",
    "Extract images from PDF": "pad.action.98c1cefc68cb21064bd6",
    "Extract tables from PDF": "pad.action.8b4f11420a35fc676bfa",
    "Read XML from file": "pad.action.3672676a8e4ef8739a51",
    "Execute XPath expression": "pad.action.c1c1e060ee8c0f1a5bd9",
    "Write XML to file": "pad.action.867d8d14a3b5ab4d6c91",
})

ACTION_IDS.update({
    "Run .NET script": "pad.action.0072da4baf58d12f4e14",
    "Wait for web page content": "pad.action.0220dc07048bb7b91c6a",
    "Get virtual machines": "pad.action.03f2f577e570c9abaf49",
    "Modify user": "pad.action.03f9681fe44a71c85e84",
    "Hover mouse over UI element in window": "pad.action.0412aedaff7dd1eec424",
    "Close terminal session": "pad.action.045ffad0203cdd8adc76",
    "Analyze text sentiment (Preview)": "pad.action.0540fb12550358ce2ebf",
    "Close SAP connection": "pad.action.06e3ce8704b8753a0377",
    "Hash from file with key": "pad.action.0714522006055a251cf6",
    "Create object": "pad.action.074f2b3c002303a781db",
    "Close SQL connection": "pad.action.09aa0c9abe79745d0196",
    "Landmark detection": "pad.action.0ad56bd4414973860fbf",
    "Throw custom error": "pad.action.0b88a1228ee6bd21af30",
    "Invoke FTP command": "pad.action.0baabfb096127fc4cfaa",
    "Close Access": "pad.action.0bdd923d4602b3f13696",
    "Move mouse to image": "pad.action.0c2a22ba8ae3dc472701",
    "Set screen resolution": "pad.action.0c4d96fbe60e7e77bcf2",
    "Create volume": "pad.action.0e3575257806c459a73a",
    "Retrieve email messages": "pad.action.0e63ce8b4eb4ad4918e5",
    "OCR": "pad.action.0ecd94791601beae999d",
    "Invoke LLM": "pad.action.101900d0dc4bd26884d9",
    "Run application": "pad.action.11d992609bc7a77b7665",
    "Safe search detection": "pad.action.11f6314dedc709d841ff",
    "Download file(s) from FTP": "pad.action.11fe94abc84b2a3d8a1b",
    "Save PowerPoint": "pad.action.12a4919281723b7a25d6",
    "Get available EC2 instances": "pad.action.132b3036a539d127cf23",
    "Close CMD session": "pad.action.139c89bfe28bef83cb8f",
    "Remove XML element": "pad.action.15b6e34c4e4f74dc8500",
    "Label detection": "pad.action.16cf74128ffa5e7595d9",
    "Send Exchange email message": "pad.action.17974fe74d937a2e9563",
    "Save Outlook email messages": "pad.action.17ad6e9792c43b73e349",
    "Get table range from Excel worksheet": "pad.action.1821a16307722fe0e4a6",
    "Take screenshot of UI element": "pad.action.182cfff09cefe4deee08",
    "Attach to running Excel": "pad.action.184d947634842b56fa32",
    "Delete disk": "pad.action.19eb6c25d8675af47498",
    "Update work queue item processing notes": "pad.action.1a647afe667fe787d08a",
    "Update work queue item": "pad.action.1b429c8c9b1117644314",
    "Copy Excel worksheet": "pad.action.1c3a5f5ec30afab4a45a",
    "If process": "pad.action.1d6f1dbb18bd6bd996f5",
    "Show desktop": "pad.action.1d92640ee5a14937fafb",
    "Get group info": "pad.action.1e4f0a0e6c63f91a39b9",
    "Get selected cell range from Excel worksheet": "pad.action.1e6cd7279ffe26556cc0",
    "End region": "pad.action.20e421385b0a2faba13d",
    "Get UI control": "pad.action.21a89521198284b8e32a",
    "Hash text with key": "pad.action.2416ed1fc6a31b48a88f",
    "Close Outlook": "pad.action.24954c39d89422bf0800",
    "Change working directory": "pad.action.253cd7b6d4ee7fcf2c1e",
    "Stop virtual machine": "pad.action.256b6d09c10549b14770",
    "Describe image": "pad.action.25f17f94379f5a316e3c",
    "Move mouse to text on screen (OCR)": "pad.action.264e95b1fac2b43223c9",
    "Delete FTP file": "pad.action.26c7f97f0d8e33ac7d93",
    "Get screen resolution": "pad.action.281f01e162c2ab85de99",
    "Print document": "pad.action.2833522b613e0603d9bf",
    "Rename object": "pad.action.289b54dc8b745da5514b",
    "Click download link on web page": "pad.action.28ac54ab335885fce2f4",
    "Move object": "pad.action.293d4fa2dd90fd933f51",
    "Resize columns/rows in Excel worksheet": "pad.action.29467ea487dc86df9b87",
    "Get window": "pad.action.29481e4bb09a79d84309",
    "Insert XML element": "pad.action.29ea827a8c95bebe0402",
    "Switch": "pad.action.2a0133b9e8fad9d673c9",
    "Stop service": "pad.action.2a2c70617bf2e7534afd",
    "Start EC2 instance": "pad.action.2b4dafd4b3a8ef86e2da",
    "Wait for mouse": "pad.action.2c497c4aaf80248cbd35",
    "Create FTP directory": "pad.action.2cfbb9eef281ae06a5e6",
    "Press/release key": "pad.action.2dc15eb99236d004f406",
    "Wait for service": "pad.action.2dee9fe37435ad80156a",
    "Wait for image": "pad.action.2e2a8cf3e1046a95e831",
    "Get column name on Excel worksheet": "pad.action.2ee5741e7c1ef58d4684",
    "Detect language of text (Preview)": "pad.action.2f05297a5a7baf46cda7",
    "Attach disk": "pad.action.2f5f122656ff1af534a2",
    "Get password from CyberArk": "pad.action.2fddc25df6c29b230a68",
    "Test a desktop flow": "pad.action.3085c6e5a91a1c52a4d1",
    "Get keyboard identifier": "pad.action.30cdcf97d6c5c343c19a",
    "Run JavaScript function on web page": "pad.action.30dff8e765dac1852380",
    "Classify Image": "pad.action.36ebf285eb2d95ed6b40",
    "Loop condition": "pad.action.37b7b1d24dc0be70fd60",
    "Run desktop flow": "pad.action.38095fb580382decab38",
})

def valid_flow_name(name):
    return 1 <= len(name) <= 80 and name == name.strip() and name.isprintable()

ACTION_SCHEMAS = {
    "Set variable": ({"variable", "value"}, set()),
    "Wait": ({"seconds"}, set()),
    "Get current date and time": (set(), set()),
    "Generate random number": ({"minimum", "maximum"}, set()),
    "Display message": ({"title", "message"}, {"auto_close_seconds"}),
    "Get files in folder": ({"folder"}, {"file_filter", "include_subfolders", "output_variable"}),
    "Copy file(s)": ({"source_files", "destination_folder"}, {"existing_file_behavior", "output_variable"}),
    "Move file(s)": ({"source_files", "destination_folder"}, {"existing_file_behavior", "output_variable"}),
    "Rename file(s)": ({"source_files", "new_filename"}, {"rename_mode", "keep_extension", "output_variable"}),
    "Delete file(s)": ({"source_files"}, {"access_denied_behavior"}),
    "If file exists": ({"file_path"}, {"condition"}),
    "Get file path part": ({"file_path"}, {
        "output_root", "output_directory", "output_name", "output_name_without_extension", "output_extension",
    }),
    "Create folder": ({"parent_folder", "folder_name"}, {"full_folder_path", "output_variable"}),
    "Delete folder": ({"folder_path"}, set()),
    "If folder exists": ({"folder_path"}, {"condition"}),
    "If": ({"first_operand", "second_operand"}, {"operator"}),
    "Else if": ({"first_operand", "second_operand"}, {"operator"}),
    "Else": (set(), set()),
    "For each": ({"collection"}, {"iteration_variable"}),
    "Loop": ({"start", "end", "increment"}, {"iteration_variable"}),
    "Next loop": (set(), set()),
    "Exit loop": (set(), set()),
    "Increase variable": ({"variable", "increment"}, set()),
    "Create new list": (set(), {"output_variable"}),
    "Add item to list": ({"item", "list"}, set()),
    "Split text": ({"text", "delimiter"}, {"times", "use_regular_expression", "regular_expression", "output_variable"}),
    "Write text to file": ({"file_path", "text"}, {"append", "encoding", "append_newline"}),
    "Convert datetime to text": ({"datetime"}, {"format", "output_variable"}),
    "Label": ({"name"}, set()),
    "Go to": ({"target_label"}, set()),
    "Stop flow": (set(), set()),
    "On block error": (set(), {"error_behavior", "error_route", "output_error_variable"}),
    "Get last error": (set(), {"output_variable"}),
}

ACTION_SCHEMAS.update({
    "Launch Excel": (set(), {"launch_mode", "workbook_path", "visible", "read_only", "excel_instance", "instance_variable"}),
    "Read from Excel worksheet": ({"excel_instance"}, {"worksheet", "worksheet_index", "read_mode", "start_column", "start_row",
                                                       "end_column", "end_row", "first_row_header", "get_as", "output_variable"}),
    "Write to Excel worksheet": ({"excel_instance", "value"}, {"worksheet", "worksheet_index", "column", "row", "write_mode",
                                                                "output_variable"}),
    "Save Excel": ({"excel_instance"}, {"save_mode", "destination_path", "file_format"}),
    "Close Excel": ({"excel_instance"}, {"save_or_discard"}),
    "Set active Excel worksheet": ({"excel_instance", "worksheet"}, {"worksheet_index"}),
    "Get first free column/row from Excel worksheet": ({"excel_instance"}, {"output_first_free_column", "output_first_free_row"}),
    "Get all Excel worksheets": ({"excel_instance"}, {"output_variable"}),
    "Add new worksheet": ({"excel_instance", "worksheet_name"}, {"placement"}),
    "Get first free row on column from Excel worksheet": ({"excel_instance", "column"}, {"output_variable"}),
    "Read from CSV file": ({"file_path"}, {"encoding", "delimiter", "custom_separator", "header", "output_variable"}),
    "Write to CSV file": ({"input_data_table", "file_path"}, {"encoding", "delimiter", "custom_separator", "header", "write_mode",
                                                                "append_or_overwrite"}),
    "Read text from file": ({"file_path"}, {"encoding", "read_mode", "output_variable"}),
    "Create new data table": (set(), {"column_definitions", "initial_rows", "output_variable"}),
    "Insert row into data table": ({"data_table", "row_values"}, {"row_position"}),
    "Delete row from data table": ({"data_table", "row_index"}, set()),
    "Filter data table": ({"data_table"}, {"column", "column_index", "operator", "operand", "conditions",
                                           "output_variable"}),
    "Sort data table": ({"data_table"}, {"column", "sort_direction", "output_variable"}),
    "Replace text": ({"text", "search_text", "replacement_text"}, {"use_regular_expression", "ignore_case",
                                                                     "match_selection", "output_variable"}),
    "Trim text": ({"text"}, {"trim_mode", "output_variable"}),
    "Change text case": ({"text"}, {"case_mode", "output_variable"}),
    "Get subtext": ({"text", "start_position", "length"}, {"output_variable"}),
    "Parse text": ({"text", "search_text"}, {"start_position", "use_regular_expression", "ignore_case", "first_occurrence_only",
                                               "output_position", "output_matched_text"}),
    "Convert text to number": ({"text"}, {"output_variable"}),
    "Convert number to text": ({"number"}, {"decimal_places", "use_thousands_separator", "output_variable"}),
    "Add to datetime": ({"datetime", "amount", "time_unit"}, {"output_variable"}),
    "Subtract dates": ({"start_datetime", "end_datetime", "difference_unit"}, {"output_variable"}),
    "Convert text to datetime": ({"text"}, {"format_mode", "custom_format", "output_variable"}),
    "Remove duplicate items from list": ({"list"}, {"ignore_case", "output_variable"}),
    "Get subfolders in folder": ({"parent_folder"}, {"folder_filter", "include_subfolders", "access_denied_behavior", "output_variable"}),
})

ACTION_SCHEMAS.update({
    "Append line to text": ({"text", "line"}, {"output_variable"}),
    "Create HTML content": (set(), {"output_variable"}),
    "Create random text": ({"minimum_length", "maximum_length"}, {
        "use_uppercase", "use_lowercase", "use_digits", "use_symbols", "output_variable"}),
    "Crop text": ({"text", "end_text"}, {"ignore_case", "output_variable"}),
    "Escape text for regular expression": ({"text"}, {"output_variable"}),
    "Join text": ({"list"}, {"separator", "output_variable"}),
    "Pad text": ({"text", "padding_text", "total_length"}, {"output_variable"}),
    "Recognize entities in text": ({"text"}, {"output_variable"}),
    "Reverse text": ({"text"}, {"output_variable"}),
    "Clear data table": ({"data_table"}, set()),
    "Clear list": ({"list"}, set()),
    "Decrease variable": ({"variable", "decrement"}, set()),
    "Filter list": ({"list"}, {"ignore_case", "output_variable"}),
    "Merge lists": ({"first_list", "second_list"}, {"output_variable"}),
    "Remove item from list": ({"list", "index"}, set()),
    "Reverse list": ({"list"}, set()),
    "Shuffle list": ({"list"}, set()),
    "Sort list": ({"list"}, {"sort_by_properties"}),
    "Truncate number": ({"number"}, {"output_variable"}),
    "Convert Base64 to file": ({"base64_text", "file_path"}, set()),
    "Convert binary data to file": ({"file_path"}, set()),
    "Convert file to Base64": ({"file_path"}, {"output_variable"}),
    "Convert file to binary data": ({"file_path"}, {"output_variable"}),
    "Copy folder": ({"source_folder", "destination_folder"}, {"output_variable"}),
    "Empty folder": ({"folder"}, set()),
    "Get special folder": (set(), {"special_folder", "output_variable"}),
    "Rename folder": ({"folder", "new_name"}, {"output_variable"}),
    "Clear clipboard contents": (set(), set()),
    "Get clipboard text": (set(), {"output_variable"}),
    "Set clipboard text": ({"text"}, set()),
})

ACTION_SCHEMAS.update({
    "Update data table item": ({"data_table", "column", "row", "new_value"}, set()),
    "Delete duplicate rows from data table": ({"data_table"}, set()),
    "Delete empty rows from data table": ({"data_table"}, set()),
    "Delete column from data table": ({"data_table", "column"}, set()),
    "Retrieve data table column into list": ({"data_table", "column"}, {"output_variable"}),
    "Find common list items": ({"first_list", "second_list"}, {"output_variable"}),
    "Subtract lists": ({"first_list", "second_list"}, {"output_variable"}),
    "Convert JSON to custom object": ({"json"}, {"output_variable"}),
    "Convert data table to text": ({"data_table"}, {"output_variable"}),
    "Read from CSV text variable": ({"csv_text"}, {"output_variable"}),
    "Insert column into data table": ({"data_table", "column"}, set()),
    "Merge data tables": ({"first_data_table", "second_data_table"}, set()),
    "Convert custom object to JSON": ({"custom_object"}, {"output_variable"}),
    "Find or replace in data table": ({"data_table", "search_text"}, {
        "replacement_text", "all_matches", "use_regular_expression", "match_case",
        "match_entire_cell", "output_variable"}),
    "Join data tables": ({"first_data_table", "second_data_table"}, {"output_variable"}),
    "Get temporary file": (set(), {"output_variable"}),
    "Move folder": ({"source_folder", "destination_folder"}, {"output_variable"}),
    "Wait for file": ({"file_path"}, set()),
    "Zip files": ({"archive_path", "files"}, {"archive_comment", "output_variable"}),
    "Unzip files": ({"archive_path", "destination_folder"}, {"include_mask", "exclude_mask"}),
    "Hash text": ({"text"}, {"algorithm", "encoding", "output_variable"}),
    "Hash from file": ({"file_path"}, {"algorithm", "encoding", "output_variable"}),
    "Extract text from PDF": ({"pdf_file"}, {"output_variable"}),
    "Extract PDF file pages to new PDF file": ({"pdf_file", "page_selection", "destination_pdf"}, {"output_variable"}),
    "Merge PDF files": ({"pdf_files", "destination_pdf"}, {"output_variable"}),
    "Extract images from PDF": ({"pdf_file", "image_names", "destination_folder"}, set()),
    "Extract tables from PDF": ({"pdf_file"}, {"output_variable"}),
    "Read XML from file": ({"file_path"}, {"output_variable"}),
    "Execute XPath expression": ({"xml_document", "xpath"}, {"get_first_value_only", "output_variable"}),
    "Write XML to file": ({"xml_document", "file_path", "indentation"}, {"format_xml"}),
})

ACTION_SCHEMAS.update({
    "Run .NET script": ({"references_to_be_loaded"}, set()),
    "Wait for web page content": (set(), {"check_ui_element_state"}),
    "Get virtual machines": ({"resource_group"}, {"output_variable"}),
    "Modify user": (set(), set()),
    "Hover mouse over UI element in window": (set(), set()),
    "Close terminal session": (set(), set()),
    "Analyze text sentiment (Preview)": (set(), set()),
    "Close SAP connection": (set(), set()),
    "Hash from file with key": ({"file_to_hash"}, {"output_variable"}),
    "Create object": (set(), set()),
    "Close SQL connection": (set(), set()),
    "Landmark detection": ({"image_file_path"}, {"output_variable"}),
    "Throw custom error": ({"error_message"}, set()),
    "Invoke FTP command": ({"ftp_command", "valid_reply_code_s"}, {"output_variable"}),
    "Close Access": (set(), set()),
    "Move mouse to image": (set(), {"output_variable", "send_a_click_after_moving_mouse"}),
    "Set screen resolution": ({"monitor_number", "monitor_width", "monitor_height", "monitor_bit_count", "monitor_frequency"}, set()),
    "Create volume": (set(), set()),
    "Retrieve email messages": ({"imap_server", "port", "user_name"}, {"output_variable", "enable_ssl", "accept_untrusted_certificates"}),
    "OCR": ({"image_file", "language", "detect_orientation"}, {"output_variable"}),
    "Invoke LLM": (set(), set()),
    "Run application": ({"application_path", "command_line_arguments", "working_folder"}, {"output_variable"}),
    "Safe search detection": ({"image_file"}, {"output_variable"}),
    "Download file(s) from FTP": ({"download_into_folder", "file_s_to_download"}, set()),
    "Save PowerPoint": (set(), set()),
    "Get available EC2 instances": (set(), set()),
    "Close CMD session": (set(), set()),
    "Remove XML element": ({"xpath_query"}, set()),
    "Label detection": ({"image_file"}, {"output_variable"}),
    "Send Exchange email message": ({"from", "sender_display_name", "to", "cc", "bcc", "subject", "body", "attachment_s"}, {"body_is_html"}),
    "Save Outlook email messages": ({"account", "email_message_s_to_save", "save_email_message_s_to"}, {"output_variable"}),
    "Get table range from Excel worksheet": ({"table_name"}, {"output_variable", "is_pivot"}),
    "Take screenshot of UI element": (set(), set()),
    "Attach to running Excel": (set(), {"output_variable"}),
    "Delete disk": ({"disk_name", "resource_group"}, set()),
    "Update work queue item processing notes": (set(), set()),
    "Update work queue item": (set(), set()),
    "Copy Excel worksheet": ({"worksheet_name", "worksheet_new_name"}, set()),
    "If process": (set(), {"from_user"}),
    "Show desktop": (set(), set()),
    "Get group info": (set(), set()),
    "Get selected cell range from Excel worksheet": (set(), {"output_variable"}),
    "End region": (set(), set()),
    "Get UI control": (set(), {"output_variable"}),
    "Hash text with key": ({"text_to_hash"}, {"output_variable"}),
    "Close Outlook": (set(), set()),
    "Change working directory": ({"set_working_directory_to"}, set()),
    "Stop virtual machine": ({"virtual_machine_name", "resource_group"}, set()),
    "Describe image": ({"image_file", "max_candidates"}, {"output_variable"}),
    "Move mouse to text on screen (OCR)": ({"text_to_find", "occurrence"}, {"output_variable", "is_regular_expression"}),
    "Delete FTP file": ({"files_to_delete"}, set()),
    "Get screen resolution": ({"monitor_number"}, {"output_variable"}),
    "Print document": ({"document_to_print"}, set()),
    "Rename object": (set(), set()),
    "Click download link on web page": ({"destination_folder"}, {"output_variable"}),
    "Move object": (set(), set()),
    "Resize columns/rows in Excel worksheet": ({"column"}, set()),
    "Get window": (set(), {"output_variable", "bring_window_to_front"}),
    "Insert XML element": ({"xpath_query", "xml_element_to_insert"}, set()),
    "Switch": ({"value_to_check"}, set()),
    "Stop service": (set(), set()),
    "Start EC2 instance": (set(), set()),
    "Wait for mouse": (set(), set()),
    "Create FTP directory": (set(), set()),
    "Press/release key": (set(), {"control", "alt", "shift", "win"}),
    "Wait for service": (set(), set()),
    "Wait for image": ({"tolerance"}, {"output_variable", "wait_for_all_images"}),
    "Get column name on Excel worksheet": ({"column_number"}, {"output_variable"}),
    "Detect language of text (Preview)": (set(), set()),
    "Attach disk": ({"virtual_machine_name", "vm_resource_group", "disk_name", "disk_s_resource_group"}, {"disk_is_managed"}),
    "Get password from CyberArk": (set(), set()),
    "Test a desktop flow": (set(), set()),
    "Get keyboard identifier": (set(), {"output_variable"}),
    "Run JavaScript function on web page": (set(), {"output_variable"}),
    "Classify Image": ({"version_date", "instance_id", "image_file_path", "owners", "classifier_ids", "threshold", "language"}, {"output_variable"}),
    "Loop condition": ({"first_operand", "second_operand"}, set()),
    "Run desktop flow": (set(), set()),
})

class ActionSpec(StrictModel):
    action: str
    parameters: dict[str, Annotated[str, Field(max_length=16384)]] = Field(default_factory=dict)
    @model_validator(mode="after")
    def check_fields(self):
        if self.action not in ACTION_SCHEMAS:
            raise ValueError("Unknown action.")
        expected, optional = ACTION_SCHEMAS[self.action]
        keys = set(self.parameters)
        if not expected <= keys <= expected | optional:
            raise ValueError(f"Required keys: {sorted(expected)}; optional keys: {sorted(optional)}")
        for value in self.parameters.values():
            validate_native_text(value, allow_empty=False)
        if self.action == "Set variable" and not re.fullmatch(r"[A-Za-z][A-Za-z0-9_]{0,63}", self.parameters["variable"]):
            raise ValueError("Variable must be a simple PAD identifier.")
        if self.action == "Wait" and (not self.parameters["seconds"].isdigit() or not 1 <= int(self.parameters["seconds"]) <= 60):
            raise ValueError("Wait must be 1-60 seconds.")
        if self.action == "Display message" and "auto_close_seconds" in self.parameters:
            n=self.parameters["auto_close_seconds"]
            if not n.isdigit() or not 1 <= int(n) <= 60:
                raise ValueError("Automatic message timeout must be 1-60 seconds.")
        if self.action == "Generate random number":
            a,b = self.parameters["minimum"],self.parameters["maximum"]
            if not a.isdigit() or not b.isdigit() or not 0 <= int(a) < int(b) <= 1000000:
                raise ValueError("Require 0 <= minimum < maximum <= 1000000.")
        if self.action == "Create random text":
            a,b = self.parameters["minimum_length"],self.parameters["maximum_length"]
            if not a.isdigit() or not b.isdigit() or not 0 <= int(a) <= int(b) <= 1000:
                raise ValueError("Random text length range must be 0 <= minimum <= maximum <= 1000.")
        toggle_names = {
            "include_subfolders", "keep_extension", "append", "append_newline",
            "use_regular_expression", "use_uppercase", "use_lowercase", "use_digits",
            "use_symbols", "ignore_case", "sort_by_properties", "all_matches",
            "match_case", "match_entire_cell", "get_first_value_only", "format_xml",
            "check_ui_element_state", "send_a_click_after_moving_mouse", "enable_ssl",
            "accept_untrusted_certificates", "body_is_html", "is_pivot", "from_user",
            "is_regular_expression", "bring_window_to_front", "disk_is_managed",
            "control", "alt", "shift", "win", "wait_for_all_images",
        }
        for key in toggle_names & keys:
            if self.parameters[key].casefold() not in {"on", "off", "true", "false", "yes", "no"}:
                raise ValueError(f"{key} must be a boolean value.")
        if "condition" in keys:
            if self.parameters["condition"].casefold() not in {"exists", "does_not_exist"}:
                raise ValueError("Condition must be exists or does_not_exist.")
        if self.action in {"If", "Else if"}:
            operator = self.parameters.get("operator", "equal")
            allowed = {"equal", "not_equal", "greater_than", "less_than",
                       "greater_than_or_equal", "less_than_or_equal", "starts_with", "contains"}
            if operator.casefold().replace(" ", "_").replace("-", "_") not in allowed:
                raise ValueError("Unsupported comparison operator.")
        if self.action in {"For each", "Loop"}:
            if "iteration_variable" in keys:
                name = self.parameters["iteration_variable"]
                if not re.fullmatch(r"%?[A-Za-z][A-Za-z0-9_]*%?", name):
                    raise ValueError("Iteration variable must be a simple variable name.")
        if self.action in {"Get files in folder", "Copy file(s)", "Move file(s)", "Rename file(s)",
                           "Delete file(s)", "Create folder", "Delete folder", "If file exists",
                           "If folder exists", "Write text to file", "Get file path part"}:
            for key in {"folder", "source_files", "destination_folder", "new_filename", "file_path",
                        "folder_path", "parent_folder", "folder_name", "text"} & keys:
                if not self.parameters[key].strip():
                    raise ValueError(f"{key} must not be blank.")
        if self.action in PHASE4_ACTION_NAMES:
            for key in {"data_table", "first_list", "second_list", "json", "csv_text",
                        "first_data_table", "second_data_table", "custom_object", "search_text",
                        "source_folder", "destination_folder", "file_path", "archive_path",
                        "files", "text", "pdf_file", "pdf_files", "destination_pdf",
                        "image_names", "destination_folder", "xml_document", "xpath"} & keys:
                if not self.parameters[key].strip():
                    raise ValueError(f"{key} must not be blank.")
        if self.action == "Loop":
            for key in ("start", "end", "increment"):
                value = self.parameters[key]
                if not (value.lstrip("+-").isdigit() or re.fullmatch(r"%[A-Za-z][A-Za-z0-9_.]*%", value)):
                    raise ValueError(f"{key} must be a numeric value or PAD expression.")
        toggle_keys = {
            "visible", "read_only", "first_row_header", "append", "append_newline",
            "ignore_case", "use_regular_expression", "first_occurrence_only",
            "use_thousands_separator", "include_subfolders", "header",
        }
        for key in toggle_keys & keys:
            if self.parameters[key].casefold() not in {"on", "off", "true", "false", "yes", "no"}:
                raise ValueError(f"{key} must be a boolean value.")
        for key in {"instance_variable", "output_variable", "output_first_free_column",
                    "output_first_free_row", "output_position", "output_matched_text"} & keys:
            name = self.parameters[key].strip()
            if not re.fullmatch(r"%?[A-Za-z][A-Za-z0-9_]*%?", name):
                raise ValueError(f"{key} must be a valid PAD variable name.")
        enum_options = {
            "launch_mode": {"launch_new", "open_existing"},
            "save_mode": {"save", "save_as"},
            "save_or_discard": {"save", "discard"},
            "worksheet": set(),
            "trim_mode": {"both", "leading", "trailing"},
            "case_mode": {"uppercase", "lowercase", "titlecase"},
            "format_mode": {"standard", "custom"},
            "append_or_overwrite": {"append", "overwrite"},
            "sort_direction": {"ascending", "descending"},
            "time_unit": {"year", "month", "week", "day", "hour", "minute", "second", "millisecond"},
            "difference_unit": {"day", "days", "hour", "hours", "minute", "minutes", "second", "seconds", "millisecond", "milliseconds"},
            "access_denied_behavior": {"fail", "skip", "continue"},
            "operator": {"equal", "not_equal", "greater_than", "less_than", "greater_than_or_equal", "less_than_or_equal", "contains", "starts_with"},
        }
        for key, allowed in enum_options.items():
            if key in keys and allowed:
                if self.parameters[key].casefold().replace(" ", "_").replace("-", "_") not in allowed:
                    raise ValueError(f"Unsupported {key}.")
        if "format_mode" in keys and self.parameters["format_mode"].casefold() == "custom" and "custom_format" not in keys:
            raise ValueError("custom_format is required when format_mode is custom.")
        if "launch_mode" in keys and self.parameters["launch_mode"].casefold() == "open_existing" and "workbook_path" not in keys:
            raise ValueError("workbook_path is required when launch_mode is open_existing.")
        if "delimiter" in keys and self.parameters["delimiter"].casefold() == "custom" and "custom_separator" not in keys:
            raise ValueError("custom_separator is required for a custom delimiter.")
        if "use_regular_expression" in keys and self.parameters["use_regular_expression"].casefold() in {"on", "true", "yes"}:
            if "regular_expression" not in keys and "search_text" not in keys:
                raise ValueError("regular_expression is required when use_regular_expression is enabled.")
        if self.action == "Read from Excel worksheet" and "read_mode" in keys:
            if self.parameters["read_mode"].casefold().replace(" ", "_").replace("-", "_") not in {
                "single_cell", "range", "entire_worksheet", "first_row_header"
            }:
                raise ValueError("Unsupported read_mode.")
        if self.action == "Write to Excel worksheet" and "write_mode" in keys:
            if self.parameters["write_mode"].casefold().replace(" ", "_").replace("-", "_") not in {"value", "data_table"}:
                raise ValueError("Unsupported write_mode.")
        if self.action == "Read text from file" and "read_mode" in keys:
            if self.parameters["read_mode"].casefold().replace(" ", "_").replace("-", "_") not in {"text", "lines", "entire_file"}:
                raise ValueError("Unsupported read_mode.")
        if self.action in {"Read from CSV file", "Write to CSV file"} and "write_mode" in keys:
            if self.parameters["write_mode"].casefold().replace(" ", "_").replace("-", "_") not in {"overwrite", "append"}:
                raise ValueError("Unsupported write_mode.")
        if "worksheet_index" in keys and "worksheet" in keys:
            raise ValueError("Choose worksheet name or worksheet index, not both.")
        if self.action in {"Hash text", "Hash from file"} and {"algorithm", "encoding"} & keys:
            raise ValueError("Hash algorithm and encoding controls require additional native verification.")
        if self.action == "Convert custom object to JSON" and "custom_object" in keys:
            raise ValueError("Custom object input control was not observed; native mapping is blocked.")
        if self.action == "Write XML to file" and "xml_document" in keys:
            raise ValueError("XML document input control was not observed; native mapping is blocked.")
        if self.action in {"Merge data tables", "Join data tables"}:
            unsupported = keys - ({"first_data_table", "second_data_table", "output_variable"} if
                                  self.action == "Join data tables" else
                                  {"first_data_table", "second_data_table"})
            if unsupported:
                raise ValueError("Join and merge criteria require additional native verification.")
        if "row_position" in keys:
            value = self.parameters["row_position"]
            if not (value.isdigit() or value.casefold() in {"first", "last", "top", "bottom", "end"}
                    or re.fullmatch(r"%[^%\r\n]+%", value)):
                raise ValueError("row_position must be a numeric index or PAD expression.")
        for key in {"start_position", "length", "row_index", "decimal_places",
                    "minimum_length", "maximum_length", "total_length", "index",
                    "decrement", "row", "indentation"} & keys:
            value = self.parameters[key]
            if not (value.isdigit() or re.fullmatch(r"%[^%\r\n]+%", value)):
                raise ValueError(f"{key} must be a non-negative number or PAD expression.")
        for key in {"amount"} & keys:
            value = self.parameters[key]
            if not (re.fullmatch(r"[+-]?[0-9]+(?:\.[0-9]+)?", value)
                    or re.fullmatch(r"%[^%\r\n]+%", value)):
                raise ValueError("amount must be a number or PAD expression.")
        return self

class FlowSpec(StrictModel):
    name: str = Field(min_length=1,max_length=80)
    actions: list[ActionSpec] = Field(min_length=1,max_length=200)
    save_draft: bool = True
    @model_validator(mode="after")
    def check_name(self):
        if not valid_flow_name(self.name):
            raise ValueError("Use a printable name of up to 80 characters without surrounding whitespace.")
        return self

class BatchActionSpec(StrictModel):
    step_id: Annotated[str, Field(min_length=1, max_length=128)]
    action: ActionSpec
    before_index: Annotated[int, Field(ge=1)] | None = None
    parent_step_id: Annotated[str, Field(min_length=1, max_length=128)] | None = None
    branch: Literal["main","if","else","loop","error"] | None = None

def fail(code, message):
    raise PadError(code,message)


def structural_delta(before, after, inserted_actions, before_index=None):
    """Verify that the live canvas changed only by the expected action rows."""
    before_names = [row["action"] for row in before]
    after_names = [row["action"] for row in after]
    index = len(before_names) if before_index is None else max(0, int(before_index))
    if index > len(before_names):
        return False
    expected = before_names[:index] + list(inserted_actions) + before_names[index:]
    return after_names == expected

def candidates(root, kind=None, aid=None, name=None):
    nodes = root.descendants(control_type=kind) if kind else root.descendants()
    return [x for x in nodes if (aid is None or x.element_info.automation_id == aid)
            and (name is None or x.element_info.name == name)]

def one(root, kind=None, aid=None, name=None):
    items = candidates(root,kind,aid,name)
    if len(items) != 1:
        fail("UI_AMBIGUOUS", f"Expected one live {kind} {aid or name}; found {len(items)}.")
    return items[0]

def wait_for(fn, timeout=7):
    end = time.monotonic()+timeout
    while time.monotonic()<end:
        result = fn()
        if result:
            return result
        time.sleep(.15)
    fail("POSTCONDITION_TIMEOUT","Expected UI state not observed. Inspect PAD before retrying.")

class Authoring:
    def __init__(self, windows, settings):
        self.windows,self.settings = windows,settings
        from .kb_guard import KBGuard
        from .knowledge import KnowledgeBase
        self.guard = KBGuard(KnowledgeBase())
        self.drafts = {}
        self.created = {}  # process lifetime only; no guessed native flow IDs
        self.restored = {}  # explicitly reauthorized after restart; still exact-window scoped
        self.native_drafts = {}
        self.saved_reviews = {}
        self.pending_reopens = {}
        self.batch_receipts = {}
        self.checkpoints = Checkpoints()

    def compatibility(self, hwnd):
        root,meta,_ = self._designer(hwnd)
        version = meta["pad_version"]
        groups = {
            "inventory": [("List","ProgramItemsListBoxActions"), ("Text","ProgramDetailsStatusBarItem"),
                          ("TabItem","BottomPanelErrorsTab"), ("StatusBar","StatusBar")],
            "library": [("Edit","SearchActionsSearchBox"), ("Tree","ActionsTreeView")],
            "save": [("Custom","SaveDraftFlowButton")],
            "run": [("SplitButton","StartFlowButton")],
            "stop": [("Custom","StopFlowButton")],
        }
        checks = {}
        for feature, controls in groups.items():
            counts = {aid: len(candidates(root,kind,aid)) for kind,aid in controls}
            checks[feature] = {"unique": all(n == 1 for n in counts.values()), "matches": counts}
        return {"pad_version": version, "tested_version": TESTED_VERSION,
                "mode": "tested" if version == TESTED_VERSION else "adaptive",
                "controls": checks, "note": "Visible controls only. Operations recheck scope, state and exact targets."}

    def _policy(self,name):
        if not valid_flow_name(name) or not self.settings.can_write(TITLE+name,"PAD.Designer.exe"):
            fail("WRITE_DISABLED","Local write configuration must allow this designer title.")

    def _designer(self, hwnd, write=False, confirm=False):
        root,meta=self.windows.window(hwnd)
        meta = dict(meta, pad_version=file_version(meta["exe"]))
        title=meta["title"]
        if meta["process_name"].casefold()!="pad.designer.exe" or not title.startswith(TITLE):
            fail("NOT_DESIGNER","Select a PAD designer window.")
        name=title[len(TITLE):]
        if write:
            self._policy(name)
            if not confirm:
                fail("CONFIRM_REQUIRED","Explicit confirmation is required for native changes.")
        return root,meta,name

    def _focus(self, root):
        import win32gui
        root.set_focus()
        deadline = time.monotonic() + 1
        while win32gui.GetForegroundWindow() != root.handle and time.monotonic() < deadline:
            time.sleep(.05)
        if win32gui.GetForegroundWindow()!=root.handle:
            fail("NOT_FOREGROUND","Could not bring the exact PAD window to the foreground.")

    def _foreground(self, root):
        import win32gui
        if win32gui.GetForegroundWindow()!=root.handle:
            fail("NOT_FOREGROUND","PAD lost foreground; no further input sent.")

    def _click(self, root, control, double=False):
        import win32gui, win32con
        self._foreground(root)
        if not control.is_visible() or not control.is_enabled():
            fail("CONTROL_UNAVAILABLE","Native control is not visible and enabled.")
        r=control.rectangle()
        hit=win32gui.WindowFromPoint(((r.left+r.right)//2,(r.top+r.bottom)//2))
        if not hit or win32gui.GetAncestor(hit,win32con.GA_ROOT)!=root.handle:
            fail("OBSCURED","Target is not inside the foreground PAD window.")
        (control.double_click_input if double else control.click_input)()

    def _edit(self, dialog, control, value):
        self._foreground(dialog)
        if not control.is_visible() or not control.is_enabled():
            fail("CONTROL_UNAVAILABLE", "Native field is not visible and enabled.")
        self._click(dialog,control)
        self._foreground(dialog)
        assign_value(control, value)

    def _bind_output_variable(self, dialog, name):
        if not name:
            return
        controls=candidates(dialog,"Edit","ActionDialogVariableEditableTextBox")
        if len(controls)==1:
            self._edit(dialog,controls[0],name)
            return
        controls=candidates(dialog,"Edit","VariableEditableTextBox")
        if len(controls)==1:
            self._edit(dialog,controls[0],name)
            return
        fail("OUTPUT_CONTROL_AMBIGUOUS","Could not uniquely resolve the native output variable control.")

    def _bind_multiple_output_variables(self, dialog, names):
        controls=candidates(dialog,"Edit","ActionDialogVariableEditableTextBox")
        if len(controls)!=len(names):
            fail("OUTPUT_CONTROL_AMBIGUOUS",
                 f"Expected {len(names)} native output controls; found {len(controls)}.")
        for control,name in zip(controls,names):
            self._edit(dialog,control,name)

    def _bind_toggle(self, dialog, label, value):
        controls=candidates(dialog,"Button","BooleanArgumentTemplateToggleButton",label)
        if len(controls)!=1:
            fail("UI_AMBIGUOUS",f"Could not uniquely resolve toggle {label}.")
        desired=value.casefold() in {"on","true","yes"}
        try:
            selected=bool(controls[0].get_toggle_state())
        except Exception:
            selected=None
        if selected is not None and selected != desired:
            self._click(dialog,controls[0])

    def _dialog(self, root, name=None):
        items=candidates(root,"Window","DialogWindow")
        if name is not None:
            items=[x for x in items if x.element_info.name==name]
        if len(items)>1:
            fail("UI_AMBIGUOUS","Multiple PAD action dialogs detected.")
        return items[0] if items else None

    @staticmethod
    def _canvas_items(canvas):
        """Read the current UIA canvas without assuming every row is in view."""
        return [x for x in canvas.children() if x.element_info.control_type == "ListItem"]

    @staticmethod
    def _row_details(row, index):
        texts = row.descendants(control_type="Text")
        titles = [x.element_info.name for x in texts if x.element_info.automation_id in
                  ("ProgramItemTemplateFriendlyNameTextBlock", "ProgramItemTemplateActionTitle")]
        return {"index": index,
                "action": titles[0] if len(titles) == 1 else row.element_info.name,
                "native_label": row.element_info.name,
                "visible_details": [x.element_info.name for x in texts]}

    def _canvas_inventory(self, canvas, count, runtime_ids=None):
        """Scan PAD's virtualized list by UIA ScrollPattern, restoring its position.

        Do not manufacture unseen rows or rely on row indices relative to a
        viewport. A complete inventory requires a unique contiguous sequence
        matching the designer's independently reported action count.
        """
        rows = self._canvas_items(canvas)
        if count and rows and self._canvas_position(rows[0], count):
            indexed = self._indexed_canvas_inventory(canvas, count, rows, runtime_ids)
            if indexed is not None:
                return indexed
        initial = [self._row_details(row, i + 1) for i, row in enumerate(rows)]
        if count is None or count <= len(rows):
            if count is None or all(row["visible_details"] for row in initial):
                if runtime_ids is not None:
                    runtime_ids[:] = [tuple(row.element_info.runtime_id) for row in rows]
                return initial
        try:
            scroll = canvas.iface_scroll
            first_position = float(scroll.CurrentVerticalScrollPercent)
            if first_position < 0:
                return [self._row_details(row, i + 1) for i, row in enumerate(rows)]
        except Exception:
            return [self._row_details(row, i + 1) for i, row in enumerate(rows)]
        # ScrollPattern works without coordinate clicks and avoids focus stealing.
        # UIA enumeration sometimes reports partially clipped rows at both edges.
        # Adjacent viewport lists are merged only when their shared row signatures
        # form an unambiguous overlap. A repeated ambiguous sequence is rejected.
        pages = []
        details = {}
        def page():
            result = []
            for i, control in enumerate(self._canvas_items(canvas), 1):
                key = tuple(control.element_info.runtime_id)
                row = details.get(key)
                if row is None:
                    row = self._row_details(control, i)
                if row["visible_details"]:
                    if row["native_label"] != control.element_info.name:
                        raise ValueError("A native row was recycled while scanning.")
                    details[key] = row
                    result.append((key, row))
            return result
        try:
            requested = 0.0
            for _ in range(max(4, min(count * 3, 600))):
                scroll.SetScrollPercent(-1, requested)
                time.sleep(.15)
                current = page()
                if not current:
                    break
                sig = tuple(key for key, _ in current)
                if not pages or pages[-1][0] != sig:
                    pages.append((sig, current))
                if requested >= 100:
                    break
                requested = min(100.0, requested + max(100 / count, min(25.0, 100 / 2 * len(current) / count)))
        except Exception:
            return [self._row_details(row, i + 1) for i, row in enumerate(rows)]
        finally:
            try:
                scroll.SetScrollPercent(-1, first_position)
            except Exception:
                pass
        if not pages:
            return []
        merged = list(pages[0][1])
        for _, current in pages[1:]:
            prev = [key for key, _ in merged]
            nxt = [key for key, _ in current]
            overlaps = [n for n in range(1, min(len(prev), len(nxt)) + 1)
                        if prev[-n:] == nxt[:n]]
            if not overlaps:
                return [self._row_details(row, i + 1) for i, row in enumerate(rows)]
            overlap = max(overlaps)
            if len(set(prev + nxt[overlap:])) != len(prev) + len(nxt) - overlap:
                return [self._row_details(row, i + 1) for i, row in enumerate(rows)]
            merged.extend(current[overlap:])
            if len(merged) > count:
                return [self._row_details(row, i + 1) for i, row in enumerate(rows)]
        if runtime_ids is not None:
            runtime_ids[:] = [key for key, _ in merged]
        return [dict(row, index=i + 1) for i, (_, row) in enumerate(merged)]

    @staticmethod
    def _canvas_position(control, count):
        try:
            element = control.element_info.element
            position = element.GetCurrentPropertyValue(30152)  # UIA_PositionInSetPropertyId
            size = element.GetCurrentPropertyValue(30153)  # UIA_SizeOfSetPropertyId
            if size == count and isinstance(position, int) and 1 <= position <= count:
                return position
        except Exception:
            pass
        return None

    def _indexed_canvas_inventory(self, canvas, count, initial, runtime_ids):
        indexed = {}

        def collect(controls):
            for control in controls:
                position = self._canvas_position(control, count)
                if position is None or position in indexed:
                    continue
                row = self._row_details(control, position)
                if row["visible_details"]:
                    indexed[position] = (row, tuple(control.element_info.runtime_id))

        collect(initial)
        if len(indexed) < count:
            try:
                scroll = canvas.iface_scroll
                original = float(scroll.CurrentVerticalScrollPercent)
                if original < 0:
                    return None
                step = max(100 / count, min(25.0, 40 * len(initial) / count))
                percent = 0.0
                try:
                    while len(indexed) < count:
                        scroll.SetScrollPercent(-1, percent)
                        time.sleep(.15)
                        collect(self._canvas_items(canvas))
                        if percent == 100:
                            break
                        percent = min(100.0, percent + step)
                finally:
                    scroll.SetScrollPercent(-1, original)
            except Exception:
                return None
        if len(indexed) != count:
            return None
        ordered = [indexed[i] for i in range(1, count + 1)]
        if runtime_ids is not None:
            runtime_ids[:] = [key for _, key in ordered]
        return [row for row, _ in ordered]

    def select_canvas_action(self, canvas, state, index):
        """Select a 1-based action index even when PAD virtualizes canvas rows."""
        expected=state["actions"]
        if not 1 <= index <= len(expected) or not state["complete_single_subflow"]:
            fail("INVALID_ACTION_INDEX", "Target row is outside the verified flow inventory.")
        def signature(item):
            return (item["action"], item["native_label"], tuple(item["visible_details"]))
        whole=[signature(item) for item in expected]
        cache = getattr(self, "_canvas_row_ids", None)
        if cache and cache[0] == state["hwnd"] and cache[1] == expected:
            target_id = cache[2][index - 1]
            try:
                scroll = canvas.iface_scroll
                position = 100 * (index - 1) / max(1, len(expected) - 1)
                if float(scroll.CurrentVerticalScrollPercent) >= 0:
                    scroll.SetScrollPercent(-1, position)
                    time.sleep(.15)
                for control in self._canvas_items(canvas):
                    if tuple(control.element_info.runtime_id) == target_id:
                        if signature(self._row_details(control, index)) != whole[index - 1]:
                            break
                        control.select()
                        if not control.is_selected():
                            fail("SELECTION_UNVERIFIED","PAD did not select the targeted native row.")
                        return
            except PadError:
                raise
            except Exception:
                pass
        try:
            scroller=canvas.iface_scroll
            first=float(scroller.CurrentVerticalScrollPercent)
            if first < 0:
                raise AttributeError("Vertical scrolling unavailable")
            scroller.SetScrollPercent(-1, 0)
            time.sleep(.15)
        except Exception:
            scroller=None
        visited=set()
        try:
            for _ in range(max(2, min(len(expected)*3, 600))):
                realized=[(control, self._row_details(control, i+1))
                          for i,control in enumerate(self._canvas_items(canvas))]
                realized=[(control, row) for control,row in realized if row["visible_details"]]
                controls=[control for control,_ in realized]
                page=[signature(row) for _,row in realized]
                if not page:
                    break
                candidates=[offset for offset in range(len(whole)-len(page)+1)
                            if whole[offset:offset+len(page)]==page]
                if len(candidates)==1:
                    offset=candidates[0]
                    target=index-1-offset
                    if 0 <= target < len(controls):
                        control=controls[target]
                        control.select()
                        if not control.is_selected():
                            fail("SELECTION_UNVERIFIED","PAD did not select the targeted native row.")
                        return
                if scroller is None:
                    break
                position=float(scroller.CurrentVerticalScrollPercent)
                key=(round(position,4),tuple(page))
                if key in visited or position >= 100:
                    break
                visited.add(key)
                scroller.Scroll(2,4)  # Keep adjacent viewport inventories overlapping.
                time.sleep(.05)
        except PadError:
            raise
        except Exception:
            pass
        finally:
            # Successful selection stays in view, so do not restore scroll here.
            pass
        fail("ROW_NOT_ADDRESSABLE",
             "Could not uniquely locate the requested action row in the scrollable PAD canvas.")
    def _snapshot(self, root,meta):
        canvas=one(root,"List","ProgramItemsListBoxActions")
        details=one(root,"Text","ProgramDetailsStatusBarItem")
        labels=[x.element_info.name for x in details.children()]
        counts=[int(m.group(1)) for t in labels if (m:=re.fullmatch(r"(\d+) Actions?",t))]
        subs=[int(m.group(1)) for t in labels if (m:=re.fullmatch(r"(\d+) Subflows?",t))]
        err=one(root,"TabItem","BottomPanelErrorsTab").element_info.name
        m=re.fullmatch(r"Errors list \((\d+)\)",err)
        status=one(root,"StatusBar","StatusBar")
        states=[x.element_info.name for x in status.descendants(control_type="Text")
                if x.element_info.automation_id.startswith("Flow_status_")]
        count=counts[0] if len(counts)==1 else None
        runtime_ids = []
        items=self._canvas_inventory(canvas,count,runtime_ids)
        # A dialog closing can leave recycled rows temporarily unrealized.
        if count is not None and subs == [1]:
            for _ in range(2):
                if count == len(items) and all(item["visible_details"] for item in items):
                    break
                time.sleep(.25)
                runtime_ids.clear()
                items=self._canvas_inventory(canvas,count,runtime_ids)
        complete=count==len(items) and subs==[1] and all(item["visible_details"] for item in items)
        self._canvas_row_ids = (meta["hwnd"], items, runtime_ids) if complete and len(runtime_ids) == len(items) else None
        return {"hwnd":meta["hwnd"],"title":meta["title"],"actions":items,
                "action_count":count,"subflow_count":subs[0] if len(subs)==1 else None,
                "complete_single_subflow":complete,"error_count":int(m.group(1)) if m else None,
                "designer_status":states[0] if len(states)==1 else None}
    def inventory(self,hwnd):
        root,meta,_=self._designer(hwnd)
        return self._snapshot(root,meta)

    def semantic_check(self, hwnd, meta, name, state, extra=None):
        from .semantic import existing
        return existing(self, hwnd, meta, name, state, extra)

    def _check_native_draft_action(self, spec):
        from .semantic import catalog, resolve, fields as documented_fields
        records = catalog(self.guard.kb)
        item = resolve(records, ADAPTERS[spec.action][1])
        if spec.action not in {"Set variable","Wait","Get current date and time","Generate random number","Display message"}:
            return {"draft_only": True, "execution_eligible": False,
                    "action_id": item["action_id"],
                    "native_evidence": item.get("verification_status", "unknown")}
        known = documented_fields(item)
        for key, selector in ADAPTERS[spec.action][2].items():
            if key == "variable":
                continue
            field = known.get(selector)
            if (not field or field.get("direction") != "input"
                    or field.get("control_type") != "ControlType.Edit"):
                fail("KB_VERIFICATION_REQUIRED", "Structured draft field does not match the documented input control.")
        if "auto_close_seconds" in spec.parameters:
            if ("BooleanArgumentTemplateToggleButton", "Close message box automatically:") not in known:
                fail("KB_VERIFICATION_REQUIRED", "Automatic close is not documented for this action.")
        return {"draft_only": True, "execution_eligible": False,
                "action_id": item["action_id"]}

    def remember_native_draft(self, meta, state, *, already_observed=False):
        if self.windows is not None and hasattr(self.windows,"window"):
            live_root,live_meta=self.windows.window(meta["hwnd"])
            identity=("hwnd","pid","process_created","title")
            if any(live_meta.get(key)!=meta.get(key) for key in identity):
                fail("NATIVE_DRAFT_UNVERIFIED","Designer identity changed before recording native draft evidence.")
            if not already_observed:
                state=self._snapshot(live_root,live_meta)
        if (state.get("hwnd") != meta.get("hwnd") or state.get("title") != meta.get("title")
                or not state.get("complete_single_subflow") or state.get("error_count") != 0
                or state.get("action_count") != len(state.get("actions", []))):
            fail("NATIVE_DRAFT_UNVERIFIED", "Native draft evidence requires a complete, error-free live inventory.")
        self.native_drafts[meta["hwnd"]] = {
            "hwnd": meta["hwnd"], "pid": meta["pid"],
            "process_created": meta["process_created"], "title": meta["title"],
            "digest": snapshot_digest(state["actions"]),
        }
        return True

    def is_native_draft(self, hwnd, meta, state):
        marker = getattr(self, "native_drafts", {}).get(hwnd)
        return bool(marker
                    and marker["hwnd"] == hwnd == meta.get("hwnd") == state.get("hwnd")
                    and marker["pid"] == meta.get("pid")
                    and marker["process_created"] == meta.get("process_created")
                    and marker["title"] == meta.get("title") == state.get("title")
                    and state.get("complete_single_subflow")
                    and state.get("error_count") == 0
                    and state.get("action_count") == len(state.get("actions", []))
                    and marker["digest"] == snapshot_digest(state.get("actions", [])))

    def audit(self, hwnd):
        root, meta, name = self._designer(hwnd)
        state = self.validate(hwnd)
        try:
            state["semantic"] = self.semantic_check(hwnd, meta, name, state)
        except PadError as exc:
            state["semantic"] = {"ok": False, "error": {"code": exc.code, "message": exc.message}}
        state["passes_semantic_checks"] = state["passes_visible_checks"] and state["semantic"]["ok"]
        root,meta,_ = self._designer(hwnd)
        state["native_draft_save_available"] = self.is_native_draft(hwnd,meta,state)
        return state

    def validate(self,hwnd):
        state=self.inventory(hwnd)
        state["passes_visible_checks"]=state["complete_single_subflow"] and state["error_count"]==0
        root,meta,_=self._designer(hwnd)
        state["native_draft_save_available"]=self.is_native_draft(hwnd,meta,state)
        state["note"]="Visible single-subflow inventory and PAD Errors list only; not runtime validation."
        return state

    def check_plan_prefix(self, hwnd, spec, meta, state):
        if meta["title"] != TITLE + spec.name:
            fail("PLAN_NAME_MISMATCH","The live designer title must exactly match the requested flow name.")
        if (not state["complete_single_subflow"] or state["action_count"] != len(state["actions"])
                or state["error_count"] != 0):
            fail("FLOW_STATE_UNVERIFIED","A complete single-subflow inventory with zero visible errors is required.")
        count=state["action_count"]
        if count > len(spec.actions):
            fail("PLAN_PREFIX_TOO_LONG","Existing action count exceeds the requested structured plan.")
        if hwnd in self.restored:
            fail("PLAN_EVIDENCE_UNAVAILABLE","Restored execution markers cannot prove structured plan parameters.")
        if hwnd in self.native_drafts:
            fail("PLAN_EVIDENCE_UNAVAILABLE","Generic native draft markers cannot prove structured plan parameters.")
        provenance=self.created.get(hwnd)
        if not provenance or provenance[:2] != (meta["process_created"],state["actions"]):
            provenance=self.drafts.get(hwnd)
        if not provenance or provenance[:2] != (meta["process_created"],state["actions"]):
            fail("PLAN_EVIDENCE_UNAVAILABLE","Resume requires current-session structured authoring evidence.")
        authored=provenance[2]
        if len(authored) != count:
            fail("PLAN_EVIDENCE_UNAVAILABLE","Session parameter evidence does not cover the full visible action prefix.")
        expected=[action.model_dump() for action in spec.actions[:count]]
        if authored != expected:
            fail("PLAN_PARAMETERS_CHANGED","Existing authored parameters do not exactly match the requested plan prefix.")
        from .semantic import validate
        proof=validate(self.guard.kb,authored,state["actions"])
        return {"verified_prefix_count":count,"remaining_actions":[
                    action.model_dump() for action in spec.actions[count:]],
                "semantic":proof}

    def plan_inventory(self, hwnd, spec):
        root,meta,name=self._designer(hwnd)
        if self._dialog(root):
            fail("DIALOG_OPEN","Close the active action dialog before resuming a structured plan.")
        state=self._snapshot(root,meta)
        prefix=self.check_plan_prefix(hwnd,spec,meta,state)
        return {**state,**prefix}

    def _console(self):
        consoles=[x for x in self.windows.list_windows()
                  if x["title"]=="Power Automate"
                  and x["process_name"].casefold()=="pad.console.host.exe"]
        if len(consoles)!=1:
            fail("CONSOLE_AMBIGUOUS","Require exactly one visible PAD console.")
        root,meta=self.windows.window(consoles[0]["hwnd"])
        if meta["title"]!="Power Automate" or meta["process_name"].casefold()!="pad.console.host.exe":
            fail("CONSOLE_CHANGED","PAD console identity changed.")
        return root,meta

    def _console_rows(self,root):
        grids=candidates(root,"DataGrid","MyFlowsListGrid")
        if len(grids)!=1:
            fail("FLOWS_GRID_UNAVAILABLE","Open PAD console Flows > My flows, then inspect again.")
        grid=grids[0]
        rows=[x for x in grid.children() if x.element_info.control_type=="DataItem"]
        result=[]
        for row in rows:
            names=candidates(row,"Text","FlowNameTextBox")
            if len(names)==1 and names[0].element_info.name:
                result.append((names[0].element_info.name,row,names[0]))
        return result

    def list_console_flows(self,query=""):
        root,meta=self._console()
        rows=self._console_rows(root)
        names=[name for name,_,_ in rows if query.casefold() in name.casefold()]
        return {"console_hwnd":meta["hwnd"],"visible_names":names,
                "visible_count":len(names),"complete_inventory":False,
                "note":"Only currently rendered My flows rows. Search, filters, pagination and virtualization may hide other flows. No edits."}

    def show_my_flows(self,confirm=False):
        if not confirm:
            fail("CONFIRM_REQUIRED","Explicit confirmation is required to select the PAD console Flows tab.")

        root,meta=self._console()
        hwnd=meta.get("hwnd")
        pid=meta.get("pid")
        process_created=meta.get("process_created")
        if not isinstance(hwnd,int) or hwnd<=0 or not isinstance(pid,int) or pid<=0:
            fail("CONSOLE_IDENTITY_INVALID","The PAD console HWND and PID could not be validated.")
        if not isinstance(process_created,(int,float)) or process_created<=0:
            fail("CONSOLE_IDENTITY_INVALID","The PAD console process creation time could not be validated.")

        def grid_visible(console_root):
            grids=candidates(console_root,"DataGrid","MyFlowsListGrid")
            visible=[grid for grid in grids
                     if not hasattr(grid,"is_visible") or grid.is_visible()]
            return visible

        if grid_visible(root):
            return {"console_hwnd":hwnd,"grid_visible":True}

        tabs=candidates(root,"TabItem","FlowsTab")
        if len(tabs)!=1:
            fail("UI_AMBIGUOUS","Expected exactly one visible FlowsTab control.")
        tab=tabs[0]
        if not tab.is_visible():
            fail("CONTROL_UNAVAILABLE","The FlowsTab control is not visible.")
        if not tab.is_enabled():
            fail("CONTROL_UNAVAILABLE","The FlowsTab control is not enabled.")
        tab_pid=safe(lambda:int(tab.element_info.process_id),0)
        if tab_pid!=pid:
            fail("CONTROL_PROCESS_MISMATCH","The FlowsTab control is not owned by the validated PAD console process.")

        def identity_unchanged():
            console_root,console_meta=self._console()
            if (console_meta.get("hwnd")!=hwnd
                    or console_meta.get("pid")!=pid
                    or console_meta.get("process_created")!=process_created):
                fail("CONSOLE_CHANGED","The PAD console process or window changed during navigation.")
            if console_meta.get("title")!="Power Automate":
                fail("CONSOLE_CHANGED","The PAD console title changed during navigation.")
            return console_root

        tab.iface_selection_item.Select()

        def grid_observed():
            console_root=identity_unchanged()
            grids=grid_visible(console_root)
            return grids[0] if grids else None

        wait_for(grid_observed,7)
        final_root,final_meta=self._console()
        if (final_meta.get("hwnd")!=hwnd
                or final_meta.get("pid")!=pid
                or final_meta.get("process_created")!=process_created):
            fail("CONSOLE_CHANGED","The PAD console process or window changed during navigation.")
        if not grid_visible(final_root):
            fail("POSTCONDITION_TIMEOUT","MyFlowsListGrid did not become visible.")
        return {"console_hwnd":hwnd,"grid_visible":True}

    def reopen(self,name,dry_run,confirm):
        if not valid_flow_name(name):
            fail("INVALID_FLOW_NAME","Provide a valid flow name.")
        root,meta=self._console()
        matching=[x for x in self.windows.list_windows() if x["title"]==TITLE+name
                  and x["process_name"].casefold()=="pad.designer.exe"]
        if len(matching)>1:
            fail("DESIGNER_AMBIGUOUS","More than one exact matching designer is open.")
        if matching:
            state=self.inventory(matching[0]["hwnd"])
            return {"already_open":True,"reopened":False,"verified":True,**state}
        matches=[(row,label) for label_name,row,label in self._console_rows(root) if label_name==name]
        if len(matches)!=1:
            fail("FLOW_NOT_UNIQUELY_VISIBLE","Find the exact flow in PAD console My flows (clear search/filters or scroll). No flow was created.")
        if dry_run:
            return {"dry_run":True,"name":name,"console_hwnd":meta["hwnd"],
                    "matched_visible_rows":1,"note":"Opening an existing designer only; no action editing."}
        if not confirm:
            fail("CONFIRM_REQUIRED","Explicit confirmation required to reopen an existing designer.")
        if candidates(root,"Window",name="Create a flow"):
            fail("DIALOG_OPEN","Close the console dialog before reopening.")
        self._focus(root)
        # Reacquire the row after focusing; never click a stale grid coordinate.
        matches=[(row,label) for label_name,row,label in self._console_rows(root) if label_name==name]
        if len(matches)!=1:
            fail("FLOW_NOT_UNIQUELY_VISIBLE","The exact row changed before opening.")
        row,label=matches[0]
        if not row.is_visible() or not row.is_enabled():
            fail("ROW_UNAVAILABLE","The exact flow is not visible/enabled.")
        self._click(root,label,double=True)
        def opened():
            windows=[x for x in self.windows.list_windows()
                     if x["title"]==TITLE+name and x["process_name"].casefold()=="pad.designer.exe"]
            return windows[0] if len(windows)==1 else None
        designer=wait_for(opened,15)
        self.windows.connect(designer["hwnd"])
        def ready():
            try:
                state=self.inventory(designer["hwnd"])
                return state if state["title"]==TITLE+name else None
            except Exception:
                return None
        state=wait_for(ready,15)
        # A reopened flow is not session-created. Never inherit execution provenance.
        self.created.pop(designer["hwnd"],None)
        self.drafts.pop(designer["hwnd"],None)
        self.native_drafts.pop(designer["hwnd"],None)
        self.restored.pop(designer["hwnd"],None)
        return {"already_open":False,"reopened":True,"verified":True,
                "execution_provenance_restored":False,
                "note":"Native designer title and visible Main inventory observed. Other subflows or hidden actions are not certified.",**state}

    def create(self,name,dry_run,confirm):
        if not valid_flow_name(name):
            fail("INVALID_FLOW_NAME","Use a printable name of up to 80 characters without surrounding whitespace.")
        self._policy(name)
        if dry_run:
            return {"dry_run":True,"name":name}
        if not confirm:
            fail("CONFIRM_REQUIRED","Explicit confirmation required to create a flow.")
        existing=[x for x in self.windows.list_windows() if x["title"]==TITLE+name]
        if existing:
            fail("FLOW_ALREADY_OPEN","A designer with this exact name is already open.")
        consoles=[x for x in self.windows.list_windows() if x["title"]=="Power Automate"
                  and x["process_name"].casefold()=="pad.console.host.exe"]
        if len(consoles)!=1:
            fail("CONSOLE_AMBIGUOUS","Expected exactly one Power Automate console.")
        root,meta=self.windows.window(consoles[0]["hwnd"])
        if meta["process_name"].casefold() != "pad.console.host.exe" or meta["title"] != "Power Automate":
            fail("CONSOLE_CHANGED","Reinspect the PAD console.")
        if not candidates(root,"Button",name="New flow"):
            one(root,"TabItem","HomeTab","Home")
        else:
            one(root,"Button",name="New flow")
        self._focus(root)
        if candidates(root,"Window",name="Create a flow"):
            fail("DIALOG_OPEN","Close the existing create dialog before retrying.")
        buttons=candidates(root,"Button",name="New flow")
        if not buttons:
            home=one(root,"TabItem","HomeTab","Home")
            home.select()
            wait_for(lambda:candidates(root,"Button",name="New flow"),4)
        one(root,"Button",name="New flow").invoke()
        dialog=wait_for(lambda: next(iter(candidates(root,"Window",name="Create a flow")),None),4)
        self._foreground(dialog)
        dialog=one(root,"Window",name="Create a flow")
        edit=one(dialog,"Edit",name="Flow name")
        edit.set_edit_text(name)
        if edit.get_value()!=name:
            fail("FIELD_NOT_VERIFIED","Flow name could not be verified.")
        one(dialog,"Button",name="Create").invoke()
        meta=wait_for(lambda: next((x for x in self.windows.list_windows() if x["title"]==TITLE+name),None),15)
        self.windows.connect(meta["hwnd"])
        def ready():
            r,_=self.windows.window(meta["hwnd"])
            return (candidates(r,"List","ProgramItemsListBoxActions") and
                    candidates(r,"Text","ProgramDetailsStatusBarItem") and
                    candidates(r,"TabItem","BottomPanelErrorsTab"))
        wait_for(ready,12)
        state=self.inventory(meta["hwnd"])
        if not state["complete_single_subflow"] or state["action_count"]!=0:
            fail("CREATE_UNVERIFIED","New designer opened but empty Main flow not verified.")
        self.checkpoints.revoke(name)
        self.native_drafts.pop(meta["hwnd"],None)
        self.created[meta["hwnd"]] = (meta["process_created"], [], [])
        return {"created":True,**state}

    def add(self,hwnd,spec,dry_run,confirm,expected_count=None,before_index=None,parent_id=None,branch=None):
        started=time.monotonic()
        root,meta,name=self._designer(hwnd)
        self._policy(name)
        if (spec.action in PHASE2_ACTION_NAMES or spec.action in PHASE3_ACTION_NAMES
                or spec.action in PHASE4_ACTION_NAMES or spec.action in PHASE5_ACTION_NAMES):
            mapped=set(ADAPTERS[spec.action][2])
            generic_outputs={
                "output_variable", "output_position", "output_matched_text",
                "output_first_free_column", "output_first_free_row", "instance_variable",
            }
            toggle_params={
                "visible", "include_subfolders", "ignore_case",
                "use_regular_expression", "first_occurrence_only", "use_thousands_separator",
                "match_case", "use_uppercase", "use_lowercase", "use_digits", "use_symbols",
                "sort_by_properties", "all_matches", "match_entire_cell",
                "get_first_value_only", "format_xml",
                "check_ui_element_state", "send_a_click_after_moving_mouse", "enable_ssl",
                "accept_untrusted_certificates", "body_is_html", "is_pivot", "from_user",
                "is_regular_expression", "bring_window_to_front", "disk_is_managed",
                "control", "alt", "shift", "win", "wait_for_all_images",
            }
            unsupported=set(spec.parameters)-mapped-generic_outputs-toggle_params
            if unsupported:
                fail("NATIVE_OPTION_MAPPING_PENDING",
                     f"{spec.action} has no verified native dialog mapping for: {', '.join(sorted(unsupported))}.")
        before=self._snapshot(root,meta)
        if not before["complete_single_subflow"] or before["error_count"]!=0:
            fail("FLOW_STATE_UNVERIFIED","Require a fully observed single-subflow with zero visible errors.")
        native_draft = self.is_native_draft(hwnd,meta,before)
        if native_draft:
            before["draft_validation"] = self._check_native_draft_action(spec)
        else:
            before["semantic"] = self.semantic_check(hwnd, meta, name, before, spec)
        if expected_count is not None and before["action_count"]!=expected_count:
            fail("FLOW_CHANGED","Action count changed from the expected checkpoint.")
        if dry_run:
            return {"dry_run":True,"action":spec.action,"adapter_id":ACTION_IDS[spec.action],
                    "operation_duration_ms":round((time.monotonic()-started)*1000,3),
                    "retry_count":0,"recovery_count":0,"verification_result":"preview",
                    "failed_phase":None,"before":before}
        write_root,write_meta,_=self._designer(hwnd,True,confirm)
        if (write_meta["hwnd"],write_meta["pid"],write_meta["process_created"],write_meta["title"]) != (
                meta["hwnd"],meta["pid"],meta["process_created"],meta["title"]):
            fail("DESIGNER_CHANGED","Designer identity changed before appending the action.")
        root=write_root
        if self._dialog(root):
            fail("DIALOG_OPEN","Close existing action dialog before inserting.")
        self._focus(root)
        self.restored.pop(hwnd,None)
        self.checkpoints.revoke(name)
        # Double-click in the action library inserts after the selected row.
        # Prefer an explicit verified global row index; otherwise append after the last row.
        canvas=one(root,"List","ProgramItemsListBoxActions")
        if before["action_count"]:
            if before_index is not None:
                self.select_canvas_action(canvas,before, before_index)
            else:
                last=[x for x in canvas.children() if x.element_info.control_type=="ListItem"][-1]
                last.select()
                if not last.is_selected():
                    fail("SELECTION_UNVERIFIED","Could not select the final flow action.")
        elif before_index is not None:
            fail("INVALID_ACTION_INDEX","An empty flow has no insertion row.")
        cat,aid,fields=ADAPTERS[spec.action]
        search=one(root,"Edit","SearchActionsSearchBox")
        search.set_edit_text(spec.action)
        if search.get_value()!=spec.action:
            fail("SEARCH_UNVERIFIED","Action search text did not match.")
        category=wait_for(lambda: next(iter(candidates(root,"TreeItem",cat)),None),4)
        if not candidates(root,"TreeItem",aid,spec.action):
            category.expand()
        item=wait_for(lambda: next(iter(candidates(root,"TreeItem",aid,spec.action)),None),4)
        item=one(root,"TreeItem",aid,spec.action)
        self._click(root,item,double=True)
        no_dialog = spec.action in {"Else", "Next loop", "Exit loop", "Stop flow",
                                    "Label", "Go to", "On block error", "Get last error",
                                    "Clear clipboard contents"}
        if spec.action in PHASE5_ACTION_NAMES and not fields:
            no_dialog = True
        dialog = None
        if no_dialog:
            for key in ("name", "target_label", "output_variable", "output_error_variable"):
                if key in spec.parameters:
                    fail("NATIVE_DIALOG_MAPPING_PENDING",
                         f"Native dialog evidence is unavailable for {spec.action} parameter {key}.")
        else:
            dialog=wait_for(lambda:self._dialog(root,spec.action),5)
        if dialog is not None:
            for key,(field_id,field_name) in fields.items():
                if key in spec.parameters:
                    self._edit(dialog,one(dialog,"Edit",field_id,field_name),spec.parameters[key])
            toggle_labels={
                "include_subfolders":"Include subfolders:",
                "keep_extension":"Keep extension:",
                "append_newline":"Append new line:",
                "visible":"Make instance visible:",
                "ignore_case":"Ignore case:",
                "use_regular_expression":"Use regular expressions for find and replace:",
                "first_occurrence_only":"First occurrence only:",
                "use_thousands_separator":"Use thousands separator:",
                "match_case":"Match case:",
                "use_uppercase":"Use uppercase letters (A-Z):",
                "use_lowercase":"Use lowercase letters (a-z):",
                "use_digits":"Use digits (0-9):",
                "use_symbols":"Use symbols ( , . < > ? ! + - _ # $ ^ ):",
                "sort_by_properties":"Sort by list item's properties:",
                "all_matches":"All matches:",
                "match_entire_cell":"Match entire cell contents:",
                "get_first_value_only":"Get first value only:",
                "format_xml":"Format XML:",
                "check_ui_element_state":"Check UI element state:",
                "send_a_click_after_moving_mouse":"Send a click after moving mouse:",
                "enable_ssl":"Enable SSL:",
                "accept_untrusted_certificates":"Accept untrusted certificates:",
                "body_is_html":"Body is HTML:",
                "is_pivot":"Is pivot:",
                "from_user":"From User:",
                "is_regular_expression":"Is regular expression:",
                "bring_window_to_front":"Bring window to front:",
                "disk_is_managed":"Disk is managed:",
                "control":"Control:",
                "alt":"Alt:",
                "shift":"Shift:",
                "win":"Win:",
                "wait_for_all_images":"Wait for all images:",
            }
            for key,label in toggle_labels.items():
                if key in spec.parameters:
                    self._bind_toggle(dialog,label,spec.parameters[key])
            if "append" in spec.parameters:
                # Append/overwrite and encoding choices are not represented by the
                # existing initially-visible evidence; fail closed rather than guess.
                fail("NATIVE_OPTION_MAPPING_PENDING","Append/overwrite mode is not verified in the native dialog.")
            if "output_variable" in spec.parameters:
                self._bind_output_variable(dialog,spec.parameters["output_variable"])
            if "instance_variable" in spec.parameters:
                self._bind_output_variable(dialog,spec.parameters["instance_variable"])
            if spec.action=="Get first free column/row from Excel worksheet":
                names=[
                    spec.parameters.get("output_first_free_column"),
                    spec.parameters.get("output_first_free_row"),
                ]
                names=[name for name in names if name]
                if names:
                    self._bind_multiple_output_variables(dialog,names)
            if spec.action=="Parse text":
                names=[
                    spec.parameters.get("output_position"),
                    spec.parameters.get("output_matched_text"),
                ]
                names=[name for name in names if name]
                if names:
                    self._bind_multiple_output_variables(dialog,names)
        if spec.action=="Display message" and "auto_close_seconds" in spec.parameters:
            toggle=one(dialog,"Button","BooleanArgumentTemplateToggleButton","Close message box automatically:")
            if not candidates(dialog,"Edit","EditableTextBox","Timeout"):
                self._click(dialog,toggle)
            timeout=wait_for(lambda:next(iter(candidates(dialog,"Edit","EditableTextBox","Timeout")),None),3)
            self._edit(dialog,timeout,spec.parameters["auto_close_seconds"])
        self._foreground(dialog)
        one(dialog,"Button","ActionDialogButtonSaveButton").invoke()
        wait_for(lambda:not self._dialog(root),5)
        expected=[x["action"] for x in before["actions"]]+[spec.action]
        def updated():
            state=self._snapshot(root,meta)
            return state if state["action_count"]==len(expected) else None
        after=wait_for(updated,4)
        # before_index is a one-based selected canvas row; PAD inserts after it.
        structural_index = before_index if before_index is not None else None
        if (not after["complete_single_subflow"]
                or not structural_delta(before["actions"], after["actions"], [spec.action], structural_index)):
            fail("INSERT_UNVERIFIED","Native action dialog closed but expected appended action sequence was not verified.")
        if after["error_count"]!=0:
            fail("PAD_VALIDATION_ERRORS","PAD reports errors after insertion; inspect before continuing.")
        if native_draft:
            self.created.pop(hwnd,None)
            self.drafts.pop(hwnd,None)
            self.restored.pop(hwnd,None)
            self.remember_native_draft(meta,after)
            return {"draft_only":True,"execution_eligible":False,"inserted":True,
                    "verified_ui_sequence":True,"adapter_id":ACTION_IDS[spec.action],
                    "operation_duration_ms":round((time.monotonic()-started)*1000,3),
                    "retry_count":0,"recovery_count":0,"verification_result":"passed",
                    "failed_phase":None,**after}
        # A previously empty designer may be authored without granting run eligibility.
        previous=self.created.get(hwnd)
        if previous and previous[:2] == (meta["process_created"],before["actions"]):
            self.created[hwnd]=(meta["process_created"],after["actions"],previous[2]+[spec.model_dump()])
        else:
            self.created.pop(hwnd,None)
            prefix = self.drafts[hwnd][2] if before["actions"] else []
            self.drafts[hwnd] = (meta["process_created"], after["actions"], prefix + [spec.model_dump()])
        return {"semantic":before["semantic"],"inserted":True,"verified_ui_sequence":True,
                "adapter_id":ACTION_IDS[spec.action],
                "operation_duration_ms":round((time.monotonic()-started)*1000,3),
                "retry_count":0,"recovery_count":0,"verification_result":"passed",
                "failed_phase":None,**after}

    def batch_add(self, hwnd, steps, dry_run=True, confirm=False, save_checkpoints=False,
                  expected_count=None):
        ids=[step.step_id for step in steps]
        if len(ids)!=len(set(ids)):
            fail("DUPLICATE_STEP_ID","Batch step IDs must be unique.")
        if not steps:
            fail("EMPTY_BATCH","Provide at least one structured action.")
        if len(steps)>200:
            fail("BATCH_TOO_LARGE","A batch may contain at most 200 actions.")
        digest=hashlib.sha256(json.dumps([step.model_dump() for step in steps],
                                         sort_keys=True).encode()).hexdigest()
        previous=self.batch_receipts.get((hwnd,digest))
        if previous and not dry_run:
            return {"ok":True,"duplicate_resubmission":True,"completed":previous["completed"],
                    "failed":[],"pending":[],"inserted":False,"observed":previous["observed"]}
        if dry_run:
            preview=[]
            root,meta,name=self._designer(hwnd)
            state=self._snapshot(root,meta)
            if expected_count is not None and state["action_count"] != expected_count:
                fail("FLOW_CHANGED","Action count changed from the expected batch checkpoint.")
            for step in steps:
                preview.append({"step_id":step.step_id,"action":step.action.action,
                                "dry_run":True,"before_index":step.before_index,
                                "parent_step_id":step.parent_step_id,"branch":step.branch})
            return {"dry_run":True,"completed":[],"failed":[],"pending":[x.step_id for x in steps],
                    "steps":preview,"before":state,
                    "save_checkpoints":False}
        if not confirm:
            fail("CONFIRM_REQUIRED","Explicit confirmation is required for batch writes.")
        completed=[]
        root,meta,name=self._designer(hwnd)
        state=self._snapshot(root,meta)
        if expected_count is not None and state["action_count"] != expected_count:
            fail("FLOW_CHANGED","Action count changed from the expected batch checkpoint.")
        for step in steps:
            try:
                result=self.add(hwnd,step.action,False,True,
                                expected_count=state["action_count"],
                                before_index=step.before_index,
                                parent_id=step.parent_step_id,
                                branch=step.branch)
            except PadError as exc:
                return {"ok":False,"error":{"code":exc.code,"message":exc.message,
                                             "failed_step_id":step.step_id,
                                             "completed_step_ids":completed,
                                             "pending_step_ids":[x.step_id for x in steps[len(completed)+1:]],
                                             "failed_phase":"commit_or_verification",
                                             "observed":self._snapshot(root,meta)},
                        "completed":completed,"failed":[step.step_id],
                        "pending":[x.step_id for x in steps[len(completed)+1:] ],
                        "save_checkpoints":bool(save_checkpoints)}
            completed.append(step.step_id)
            expected_count=result.get("action_count")
            state=result
        result={"ok":True,"inserted":True,"completed":completed,"failed":[],"pending":[],
                "step_count":len(completed),"save_checkpoints":bool(save_checkpoints),
                "observed":state}
        self.batch_receipts[(hwnd,digest)]={"completed":completed,"observed":state}
        return result

    def save(self,hwnd,dry_run,confirm,expected_actions=None):
        root,meta,name=self._designer(hwnd)
        self._policy(name)
        state=self.validate(hwnd)
        if not state["passes_visible_checks"]:
            fail("PAD_VALIDATION_ERRORS","Save requires zero visible errors and a complete single-subflow inventory.")
        if expected_actions is not None:
            if expected_actions != state["actions"]:
                fail("FLOW_CHANGED", "Expected native rows do not match the live draft.")
            if not dry_run:
                self._designer(hwnd, True, confirm)
                self.remember_native_draft(meta, state)
        native_draft = self.is_native_draft(hwnd,meta,state)
        if dry_run and expected_actions is not None:
            native_draft = True
        semantic = None
        try:
            semantic = self.semantic_check(hwnd, meta, name, state)
        except PadError:
            if not native_draft:
                raise
        state["passes_semantic_checks"] = bool(semantic and semantic.get("ok"))
        state["semantic"] = semantic if semantic else {
            "ok": False, "draft_only": True, "execution_eligible": False,
            "note": "Generic native draft evidence is not semantic execution evidence."}
        state["native_draft_save_available"] = native_draft
        if dry_run:
            return {"dry_run":True,**state}
        write_root,write_meta,_=self._designer(hwnd,True,confirm)
        if (write_meta["hwnd"],write_meta["pid"],write_meta["process_created"],write_meta["title"]) != (
                meta["hwnd"],meta["pid"],meta["process_created"],meta["title"]):
            fail("DESIGNER_CHANGED","Designer identity changed before Save draft.")
        root=write_root
        if native_draft and not self.is_native_draft(hwnd,meta,state):
            fail("NATIVE_DRAFT_MISMATCH","Native draft identity or visible action sequence changed.")
        if self._dialog(root):
            fail("DIALOG_OPEN","Close the current action dialog first.")
        self._focus(root)
        if self._dialog(root):
            fail("DIALOG_OPEN","An action dialog opened before Save draft.")
        button=one(one(root,"Custom","SaveDraftFlowButton"),"Button",name="Save draft")
        if not button.is_enabled():
            fail("SAVE_UNAVAILABLE","Native Save draft is disabled.")
        latest = self._snapshot(root, meta)
        if latest["actions"] != state["actions"] or not latest["complete_single_subflow"] or latest["error_count"] != 0:
            fail("FLOW_CHANGED", "Live inventory changed before Save.")
        if native_draft and not self.is_native_draft(hwnd,meta,latest):
            fail("NATIVE_DRAFT_MISMATCH","Native draft fingerprint no longer matches the live flow.")
        if native_draft:
            self.checkpoints.revoke(name)
            self.created.pop(hwnd,None)
            self.drafts.pop(hwnd,None)
            self.restored.pop(hwnd,None)
        self._focus(root)
        self._click(root, button)
        def saved():
            current_root,current_meta,_=self._designer(hwnd)
            if (current_meta["hwnd"],current_meta["pid"],current_meta["process_created"],current_meta["title"]) != (
                    meta["hwnd"],meta["pid"],meta["process_created"],meta["title"]):
                fail("DESIGNER_CHANGED","Designer identity changed while verifying Save draft.")
            if candidates(current_root,"Text","Flow_status_saving_process"):
                return None
            current=self._snapshot(current_root,current_meta)
            return (current_meta,current) if current["designer_status"]=="Status: Saved draft" else None
        _,after=wait_for(saved,max(self.settings.persistence_timeout_seconds,
                                   self.settings.operation_timeout_seconds) - 5)
        if (after["actions"]!=state["actions"] or after["error_count"]!=0
                or not after["complete_single_subflow"]):
            fail("SAVE_STATE_CHANGED","Draft saved but the visible sequence changed.")
        if native_draft and not self.is_native_draft(hwnd,meta,after):
            fail("NATIVE_DRAFT_MISMATCH","Native draft fingerprint changed after Save draft.")
        checkpoint={"stored":False,"reason":"No intact session-created semantic authoring provenance."}
        provenance=self.created.get(hwnd)
        if not native_draft and hwnd not in self.restored and provenance and provenance[:2]==(meta["process_created"],after["actions"]) and provenance[2]:
            try:
                checkpoint=self.checkpoints.record(name,meta["pad_version"],after["actions"],provenance[2],semantic)
            except Exception:
                checkpoint={"stored":False,"reason":"Local protected checkpoint unavailable; save draft still verified."}
        self.saved_reviews[hwnd] = (meta["pid"], meta["process_created"], meta["title"],
                                     meta["pad_version"], snapshot_digest(after["actions"]))
        return {"semantic":state["semantic"],"draft_only":native_draft,
                "execution_eligible":bool(semantic and not native_draft),
                "save_requested":True,"draft_status_verified":True,"persistence_verified":False,
                "execution_checkpoint":checkpoint,
                "note":"PAD reported Saved draft; a local protected semantic checkpoint is not proof of durable PAD persistence or authorization to execute. Never publishes.",**after}

    def verify_reopen(self, hwnd, expected_name, dry_run, confirm):
        if (hwnd, expected_name) in self.pending_reopens:
            self._policy(expected_name)
            if dry_run:
                return {"dry_run": True, "resume_reopen": True}
            if not confirm:
                fail("CONFIRM_REQUIRED", "Confirm resuming the saved draft comparison.")
            return self._finish_reopen(hwnd, expected_name)
        root, meta, name = self._designer(hwnd)
        self._policy(name)
        if name != expected_name or not name.startswith("MCP_Test_"):
            fail("TARGET_MISMATCH", "Require the exact disposable MCP_Test_ name.")
        state = self._snapshot(root, meta)
        proof = (meta["pid"], meta["process_created"], meta["title"],
                 meta["pad_version"], snapshot_digest(state["actions"]))
        if (self.saved_reviews.get(hwnd) != proof or self._dialog(root)
                or not state["complete_single_subflow"] or state["error_count"] != 0
                or state["designer_status"] not in {"Status: Saved draft", "Status: Ready"}):
            fail("SAVE_UNVERIFIED", "Require an unchanged, verified saved draft in this session.")
        console, _ = self._console()
        if sum(label == name for label, _, _ in self._console_rows(console)) != 1:
            fail("FLOW_NOT_UNIQUELY_VISIBLE", "Show the exact saved row before closing.")
        if dry_run:
            return {"dry_run": True, "action_count": state["action_count"]}
        if not confirm:
            fail("CONFIRM_REQUIRED", "Confirm closing and reopening this saved disposable designer.")
        self._focus(root)
        latest = self._snapshot(root, meta)
        if (latest["actions"] != state["actions"] or latest["error_count"] != 0
                or not latest["complete_single_subflow"] or self._dialog(root)
                or latest["designer_status"] not in {"Status: Saved draft", "Status: Ready"}):
            fail("FLOW_CHANGED", "Designer state changed before close.")
        self._foreground(root)
        root.close()
        wait_for(lambda: not any(x["hwnd"] == hwnd for x in self.windows.list_windows()), 8)
        self.saved_reviews.pop(hwnd, None)
        for records in (self.created, self.restored, self.drafts, self.native_drafts):
            records.pop(hwnd, None)
        self.windows.disconnect()
        self.pending_reopens[hwnd, name] = proof
        return self._finish_reopen(hwnd, name)

    def _finish_reopen(self, hwnd, name):
        proof = self.pending_reopens[hwnd, name]
        # The console refreshes its virtualized grid after a designer closes.
        def visible():
            if any(w["title"] == TITLE+name for w in self.windows.list_windows()):
                return True
            console, _ = self._console()
            return sum(label == name for label, _, _ in self._console_rows(console)) == 1
        wait_for(visible, 8)
        result = self.reopen(name, False, True)
        _, meta, actual = self._designer(result["hwnd"])
        if (actual != name or meta["pad_version"] != proof[3]
                or (result["hwnd"], meta["pid"], meta["process_created"]) == (hwnd, *proof[:2])
                or not result["complete_single_subflow"]
                or result["error_count"] != 0 or snapshot_digest(result["actions"]) != proof[-1]):
            fail("PERSISTENCE_MISMATCH", "Reopened inventory differs from the saved draft.")
        del self.pending_reopens[hwnd, name]
        return {"reopened": True, "visible_persistence_verified": True,
                "hwnd": result["hwnd"], "action_count": result["action_count"],
                "execution_provenance_restored": False}

    def revoke_for_window(self,hwnd):
        root,meta,name=self._designer(hwnd)
        self._policy(name)
        self.checkpoints.revoke(name)
        self.restored.pop(hwnd,None)
        self.created.pop(hwnd,None)
        self.drafts.pop(hwnd,None)
        self.native_drafts.pop(hwnd,None)
        return {"invalidated":True,"hwnd":hwnd,
                "note":"Previous execution evidence revoked before generic UI modification."}

    def restore_execution(self,hwnd,dry_run,confirm):
        root,meta,name=self._designer(hwnd)
        if not valid_flow_name(name):
            fail("INVALID_FLOW_NAME","Recovery requires a valid flow name.")
        if not dry_run:
            self._policy(name)
        if self._dialog(root):
            fail("DIALOG_OPEN","Finish or cancel the open action dialog before reauthorization.")
        state=self._snapshot(root,meta)
        if not state["complete_single_subflow"] or state["error_count"] != 0 or not state["actions"]:
            fail("FLOW_STATE_UNVERIFIED","Require nonempty, fully observed single-subflow and zero PAD errors.")
        if state["designer_status"] not in ("Status: Ready","Status: Saved draft"):
            fail("FLOW_NOT_READY","Designer must be ready or show saved draft before reauthorization.")
        check=self.checkpoints.inspect(name,meta["pad_version"],state["actions"])
        if not check["matches"]:
            if self.restored.pop(hwnd,None):
                self.created.pop(hwnd,None)
            return {"eligible":False,"restored":False,"dry_run":dry_run,
                    "check":check,"note":"Checkpoint conflicts with the live flow. No authorization granted."}
        if not check.get("semantic_proof"):
            fail("KB_VERIFICATION_REQUIRED", "Checkpoint predates semantic validation.")
        if dry_run:
            return {"eligible":True,"restored":False,"dry_run":True,"check":check,
                    "execution_config_enabled":self.settings.semantic_execution_enabled,
                    "note":"Explicitly confirm to reauthorize this exact verified designer in this session; execution is still separately gated."}
        if not confirm:
            fail("CONFIRM_REQUIRED","Reauthorizing a saved flow requires explicit confirmation.")
        self._designer(hwnd,True,True)
        if not self.settings.semantic_execution_enabled:
            fail("EXECUTION_DISABLED","Enable local semantic_execution_enabled only when explicitly authorized.")
        self._focus(root)
        # Refresh after foreground transition: no authorization from a stale UI snapshot.
        live=self._snapshot(root,meta)
        if (live["actions"]!=state["actions"] or live["error_count"]!=0
                or live["designer_status"] not in ("Status: Ready","Status: Saved draft")
                or not live["complete_single_subflow"]):
            fail("FLOW_CHANGED","Designer changed during reauthorization.")
        recheck=self.checkpoints.inspect(name,meta["pad_version"],live["actions"])
        if not recheck["matches"]:
            fail("CHECKPOINT_MISMATCH","Persistent checkpoint no longer matches the visible flow.")
        if any(action["action"] not in ADAPTERS for action in live["actions"]):
            fail("UNSUPPORTED_ACTION","Only the five verified semantic action adapters can regain automatic execution eligibility.")
        # Revalidate proof before exposing compatibility metadata to older clients.
        self.created.pop(hwnd, None)
        self.drafts.pop(hwnd, None)
        self.semantic_check(hwnd, meta, name, live)
        # These markers are never used as parameter evidence or as session provenance.
        self.created[hwnd] = (meta["process_created"], live["actions"], [
            {"action": row["action"], "parameters": {"auto_close_seconds":"checkpoint_verified"}
             if row["action"] == "Display message" else {}} for row in live["actions"]])
        self.restored[hwnd]={"process_created":meta["process_created"],
                             "title":meta["title"],"version":meta["pad_version"],
                             "digest":snapshot_digest(live["actions"])}
        return {"eligible":True,"restored":True,"executed":False,"check":recheck,
                "hwnd":hwnd,
                "note":"Explicit session reauthorization only. pad_run_flow still needs confirm=true and current window verification."}

    def execution_status(self,hwnd):
        root,meta,name=self._designer(hwnd)
        states=[x.element_info.name for x in root.descendants(control_type="Text")
                if x.element_info.automation_id.startswith("Flow_status_")]
        errors=candidates(root,"TabItem","BottomPanelErrorsTab")
        err=re.fullmatch(r"Errors list \((\d+)\)",errors[0].element_info.name) if len(errors)==1 else None
        return {"hwnd":hwnd,"title":meta["title"],"designer_status":states[0] if len(states)==1 else None,
                "error_count":int(err.group(1)) if err else None,
                "status_available":len(states)==1,
                "note":"Live designer status only; no durable run identity or history."}

    def read_test_outputs(self,hwnd,confirm):
        root,meta,name=self._designer(hwnd,True,confirm)
        if self._dialog(root):
            fail("DIALOG_OPEN","Close the active action dialog first.")
        self._focus(root)
        panels=candidates(root,"List","VariablesPanelFlowVariablesList")
        if not panels:
            self._click(root,one(root,"Group","VariablesSidePanelItem"))
            panels=wait_for(lambda:candidates(root,"List","VariablesPanelFlowVariablesList"),4)
        panel=one(root,"List","VariablesPanelFlowVariablesList")
        outputs={}
        for row in panel.children():
            if row.element_info.control_type!="ListItem":
                continue
            names=candidates(row,"Text","VariableTextBlock")
            if len(names)!=1 or names[0].element_info.name not in {"TestValue","CurrentDateTime","RandomNumber","ButtonPressed"}:
                continue
            values=candidates(row,"Text","VariablePreviewTextBlock")
            if len(values)==1:
                outputs[names[0].element_info.name]=values[0].element_info.name
        return {"hwnd":hwnd,"outputs":outputs,"note":"Only known disposable test variable previews are read; not a durable execution log."}

    def execution(self,hwnd,operation,dry_run,confirm):
        root,meta,name=self._designer(hwnd)
        self._policy(name)
        state=self.validate(hwnd)
        if operation=="run" and self.is_native_draft(hwnd,meta,state):
            fail("NATIVE_DRAFT_ONLY","Generic native drafts are never eligible for execution.")
        if operation == "run":
            state["semantic"] = self.semantic_check(hwnd, meta, name, state)
        if dry_run:
            return {"dry_run":True,"operation":operation,"execution_enabled":self.settings.semantic_execution_enabled,**state}
        self._designer(hwnd,True,confirm)
        if not self.settings.semantic_execution_enabled:
            fail("EXECUTION_DISABLED","Execution requires explicit local opt-in and separate authorization.")
        if self._dialog(root):
            fail("DIALOG_OPEN","Close the current action dialog first.")
        if operation=="run":
            if not state["passes_visible_checks"] or not state["action_count"] or state["designer_status"] not in ("Status: Ready","Status: Saved draft"):
                fail("RUN_NOT_READY","Require a ready, validated, nonempty designer.")
            provenance=self.created.get(hwnd)
            current_session=bool(hwnd not in self.restored and provenance and provenance[:2]==(meta["process_created"],state["actions"]))
            restored=self.restored.get(hwnd)
            recovered=bool(restored and restored["process_created"]==meta["process_created"]
                           and restored["title"]==meta["title"] and restored["version"]==meta["pad_version"]
                           and restored["digest"]==snapshot_digest(state["actions"]))
            if not (current_session or recovered):
                fail("EXECUTION_PROVENANCE","Require unchanged session-created semantic actions or a separately confirmed protected checkpoint restoration.")
            if recovered:
                check=self.checkpoints.inspect(name,meta["pad_version"],state["actions"])
                if not check["matches"]:
                    self.restored.pop(hwnd,None)
                    self.created.pop(hwnd,None)
                    fail("CHECKPOINT_MISMATCH","Current flow differs from its protected semantic checkpoint.")
            if current_session and any(x["action"]=="Display message" and "auto_close_seconds" not in x["parameters"] for x in provenance[2]):
                fail("BLOCKING_ACTION","Execution requires an explicit automatic timeout for Display message.")
            self._focus(root)
            latest=self._snapshot(root,meta)
            if (latest["actions"]!=state["actions"] or latest["error_count"]!=0
                    or latest["designer_status"] not in ("Status: Ready","Status: Saved draft")
                    or not latest["complete_single_subflow"]):
                fail("FLOW_CHANGED","Live flow changed before Run; inspect before retrying.")
            start=one(root,"SplitButton","StartFlowButton")
            if not start.is_enabled():
                fail("RUN_UNAVAILABLE","Native Run control is disabled.")
            start.invoke()
            # Acknowledgement is not proof of run identity, completion or success.
            def started():
                try:
                    current=self.execution_status(hwnd)
                except PadError:
                    return None
                status=current["designer_status"]
                return current if status and status not in ("Status: Ready","Status: Saved draft") else None
            try:
                after=wait_for(started,4)
            except PadError:
                return {"semantic":state["semantic"],"run_requested":True,"execution_verified":False,
                        "note":"Run requested but no execution state observed; inspect before retrying."}
            return {"semantic":state["semantic"],"run_requested":True,"execution_verified":True,
                    "note":"Designer execution state observed. Poll status for completion; no durable run ID.",**after}
        self._focus(root)
        if state["designer_status"] in (None,"Status: Ready"):
            fail("STOP_NOT_RUNNING","No active execution is evidenced by the designer.")
        stop=one(one(root,"Custom","StopFlowButton"),"Button",name="Stop")
        if not stop.is_enabled():
            fail("STOP_UNAVAILABLE","Native Stop is disabled.")
        stop.invoke()
        return {"stop_requested":True,"completion_verified":False,**self.inventory(hwnd)}
