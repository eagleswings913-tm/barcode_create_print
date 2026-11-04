import win32print

def check_brother_status():
    search_keyword = "PT-D410"
    target_printer = None

    # 1. Look up how Windows is naming the printer queue right now
    printers = win32print.EnumPrinters(win32print.PRINTER_ENUM_LOCAL)
    for printer in printers:
        current_name = printer[2]  # Explicitly extract the printer name string
        if search_keyword.lower() in current_name.lower():
            target_printer = current_name
            break

    if not target_printer:
        print(f"Error: No printer found matching keyword '{search_keyword}' in Windows.")
        return False

    # 2. Check the connection flags
    try:
        hPrinter = win32print.OpenPrinter(target_printer)
        try:
            printer_info = win32print.GetPrinter(hPrinter, 2)
            attributes = printer_info['Attributes']
            status = printer_info['Status']

            # Windows sets this attribute bit (0x400) when a USB device drops off
            PRINTER_ATTRIBUTE_WORK_OFFLINE = 0x00000400
            # Standard offline status fallback
            PRINTER_STATUS_OFFLINE = 0x00000080

            is_offline_attr = attributes & PRINTER_ATTRIBUTE_WORK_OFFLINE
            is_offline_status = status & PRINTER_STATUS_OFFLINE
            # print(f"{is_offline_attr} - {is_offline_status}")
            if is_offline_attr or is_offline_status:
                # print(f"Detected printer queue: '{target_printer}' -> Status: OFFLINE")
                return "offline"

            # If status is 0 or doesn't have an offline flag, it is ready to receive data
            # print(f"Detected printer queue: '{target_printer}' -> Status: ONLINE & READY (Raw Status Code: {status})")
            return "online"

        finally:
            win32print.ClosePrinter(hPrinter)
    except Exception as e:
        # print(f"Error reading status for printer queue '{target_printer}': {e}")
        # write error to errors file with date and time
        return "error"


# if __name__ == "__main__":
#     check_brother_status()
