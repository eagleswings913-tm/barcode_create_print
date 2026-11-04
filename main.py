
import win32print
import win32ui
import barcode
from barcode.writer import ImageWriter
from PIL import Image, ImageWin, ImageDraw, ImageFont
from printer_ready import check_brother_status

def generate_barcode_image(data: str) -> Image.Image:
    barcode_format = barcode.get_barcode_class('code128')
    my_barcode = barcode_format(data, writer=ImageWriter())
    options = {
        'module_height': 3.25,  # Increase or decrease this value to change the height
        'font_size':5,
        'text_distance': 2.0,  # Distance between barcode and text underneath
    }
    temp_filename = my_barcode.save("temp_barcode", options=options)
    img = Image.open(temp_filename)
    width, height = img.size
    extra_padding = 200
    new_width = width + extra_padding
    new_img = Image.new("RGB", (new_width, height), (255, 255, 255))
    new_img.paste(img, (0,0))
    draw = ImageDraw.Draw(new_img)
    custom_text = f"Silk City  Ivory\n3/2 perle cotton"
    font = ImageFont.load_default(size=20)
    x_position = 250
    y_position = 10
    draw.text((x_position, y_position), custom_text, fill="black", font=font)
    new_img.save("barcode_with_words.png")
    return "barcode_with_words.png"

def print_barcode_windows(image_path, printer_name, scale_height, scale_width):
    img = Image.open(image_path).convert("L")  # Convert to grayscale/monochrome
    width = int(img.size[0] * (scale_width / 100))
    height = int(img.size[1] * (scale_height / 100))
    hprinter = win32print.OpenPrinter(printer_name)
    try:
        hdc = win32ui.CreateDC()
        hdc.CreatePrinterDC(printer_name)

        hdc.StartDoc("Barcode Print Job")
        hdc.StartPage()

        dib = ImageWin.Dib(img)
        dib.draw(hdc.GetHandleOutput(), (0, 0, width, height))

        hdc.EndPage()
        hdc.EndDoc()
    finally:
        win32print.ClosePrinter(hprinter)

if __name__ == "__main__":
    barcode_data = "40201001"
    file_name = generate_barcode_image(barcode_data)
    while True:
        printer_status = check_brother_status()
        if printer_status == "online":
            print(f"Print labels!")
            break
        elif printer_status == "offline":
            input(f"Please turn the printer on!\nThen press enter to continue...")
        else:
            print("There was an error.\nLabels will be marked to print later.")
            # save inventory with print later flag set
            break

    # print label
    PRINTER_NAME = "Brother PT-D410"
    print_barcode_windows(file_name, PRINTER_NAME, scale_height=100, scale_width=100)

    # barcode = input("Please enter the barcode: ")
    # print(f"barcode: {barcode}")