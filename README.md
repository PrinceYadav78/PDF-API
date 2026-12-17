# PDF-API
Basically this is a small pdf toolkit i made in python so you can do stuff with pdfs without having to use a different website for everything and losing your privacy, its all in one python file and runs on your own machine. You can either use it as an api or just run it from your terminal.

It can convert images and documents into pdfs and also get tries to get text, images or word files out of a pdf. Apart from conversion theres merging, splitting, rotating, compressing, extracting pages, adding watermarks, password protection, unlocking if you know the password and ocr for scanned pdfs.

## How to Run it
You would need python 3.11 and then run the following commands
`python -m venv .venv
.venv\Scripts\Activate.ps1
python universal_file_conversion_api.py install
$env:FILEAPI_KEYS = (python universal_file_conversion_api.py key)
python universal_file_conversion_api.py serve`

Now go to http://127.0.0.1:8000/docs and you should see the api docs. You can literally try the endpoints from there without writing a client

## Using API
If you want to call it from your own app just send the file as multipart/form-data with the api key in the X-API-Key header.
Example:
  `curl -X POST http://127.0.0.1:8000/v1/convert \
  -H "X-API-Key: $FILEAPI_KEYS" \
  -F "file=@photo.jpg" -F "target_format=pdf" \
  -o photo.pdf`

/v1/convert does the actual conversions, the other endpoints are /v1/merge, /v1/split, /v1/extract-pages, /v1/rotate, /v1/compress, /v1/watermark, /v1/protect, /v1/unlock, /v1/extract-images, /v1/info and /v1/ocr -> all of these are post requests. for the exact fields and what they return just check /docs, no point in repeating the entire swagger docs here. /v1/formats tells you which conversions are available and /health tells you if the server is running.

If you dont need the api running and just want to convert or edit a file locally you can do that too.
  `python universal_file_conversion_api.py local photo.jpg pdf photo.pdf
  python universal_file_conversion_api.py pdf merge first.pdf second.pdf --out merged.pdf
  python universal_file_conversion_api.py pdf compress document.pdf --mode lossless --out compressed.pdf`

## A few things to know
Word to pdf and pdf to word arent perfect since the basic document converter mostly works with text and wont keep the exact layout. If you want better office document render, install libreoffice and set FILEAPI_ENABLE_OFFICE=1. 
Svg to pdf needs inkscape and FILEAPI_ENABLE_SVG=1. 
Ocr needs tesseract installed with the language data. 
All three are optional and dont come with the python install command. You can run python universal_file_conversion_api.py doctor to see whats actually available on your machine.

Pdf to images gives you a zip containing the rendered pages. 
Raster compression can make the size smaller but you might lose selectable text and links so use lossless compression if that matters, also the default upload limit is 50 mb and theres a 200 page limit.
