This repository features a curated collection of visually impressive presentations and brainstorming samples. 

**Workflow:**
* **Initial Generation:** Created using Gemini Notebook.
  * Base prompt use to specify the layout: *Use dark background with impactful, stunning imagery to complement the content, avoiding an artificial or AI-generated look & feel.*
* **Refinement:** Manually processed and polished before uploading.

**Contents:**
* `.pptx` files provided as read-only slide decks (and most try complete with speaker notes).
* Corresponding `.png` thumbnail images sharing the same filename, and deck with `_GO` (graphics only) are version without text elements.
* Decks can optimized and compressed using compress_pptx.py to do the compression prior upload.
* To resuse the image, you can use [clipdrop](https://clipdrop.co/) to remove the text. 
* For editable deck, there are few approaches:
   1. Create a `.pdf` version (or individual image) and convert the `.pdf`/image to editable `.pptx` using tools like [2pptx](https://2pptx.com/), [DeckEdit](https://deckedit.com/), [CopySlides](https://copyslides.com/), [Image2PPT](https://image2ppt.com/), [SlidesPilot](https://www.slidespilot.com/image-to-ppt), ...\
      The `editable_pptx.py` in this repository is an experimental code for the conversion.\
      However, conversion can distort images. If you're using Gemini Notebook, create a revised version using prompt such as 'Keep the graphics content, but remove all text elements' to keep an intact version images.
   3. There are many skills available in github can use with LLM to perform the conversion.
   4. Use [WPS](https://www.wps.com/), it has a feature to convert images to editable pptx.
* To view the .pptx online, use chrome and install the [Github Offical Preview](https://chromewebstore.google.com/detail/github-office-preview/mjbffgolcklmpdlkkahkifcmjibpipeg?pli=1), and a one-click preview button directly on .pptx file pages on GitHub.

**About the utilities:**
* `compress_pptx.py` compresses raster images inside a .pptx file while preserving OOXML relationships and content types. By default, it converts PNGs (and other raster images) to JPEGs, downscales images larger than --max-dim (default 2000px), and saves the output as \<name\>_\<yymm\>.pptx. Use --keep-png to retain PNG files and their transparency instead of converting them to JPG.\
Syntax:\
python compress_pptx.py slides.pptx\
python compress_pptx.py slides.pptx --keep-png --max-dim 1600 --quality 85 -o out/custom_deck.pptx
* `pptx_catalog.py` creates a single png which list the first 16 slides in thumbnail format.\
Syntax: python pptx_catalog.py slides.pptx
* `update_pptx_layout.py` updates the master template background to black, create a blank template for the slides and remove unused slide templates.\
Syntax: python update_pptx_layout.py slides.pptx
* `import_speaker_note.py` imports speaker note in word format into the corresponding powerpoint file; use `Slide #` as seperator for individual slide speaker note.\
Syntax: python import_speaker_note.py slides.pptx
* `translate_pptx.py` translate a pptx into Traditional Chinese (default) from English (default).\
Syntax: python translate_pptx.py slides.pptx zh_TW en --delay 1.0
* `editable_pptx.py` is a experimental application for converting a pptx into an editable version via OCR (as this is using a traditional mechanism, further formatting is requied on the generated pptx).\
Syntax: python editable_pptx.py slides.pptx slides_editable.pptx\
You must also have the Tesseract binary installed on your system:\
macOS: brew install tesseract\
Ubuntu/Debian: sudo apt-get install tesseract-ocr\
Windows: Install from UB-Mannheim Tesseract builds and set pytesseract.pytesseract.tesseract_cmd if needed.
