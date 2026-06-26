import os
import io  # <-- New! Used to hold files in RAM so we can delete them from disk
from flask import Flask, request, render_template_string, send_file
import pymupdf4llm
import pypandoc
import pptx

app = Flask(__name__)
UPLOAD_FOLDER = 'uploads'
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

# Automatically download Pandoc if it isn't installed on the system
try:
    pypandoc.get_pandoc_version()
except OSError:
    print("Pandoc not found. Downloading...")
    try:
        if os.environ.get("WERKZEUG_RUN_MAIN") != "true":
            pypandoc.download_pandoc()
    except PermissionError:
        print("Pandoc downloaded successfully. Ignored Windows temporary file lock.")
    except Exception as e:
        print(f"A non-fatal error occurred during Pandoc setup: {e}")

# The HTML for the frontend interface
HTML_TEMPLATE = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Universal to Markdown Converter</title>
    <script src="https://cdn.tailwindcss.com"></script>
    <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css">
    <style>
        @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');
        body { font-family: 'Inter', sans-serif; background-color: #f5f5f5; }
        
        .fade-in { animation: fadeIn 0.3s ease-in-out; }
        @keyframes fadeIn { from { opacity: 0; transform: translateY(5px); } to { opacity: 1; transform: translateY(0); } }
        
        .drag-active { border: 2px dashed #b93132; background-color: #fdf2f2; }
        
        .bg-brand-red { background-color: #c0392b; }
        .bg-brand-red-dark { background-color: #a93226; }
        .text-brand-red { color: #c0392b; }
        .bg-brand-green { background-color: #2ecc71; }
        .bg-brand-green-dark { background-color: #27ae60; }
        .text-brand-green { color: #2ecc71; }
    </style>
</head>
<body class="min-h-screen flex flex-col items-center py-12 px-4">

    <div id="app-container" class="w-full max-w-4xl w-full">
        </div>

    <input type="file" id="file-input" multiple class="hidden" accept=".pdf,.docx,.odt,.html,.htm,.rtf,.epub,.tex,.rst,.txt,.pptx,.ppt">

    <script>
        // --- STATE MANAGEMENT ---
        let state = {
            files: [], 
            isDragging: false
        };

        const appContainer = document.getElementById('app-container');
        const fileInput = document.getElementById('file-input');

        const formatBytes = (bytes, decimals = 1) => {
            if (bytes === 0) return '0 Bytes';
            const k = 1024, dm = decimals < 0 ? 0 : decimals, sizes = ['Bytes', 'KB', 'MB', 'GB'];
            const i = Math.floor(Math.log(bytes) / Math.log(k));
            return parseFloat((bytes / Math.pow(k, i)).toFixed(dm)) + ' ' + sizes[i];
        };

        const getFileIcon = (filename) => {
            const ext = filename.split('.').pop().toLowerCase();
            if (ext === 'pdf') return '<i class="fa-solid fa-file-pdf text-gray-500 text-2xl"></i>';
            if (['ppt', 'pptx'].includes(ext)) return '<i class="fa-solid fa-file-powerpoint text-gray-500 text-2xl"></i>';
            if (['doc', 'docx'].includes(ext)) return '<i class="fa-solid fa-file-word text-gray-500 text-2xl"></i>';
            return '<i class="fa-solid fa-file-lines text-gray-500 text-2xl"></i>';
        };

        const getDocType = (filename) => {
            return filename.split('.').pop().toUpperCase();
        };

        const handleFilesSelected = (newFiles) => {
            Array.from(newFiles).forEach(file => {
                state.files.push({
                    id: Math.random().toString(36).substr(2, 9),
                    file: file,
                    status: 'pending', 
                    downloadUrl: null,
                    sizeText: formatBytes(file.size)
                });
            });
            render();
        };

        const removeFile = (id) => {
            state.files = state.files.filter(f => f.id !== id);
            render();
        };

        const processConversions = async () => {
            for (let i = 0; i < state.files.length; i++) {
                if (state.files[i].status === 'pending') {
                    state.files[i].status = 'converting';
                    render();

                    const formData = new FormData();
                    formData.append('doc_file', state.files[i].file);

                    try {
                        const response = await fetch('/convert', {
                            method: 'POST',
                            body: formData
                        });

                        if (response.ok) {
                            const blob = await response.blob();
                            state.files[i].downloadUrl = URL.createObjectURL(blob);
                            state.files[i].status = 'finished';
                        } else {
                            alert(`Failed to convert ${state.files[i].file.name}`);
                            state.files[i].status = 'pending';
                        }
                    } catch (error) {
                        alert(`Error connecting to server for ${state.files[i].file.name}`);
                        state.files[i].status = 'pending';
                    }
                    render();
                }
            }
        };

        const renderEmptyState = () => `
            <div id="dropzone" class="bg-white rounded-xl shadow-sm border border-gray-200 p-16 text-center transition-all duration-200 ${state.isDragging ? 'drag-active' : ''}">
                <div class="mb-6">
                    <i class="fa-solid fa-cloud-arrow-up text-brand-red text-5xl"></i>
                </div>
                <h2 class="text-2xl font-semibold text-gray-800 mb-2">Select your file here to get started</h2>
                <p class="text-gray-500 mb-8">or drop your file here.</p>
                <div class="inline-flex rounded-md shadow-sm">
                    <button onclick="document.getElementById('file-input').click()" class="bg-brand-red hover:bg-brand-red-dark text-white font-medium py-3 px-6 rounded-l-md transition-colors flex items-center">
                        <i class="fa-solid fa-file-circle-plus mr-2"></i> Select File
                    </button>
                    <button class="bg-brand-red hover:bg-brand-red-dark text-white border-l border-red-700 py-3 px-4 rounded-r-md transition-colors">
                        <i class="fa-solid fa-chevron-down"></i>
                    </button>
                </div>
            </div>
        `;

        const renderFileList = () => {
            const allFinished = state.files.length > 0 && state.files.every(f => f.status === 'finished');
            
            let html = `<div class="space-y-4 mb-24 fade-in">`;
            
            state.files.forEach(fileObj => {
                const docType = getDocType(fileObj.file.name);
                const newFileName = fileObj.file.name.replace(/\\.[^/.]+$/, "") + '.md';
                
                html += `
                <div class="bg-white rounded-lg border border-gray-200 shadow-sm overflow-hidden">
                    <div class="p-4 flex items-center justify-between">
                        <div class="flex items-center space-x-4">
                            <div class="w-10 h-10 flex items-center justify-center bg-gray-50 rounded">
                                ${getFileIcon(fileObj.file.name)}
                            </div>
                            <div>
                                <h3 class="text-sm font-medium text-gray-800">${fileObj.file.name}</h3>
                                <p class="text-xs text-gray-400 mt-0.5">${fileObj.sizeText} · ${docType} Document</p>
                            </div>
                        </div>

                        <div class="flex items-center space-x-4">
                            <div class="flex items-center text-gray-500 text-sm">
                                ${fileObj.status === 'converting' ? '<i class="fa-solid fa-circle-notch fa-spin mr-2"></i> Converting...' : '<i class="fa-solid fa-arrows-rotate mr-2"></i> Convert'}
                            </div>
                            
                            <div class="flex items-center space-x-2 bg-gray-50 rounded border border-gray-200 px-2 py-1">
                                <span class="text-xs font-semibold text-gray-600 flex items-center"><i class="fa-solid fa-file text-gray-400 mr-1"></i> ${docType}</span>
                                <i class="fa-solid fa-arrow-right text-gray-400 text-xs"></i>
                                <select class="bg-transparent text-xs font-semibold text-gray-800 outline-none cursor-pointer" disabled>
                                    <option>MD</option>
                                </select>
                            </div>
                            
                            <button onclick="removeFile('${fileObj.id}')" class="text-gray-400 hover:text-gray-600 px-2"><i class="fa-solid fa-xmark"></i></button>
                        </div>
                    </div>
                    
                    ${fileObj.status === 'finished' ? `
                    <div class="bg-gray-50 p-4 border-t border-gray-100 flex items-center justify-between fade-in">
                        <div class="flex items-center space-x-4">
                            <span class="text-xs font-bold text-brand-green border border-green-200 bg-green-50 px-2 py-1 rounded">FINISHED</span>
                            <h3 class="text-sm font-medium text-gray-800">${newFileName} <span class="text-gray-400 font-normal">· Markdown File</span></h3>
                        </div>
                        <a href="${fileObj.downloadUrl}" download="${newFileName}" class="bg-brand-green hover:bg-brand-green-dark text-white text-sm font-medium py-2 px-4 rounded transition-colors flex items-center shadow-sm">
                            <i class="fa-solid fa-cloud-arrow-down mr-2"></i> Download
                        </a>
                    </div>
                    ` : ''}
                </div>`;
            });
            html += `</div>`;

            html += `
            <div class="fixed bottom-0 left-0 w-full bg-white border-t border-gray-200 shadow-[0_-4px_6px_-1px_rgba(0,0,0,0.05)] py-4 px-6 flex items-center justify-between z-10 fade-in">
                <div class="max-w-4xl mx-auto w-full flex items-center justify-between">
                    
                    <div class="flex items-center text-gray-500 text-sm font-medium">
                        ${allFinished ? 
                            `<div class="flex items-center"><input type="checkbox" checked disabled class="mr-2 h-4 w-4 rounded border-gray-300 text-brand-green focus:ring-brand-green"><span class="mr-4">Select all (${state.files.length})</span> <i class="fa-solid fa-circle-check text-brand-green mr-1"></i> Done</div>` 
                            : 
                            `${state.files.filter(f => f.status === 'pending').length} files ready`
                        }
                    </div>

                    <div class="flex items-center space-x-3">
                        <div class="inline-flex rounded-md border border-gray-300 bg-white shadow-sm hover:bg-gray-50 transition-colors">
                            <button onclick="document.getElementById('file-input').click()" class="text-gray-700 text-sm font-medium py-2 px-4 rounded-l-md flex items-center">
                                <i class="fa-solid fa-file-circle-plus mr-2 text-gray-500"></i> Add more files
                            </button>
                            <button class="text-gray-500 border-l border-gray-300 py-2 px-3 rounded-r-md">
                                <i class="fa-solid fa-chevron-down"></i>
                            </button>
                        </div>
                        
                        ${!allFinished ? `
                        <button onclick="processConversions()" class="bg-brand-red hover:bg-brand-red-dark text-white text-sm font-medium py-2 px-6 rounded transition-colors flex items-center shadow-sm">
                            <i class="fa-solid fa-arrows-rotate mr-2"></i> Convert
                        </button>
                        ` : ''}
                    </div>
                </div>
            </div>`;

            return html;
        };

        const render = () => {
            if (state.files.length === 0) {
                appContainer.innerHTML = renderEmptyState();
                setupDragAndDrop();
            } else {
                appContainer.innerHTML = renderFileList();
            }
        };

        fileInput.addEventListener('change', (e) => {
            if (e.target.files.length > 0) {
                handleFilesSelected(e.target.files);
                fileInput.value = '';
            }
        });

        const setupDragAndDrop = () => {
            const dropzone = document.getElementById('dropzone');
            if (!dropzone) return;

            ['dragenter', 'dragover', 'dragleave', 'drop'].forEach(eventName => {
                dropzone.addEventListener(eventName, preventDefaults, false);
                document.body.addEventListener(eventName, preventDefaults, false);
            });

            function preventDefaults(e) { e.preventDefault(); e.stopPropagation(); }

            ['dragenter', 'dragover'].forEach(eventName => {
                dropzone.addEventListener(eventName, () => { state.isDragging = true; render(); }, false);
            });

            ['dragleave', 'drop'].forEach(eventName => {
                dropzone.addEventListener(eventName, () => { state.isDragging = false; render(); }, false);
            });

            dropzone.addEventListener('drop', (e) => {
                const dt = e.dataTransfer;
                if (dt.files && dt.files.length > 0) {
                    handleFilesSelected(dt.files);
                }
            }, false);
        };

        render();
    </script>
</body>
</html>
"""

PANDOC_SUPPORTED = ['.docx', '.odt', '.html', '.htm', '.rtf', '.epub', '.tex', '.rst', '.txt']

@app.route('/')
def index():
    return render_template_string(HTML_TEMPLATE)

@app.route('/convert', methods=['POST'])
def convert():
    if 'doc_file' not in request.files:
        return "No file uploaded", 400
    
    file = request.files['doc_file']
    if file.filename == '':
        return "No file selected", 400

    if file:
        ext = os.path.splitext(file.filename)[1].lower()
        original_path = os.path.join(UPLOAD_FOLDER, file.filename)
        file.save(original_path)

        md_filename = file.filename.rsplit('.', 1)[0] + '.md'
        md_path = os.path.join(UPLOAD_FOLDER, md_filename)

        try:
            # 1. Convert the file and save temporarily
            if ext == '.pdf':
                md_text = pymupdf4llm.to_markdown(original_path)
                with open(md_path, 'w', encoding='utf-8') as md_file:
                    md_file.write(md_text)

            elif ext == '.pptx':
                prs = pptx.Presentation(original_path)
                md_text = f"# {file.filename}\n\n"
                for i, slide in enumerate(prs.slides):
                    md_text += f"## Slide {i+1}\n\n"
                    for shape in slide.shapes:
                        if hasattr(shape, "text") and shape.text.strip():
                            md_text += shape.text.strip() + "\n\n"
                    md_text += "---\n\n"
                    
                with open(md_path, 'w', encoding='utf-8') as md_file:
                    md_file.write(md_text)

            elif ext in PANDOC_SUPPORTED:
                pypandoc.convert_file(original_path, 'gfm', outputfile=md_path)

            else:
                return f"Sorry, the format '{ext}' is not supported by this local tool.", 400

            # 2. LOAD THE FILE INTO RAM (Memory)
            return_data = io.BytesIO()
            with open(md_path, 'rb') as f:
                return_data.write(f.read())
            
            # Reset the pointer to the beginning of the stream so Flask can read it
            return_data.seek(0)

            # 3. Send the file from memory to the user
            return send_file(
                return_data, 
                as_attachment=True, 
                download_name=md_filename,
                mimetype='text/markdown'
            )

        except Exception as e:
            return f"An error occurred during conversion: {str(e)}", 500
        
        finally:
            # 4. COMPLETELY WIPE BOTH FILES FROM THE DISK!
            # Since the file is already loaded into RAM above, we are safe to delete it here.
            if os.path.exists(original_path):
                os.remove(original_path)
            
            if os.path.exists(md_path):
                os.remove(md_path)

    return "Invalid request.", 400

if __name__ == '__main__':
    app.run(debug=True, port=5000)