import { useState, useEffect } from 'react'
import mammoth from 'mammoth'
import { diffWords } from 'diff'
import './App.css'

function App() {
  const [documentHtml, setDocumentHtml] = useState(null) // currently displayed document html
  const [fileName, setFileName] = useState(null) // currently displayed document name
  const [error, setError] = useState(null) // error message
  const [loading, setLoading] = useState(false) // loading state
  const [documents, setDocuments] = useState([]) // list of all documents
  const [selectedDocId, setSelectedDocId] = useState(null) // id of the currently selected document
  const [mergeMode, setMergeMode] = useState(false) // merge mode state
  const [baseDocId, setBaseDocId] = useState(null) // id of the base document
  const [isMergedView, setIsMergedView] = useState(false) // merged view state

  // Load documents from localStorage on mount
  useEffect(() => {
    const savedDocs = localStorage.getItem('docx-documents')
    if (savedDocs) {
      try {
        const parsed = JSON.parse(savedDocs)
        setDocuments(parsed)
      } catch (err) {
        console.error('Failed to load documents:', err)
      }
    }
  }, [])

  // Save documents to localStorage whenever it changes
  useEffect(() => {
    if (documents.length > 0) {
      localStorage.setItem('docx-documents', JSON.stringify(documents))
    }
  }, [documents])

  // Extract paragraph texts from HTML in order
  const extractParagraphTexts = (html) => {
    const div = document.createElement('div')
    div.innerHTML = html
    
    const paragraphs = []
    const elements = div.querySelectorAll('p, div, h1, h2, h3, h4, h5, h6, li, td, th')
    
    if (elements.length > 0) {
      elements.forEach(el => {
        const text = el.textContent || el.innerText || ''
        if (text.trim()) {
          paragraphs.push(text.trim())
        }
      })
    }
    
    // Fallback: if no structured elements, treat entire text as paragraphs
    if (paragraphs.length === 0) {
      const text = div.textContent || div.innerText || ''
      if (text.trim()) {
        const splitByDoubleNewline = text.split(/\n\s*\n/)
        if (splitByDoubleNewline.length > 1) {
          paragraphs.push(...splitByDoubleNewline.filter(p => p.trim()))
        } else {
          paragraphs.push(text.trim())
        }
      }
    }
    
    return paragraphs
  }

  // Create merged HTML with diff highlighting, preserving paragraph structure
  const createMergedHtml = (baseHtml, newHtml) => {
    const baseParagraphs = extractParagraphTexts(baseHtml)
    const newParagraphs = extractParagraphTexts(newHtml)
    
    // Use new document's structure - do diff paragraph by paragraph
    // If paragraphs don't align, do overall diff and split intelligently
    const mergedParagraphs = []
    
    if (newParagraphs.length > 0 && baseParagraphs.length > 0) {
      // Try paragraph-by-paragraph comparison first
      const maxLen = Math.max(newParagraphs.length, baseParagraphs.length)
      
      for (let i = 0; i < maxLen; i++) {
        const newPara = newParagraphs[i] || ''
        const basePara = baseParagraphs[i] || ''
        
        // If paragraphs exist in both, compare them
        if (newPara && basePara) {
          const paraDiffs = diffWords(basePara, newPara)
          let paraHtml = ''
          paraDiffs.forEach((part) => {
            if (part.added) {
              paraHtml += `<span class="diff-added">${escapeHtml(part.value)}</span>`
            } else if (part.removed) {
              paraHtml += `<span class="diff-removed">${escapeHtml(part.value)}</span>`
            } else {
              paraHtml += escapeHtml(part.value)
            }
          })
          mergedParagraphs.push(paraHtml.trim())
        } else if (newPara) {
          // New paragraph (only in new doc) - all green
          mergedParagraphs.push(`<span class="diff-added">${escapeHtml(newPara)}</span>`)
        } else if (basePara) {
          // Removed paragraph (only in base) - all red
          mergedParagraphs.push(`<span class="diff-removed">${escapeHtml(basePara)}</span>`)
        }
      }
    } else {
      // Fallback: do overall diff and split by paragraph markers
      const baseText = baseParagraphs.join('\n\n') || extractTextFromHtml(baseHtml)
      const newText = newParagraphs.join('\n\n') || extractTextFromHtml(newHtml)
      
      const diffs = diffWords(baseText, newText)
      
      // Rebuild with paragraph awareness
      let currentPara = ''
      diffs.forEach((part) => {
        const text = part.value
        
        // Check if this part contains paragraph breaks (double newlines)
        if (text.includes('\n\n')) {
          const segments = text.split('\n\n')
          segments.forEach((segment, idx) => {
            if (segment.trim()) {
              let styled = ''
              if (part.added) {
                styled = `<span class="diff-added">${escapeHtml(segment.trim())}</span>`
              } else if (part.removed) {
                styled = `<span class="diff-removed">${escapeHtml(segment.trim())}</span>`
              } else {
                styled = escapeHtml(segment.trim())
              }
              
              if (currentPara) {
                currentPara += ' ' + styled
              } else {
                currentPara = styled
              }
            }
            
            // Paragraph break - save current and start new
            if (idx < segments.length - 1) {
              if (currentPara.trim()) {
                mergedParagraphs.push(currentPara.trim())
                currentPara = ''
              }
            }
          })
        } else {
          // No paragraph break - add to current paragraph
          if (part.added) {
            currentPara += `<span class="diff-added">${escapeHtml(text.trim())}</span> `
          } else if (part.removed) {
            currentPara += `<span class="diff-removed">${escapeHtml(text.trim())}</span> `
          } else {
            currentPara += escapeHtml(text) + ' '
          }
        }
      })
      
      if (currentPara.trim()) {
        mergedParagraphs.push(currentPara.trim())
      }
      
      // If still empty, create from full diff
      if (mergedParagraphs.length === 0) {
        let fullContent = ''
        diffs.forEach((part) => {
          if (part.added) {
            fullContent += `<span class="diff-added">${escapeHtml(part.value)}</span>`
          } else if (part.removed) {
            fullContent += `<span class="diff-removed">${escapeHtml(part.value)}</span>`
          } else {
            fullContent += escapeHtml(part.value)
          }
        })
        // Split by any paragraph-like breaks
        const splits = fullContent.split(/\n\s*\n/)
        mergedParagraphs.push(...splits.filter(p => p.trim()))
      }
    }
    
    // Ensure we have at least one paragraph
    if (mergedParagraphs.length === 0) {
      mergedParagraphs.push('')
    }
    
    // Wrap each paragraph in <p> tags
    return `<div class="merged-content">${mergedParagraphs.map(p => `<p>${p}</p>`).join('')}</div>`
  }

  // Extract plain text from HTML (fallback)
  const extractTextFromHtml = (html) => {
    const div = document.createElement('div')
    div.innerHTML = html
    return div.textContent || div.innerText || ''
  }

  // Escape HTML to prevent XSS
  const escapeHtml = (text) => {
    const div = document.createElement('div')
    div.textContent = text
    return div.innerHTML
  }

  // Generate versioned filename
  const generateVersionedName = (baseName) => {
    // Remove .docx extension to get base name
    const nameWithoutExt = baseName.replace(/\.docx$/i, '')
    const extension = '.docx'
    
    // Find the highest existing version number
    let maxVersion = 0
    const versionPattern = new RegExp(`^${nameWithoutExt.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}_v(\\d+)\\.docx$`, 'i')
    
    documents.forEach(doc => {
      const match = doc.name.match(versionPattern)
      if (match) {
        const version = parseInt(match[1], 10)
        if (version > maxVersion) {
          maxVersion = version
        }
      }
    })
    
    // Increment version
    const newVersion = maxVersion + 1
    
    return `${nameWithoutExt}_v${newVersion}${extension}`
  }

  const handleFileUpload = async (event) => {
    const file = event.target.files[0]
    
    if (!file) return
    
    // Check if file is a DOCX file
    if (!file.name.endsWith('.docx') && !file.type.includes('wordprocessingml')) {
      setError('Please upload a .docx file')
      return
    }

    setError(null)
    setLoading(true)

    try {
      const arrayBuffer = await file.arrayBuffer()
      const result = await mammoth.convertToHtml({ arrayBuffer })
      const htmlContent = result.value
      
      if (result.messages.length > 0) {
        console.warn('Conversion warnings:', result.messages)
      }

      // If in merge mode and base document is selected
      if (mergeMode && baseDocId) {
        const baseDoc = documents.find(doc => doc.id === baseDocId)
        if (baseDoc) {
          // Create merged view
          const mergedHtml = createMergedHtml(baseDoc.html, htmlContent)
          
          // Generate versioned filename
          const versionedName = generateVersionedName(baseDoc.name)
          
          // Create and save merged document
          const mergedDocId = Date.now().toString()
          const mergedDoc = {
            id: mergedDocId,
            name: versionedName,
            html: mergedHtml,
            uploadDate: new Date().toISOString()
          }
          
          // Add merged document to list
          setDocuments(prev => [mergedDoc, ...prev])
          
          // Display merged view
          setDocumentHtml(mergedHtml)
          setFileName(versionedName)
          setIsMergedView(true)
          setSelectedDocId(mergedDocId)
          
          // Reset merge mode
          setMergeMode(false)
          setBaseDocId(null)
        }
      } else {
        // Normal upload
        setIsMergedView(false)
        
        // Create document entry
        const docId = Date.now().toString()
        const newDoc = {
          id: docId,
          name: file.name,
          html: htmlContent,
          uploadDate: new Date().toISOString()
        }

        // Add to documents list
        setDocuments(prev => [newDoc, ...prev])
        
        // Set as current document
        setDocumentHtml(htmlContent)
        setFileName(file.name)
        setSelectedDocId(docId)
      }
      
    } catch (err) {
      setError('Failed to process document: ' + err.message)
      setDocumentHtml(null)
    } finally {
      setLoading(false)
      // Reset file input
      const fileInput = document.getElementById('file-input')
      if (fileInput) fileInput.value = ''
      const mergeInput = document.getElementById('merge-input')
      if (mergeInput) mergeInput.value = ''
    }
  }

  const handleMergeUpload = async (event) => {
    // Same handler but will check mergeMode in handleFileUpload
    await handleFileUpload(event)
  }

  const handleClear = () => {
    setDocumentHtml(null)
    setFileName(null)
    setError(null)
    setSelectedDocId(null)
    setIsMergedView(false)
    setMergeMode(false)
    setBaseDocId(null)
    // Reset file input
    const fileInput = document.getElementById('file-input')
    if (fileInput) fileInput.value = ''
    const mergeInput = document.getElementById('merge-input')
    if (mergeInput) mergeInput.value = ''
  }

  const handleEnableMerge = () => {
    setMergeMode(true)
    setIsMergedView(false)
    setDocumentHtml(null)
    setFileName(null)
    setSelectedDocId(null)
  }

  const handleCancelMerge = () => {
    setMergeMode(false)
    setBaseDocId(null)
  }

  const handleSelectBaseDoc = (docId) => {
    if (mergeMode) {
      setBaseDocId(docId)
    } else {
      handleDocumentSelect(documents.find(doc => doc.id === docId))
    }
  }

  const handleDocumentSelect = (doc) => {
    if (doc) {
      setDocumentHtml(doc.html)
      setFileName(doc.name)
      setSelectedDocId(doc.id)
      setIsMergedView(false)
      setError(null)
    }
  }

  const handleDeleteDocument = (docId, e) => {
    e.stopPropagation()
    const updatedDocs = documents.filter(doc => doc.id !== docId)
    setDocuments(updatedDocs)
    
    if (selectedDocId === docId) {
      handleClear()
    }
    
    if (updatedDocs.length === 0) {
      localStorage.removeItem('docx-documents')
    } else {
      localStorage.setItem('docx-documents', JSON.stringify(updatedDocs))
    }
  }

  const formatDate = (dateString) => {
    const date = new Date(dateString)
    return date.toLocaleDateString() + ' ' + date.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })
  }

  return (
    <div className="app">
      <div className="app-container">
        <aside className="sidebar">
          <div className="sidebar-header">
            <h2>DOCX Viewer</h2>
          </div>
          
          <div className="sidebar-actions">
            <input
              type="file"
              id="file-input"
              accept=".docx"
              onChange={handleFileUpload}
              style={{ display: 'none' }}
            />
            <input
              type="file"
              id="merge-input"
              accept=".docx"
              onChange={handleMergeUpload}
              style={{ display: 'none' }}
            />
            
            {!mergeMode ? (
              <>
                <label htmlFor="file-input" className="upload-button">
                  {loading ? 'Processing...' : 'Upload Document'}
                </label>
                
                {documents.length > 0 && (
                  <button onClick={handleEnableMerge} className="merge-button">
                    Enable Merge Mode
                  </button>
                )}
                
                {fileName && !loading && (
                  <button onClick={handleClear} className="clear-button">
                    Clear View
                  </button>
                )}
              </>
            ) : (
              <>
                <div className="merge-info">
                  <p className="merge-label">Merge Mode Active</p>
                  <p className="merge-instruction">
                    {baseDocId ? 'Select new file to merge' : 'Select base document'}
                  </p>
                </div>
                
                {baseDocId && (
                  <label htmlFor="merge-input" className="upload-button">
                    {loading ? 'Processing...' : 'Upload File to Merge'}
                  </label>
                )}
                
                <button onClick={handleCancelMerge} className="cancel-button">
                  Cancel Merge
                </button>
              </>
            )}
          </div>

          {error && (
            <div className="error-message">
              {error}
            </div>
          )}

          <div className="documents-section">
            <h3>Documents ({documents.length})</h3>
            <div className="documents-list">
              {documents.length === 0 ? (
                <div className="empty-state">
                  <p>No documents uploaded yet</p>
                </div>
              ) : (
                documents.map((doc) => (
                  <div
                    key={doc.id}
                    className={`document-item ${
                      selectedDocId === doc.id ? 'active' : ''
                    } ${
                      mergeMode && baseDocId === doc.id ? 'merge-selected' : ''
                    }`}
                    onClick={() => handleSelectBaseDoc(doc.id)}
                  >
                    <div className="document-item-info">
                      <div className="document-item-name">{doc.name}</div>
                      <div className="document-item-date">{formatDate(doc.uploadDate)}</div>
                      {mergeMode && baseDocId === doc.id && (
                        <div className="merge-badge">Base Document</div>
                      )}
                    </div>
                    {!mergeMode && (
                      <button
                        className="delete-button"
                        onClick={(e) => handleDeleteDocument(doc.id, e)}
                        title="Delete document"
                      >
                        ×
                      </button>
                    )}
                  </div>
                ))
              )}
            </div>
          </div>
        </aside>

        <main className="main-content">
          {loading && (
            <div className="loading">
              <div className="spinner"></div>
              <p>Loading document...</p>
            </div>
          )}

          {!loading && documentHtml && (
            <div className="document-viewer">
              <div className="document-header">
                <h2>{fileName}</h2>
              </div>
              <div 
                className="document-content"
                dangerouslySetInnerHTML={{ __html: documentHtml }}
              />
            </div>
          )}

          {!documentHtml && !loading && (
            <div className="placeholder">
              <p>Select or upload a DOCX file to view its contents</p>
            </div>
          )}
        </main>
      </div>
    </div>
  )
}

export default App
