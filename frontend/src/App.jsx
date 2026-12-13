
import { useState } from 'react'
import './App.css'

function App() {
  const [file, setFile] = useState(null)
  const [dragging, setDragging] = useState(false)
  const [style, setStyle] = useState('Professional')
  const [duration, setDuration] = useState('10 minutes')
  const [status, setStatus] = useState('')
  const [loading, setLoading] = useState(false)
  const [progress, setProgress] = useState(0)
  const [result, setResult] = useState(null)

  const handleFile = (selectedFile) => {
    if (!selectedFile) return

    const valid = /\.(pptx|pdf)$/i.test(selectedFile.name)

    if (!valid) {
      setStatus('Please upload a PPTX or PDF file.')
      return
    }

    setFile(selectedFile)
    setStatus('')
  }

  const copyScript = async (content) => {
    try {
      await navigator.clipboard.writeText(content)
      setStatus('Script copied successfully!')
    } catch (error) {
      setStatus('Unable to copy script.')
    }
  }

  const downloadAllScripts = () => {
    if (!result?.slides?.length) return

    const fullText = result.slides.map((slide) => (
      `SLIDE ${slide.slide_number}\n\n${slide.content}`
    )).join('\n\n==============================\n\n')

    const blob = new Blob([fullText], {
      type: 'text/plain;charset=utf-8'
    })

    const url = URL.createObjectURL(blob)
    const link = document.createElement('a')
    link.href = url
    link.download = 'SlideSpeak-AI-Scripts.txt'
    link.click()
    URL.revokeObjectURL(url)
  }
  const handleGenerate = async () => {
    if (!file) {
      setStatus('Please upload a presentation first.')
      return
    }

    if (file.size > 20 * 1024 * 1024) {
      setStatus('File size must not exceed 20 MB.')
      return
    }

    setLoading(true)
    setProgress(0)

    const progressTimer = setInterval(() => {
      setProgress((previous) => {
        if (previous >= 90) return 90
        return previous + 1
      })
    }, 1000)
    setStatus('Uploading and analyzing your presentation...')
    setResult(null)

    try {
      const formData = new FormData()
      formData.append('file', file)
      formData.append('style', style)
      formData.append('duration', duration)

      const response = await fetch('https://slidespeak-ai.onrender.com/upload', {
        method: 'POST',
        body: formData
      })

      const data = await response.json()

      if (!response.ok) {
        throw new Error(data.detail || 'Upload failed.')
      }

      setResult(data)
      clearInterval(progressTimer)
      setProgress(100)
      setStatus('Presentation uploaded and analyzed successfully!')
    } catch (error) {
      console.error(error)
      setProgress(0)
      setStatus(`Error: ${error.message}`)
    } finally {
      clearInterval(progressTimer)
      setLoading(false)
    }
  }

  return (
    <div className="app">
      <header className="navbar">
        <div className="brand">
          <div className="brand-icon">S</div>
          <span>SlideSpeak<span className="brand-ai"> AI</span></span>
        </div>

        <nav>
          <a href="#home">Home</a>
          <a href="#features">Features</a>
          <a href="#workspace">Workspace</a>
        </nav>

        <div className="nav-status">
          <span className="status-dot"></span>
          AI Presentation Assistant
        </div>
      </header>

      <main id="home">
        <section className="hero">
          <div className="eyebrow">
            <span>✦</span> YOUR AI-POWERED PRESENTATION ASSISTANT
          </div>

          <h1>
            Turn Your Slides<br />
            Into <span>Great Speeches.</span>
          </h1>

          <p className="hero-description">
            Upload your presentation and let AI create natural,
            professional speaking scripts for every slide.
          </p>

          <div className="workspace" id="workspace">
            <div className="section-heading">
              <div>
                <h2>Create Your Presentation Script</h2>
                <p>Start by uploading your presentation file.</p>
              </div>
              <span className="step-label">STEP 01 / 02</span>
            </div>

            <label
              className={`upload-area ${dragging ? 'dragging' : ''}`}
              onDragOver={(e) => {
                e.preventDefault()
                setDragging(true)
              }}
              onDragLeave={() => setDragging(false)}
              onDrop={(e) => {
                e.preventDefault()
                setDragging(false)
                handleFile(e.dataTransfer.files[0])
              }}
            >
              <input
                type="file"
                accept=".pptx,.pdf"
                onChange={(e) => handleFile(e.target.files[0])}
                hidden
              />

              <div className="upload-icon">↑</div>

              {file ? (
                <>
                  <h3>{file.name}</h3>
                  <p>Your presentation is ready to process.</p>
                </>
              ) : (
                <>
                  <h3>Upload Your Presentation</h3>
                  <p>Drag and drop your file here, or click to browse.</p>
                </>
              )}

              <span className="file-types">PPTX or PDF · Maximum file size: 20 MB</span>
            </label>

            <div className="settings">
              <div className="setting">
                <label htmlFor="style">Speaking Style</label>
                <select
                  id="style"
                  value={style}
                  onChange={(e) => setStyle(e.target.value)}
                >
                  <option>Professional</option>
                  <option>Academic</option>
                  <option>Conversational</option>
                  <option>Persuasive</option>
                </select>
              </div>

              <div className="setting">
                <label htmlFor="duration">Presentation Duration</label>
                <select
                  id="duration"
                  value={duration}
                  onChange={(e) => setDuration(e.target.value)}
                >
                  <option>5 minutes</option>
                  <option>10 minutes</option>
                  <option>15 minutes</option>
                  <option>20 minutes</option>
                  <option>30 minutes</option>
                </select>
              </div>
            </div>

            <button
              className="generate-button"
              onClick={handleGenerate}
              disabled={loading}
            >
              {loading ? 'Processing...' : 'Generate AI Script →'}
            </button>

            {loading && (
              <div className="progress-container">
                <div className="progress-info">
                  <span>Generating your scripts...</span>
                  <span>{progress}%</span>
                </div>

                <div
                  className="progress-track"
                  role="progressbar"
                  aria-valuenow={progress}
                  aria-valuemin="0"
                  aria-valuemax="100"
                >
                  <div
                    className="progress-fill"
                    style={{ width: `${progress}%` }}
                  />
                </div>

                <p>Please wait while AI processes your presentation.</p>
              </div>
            )}

            {status && <p className="status-message">{status}</p>}
            {result && (
              <div className="results-section">
                <div className="results-header">
                  <div>
                    <span className="step-label">STEP 02 / 02</span>
                    <h2>Your AI-Generated Speaking Scripts</h2>
                    <p>Your presentation scripts are ready.</p>
                  </div>
                  <div className="results-summary">
                    <strong>{result.total_slides}</strong>
                    <span>Slides</span>
                  </div>
                </div>

                <div className="results-meta">
                  <span>Style: {result.speaking_style}</span>
                  <span>Duration: {result.duration}</span>
                  <span>Model: {result.model}</span>
                </div>

                <button
                  className="download-all-button"
                  onClick={downloadAllScripts}
                >
                  ↓ Download All Scripts
                </button>

                {result.slides?.map((slide) => (
                  <div className="slide-result" key={slide.slide_number}>
                    <div className="slide-result-header">
                      <h3>Slide {slide.slide_number}</h3>
                      <div className="slide-actions">
                        <span>AI GENERATED SCRIPT</span>
                        <button
                          className="copy-button"
                          onClick={() => copyScript(slide.content)}
                        >
                          Copy Script
                        </button>
                      </div>
                    </div>

                    <div className="script-content">
                      {slide.content.split('\n').map((line, index) => {
                        const cleanedLine = line.replace(/\*\*/g, '')
                        return (
                          <p key={index}>
                            {cleanedLine || '\u00A0'}
                          </p>
                        )
                      })}
                    </div>
                  </div>
                ))}
              </div>
            )}
          </div>

          <div className="trust-note">
            <span>✓</span> Simple workflow
            <span>·</span>
            <span>✓</span> Slide-by-slide scripts
            <span>·</span>
            <span>✓</span> English output
          </div>
        </section>

        <section className="features" id="features">
          <div className="feature-card">
            <div className="feature-icon">01</div>
            <h3>Upload Slides</h3>
            <p>Import your PowerPoint or PDF presentation.</p>
          </div>

          <div className="feature-card">
            <div className="feature-icon">02</div>
            <h3>AI Analysis</h3>
            <p>Let AI understand your slides and key points.</p>
          </div>

          <div className="feature-card">
            <div className="feature-icon">03</div>
            <h3>Generate Scripts</h3>
            <p>Get natural English speaking scripts for every slide.</p>
          </div>
        </section>
      </main>

      <footer>
        <div className="brand">
          <div className="brand-icon small">S</div>
          <span>SlideSpeak<span className="brand-ai"> AI</span></span>
        </div>
        <p>Make every presentation speak for itself.</p>
        <span>© 2026 SlideSpeak AI</span>
      </footer>
    </div>
  )
}

export default App
