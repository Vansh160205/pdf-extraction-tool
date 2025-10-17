import React, { useState } from 'react';
import axios from 'axios';
import './App.css';

function App() {
  const [selectedFile, setSelectedFile] = useState(null);
  const [templateId, setTemplateId] = useState('template1');
  const [isLoading, setIsLoading] = useState(false);
  const [message, setMessage] = useState('');

  const handleFileChange = (event) => {
    setSelectedFile(event.target.files[0]);
    setMessage(''); // Clear any previous messages
  };

  const handleTemplateChange = (event) => {
    setTemplateId(event.target.value);
  };

  const handleSubmit = async (event) => {
    event.preventDefault();

    if (!selectedFile) {
      setMessage('Please select a PDF file first.');
      return;
    }

    setIsLoading(true);
    setMessage('');

    const formData = new FormData();
    formData.append('file', selectedFile);
    formData.append('template_id', templateId);

    try {
      const response = await axios.post('http://localhost:8000/extract/', formData, {
        responseType: 'blob', // Important: tells axios to expect a file back
      });

      // Create a URL for the blob
      const file = new Blob([response.data], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const fileURL = URL.createObjectURL(file);
      
      // Create a temporary link to trigger the download
      const link = document.createElement('a');
      link.href = fileURL;
      const fileName = `extracted_data_${templateId}.xlsx`;
      link.setAttribute('download', fileName);
      document.body.appendChild(link);
      link.click();

      // Clean up
      link.parentNode.removeChild(link);
      URL.revokeObjectURL(fileURL);
      
      setMessage(`Success! Your file "${fileName}" has been downloaded.`);

    } catch (error) {
      // The backend sends errors as JSON, so we need to parse the blob to read the message
      const errorBlob = error.response.data;
      const reader = new FileReader();
      reader.onload = function() {
        const errorData = JSON.parse(this.result);
        setMessage(`Error: ${errorData.detail || 'Something went wrong.'}`);
      };
      reader.readAsText(errorBlob);

    } finally {
      setIsLoading(false);
    }
  };

  return (
    <div className="App">
      <header className="App-header">
        <h1>📄 PDF Data Extractor</h1>
        <p>Upload a PDF and select a template to extract structured data into an Excel file.</p>
        
        <form onSubmit={handleSubmit} className="upload-form">
          <div className="form-group">
            <label htmlFor="template-select">Choose a Template:</label>
            <select id="template-select" value={templateId} onChange={handleTemplateChange}>
              <option value="template1">Private Equity Funds</option>
              <option value="template2">Fund Financial Statements</option>
            </select>
          </div>
          
          <div className="form-group">
            <label htmlFor="file-upload">Upload PDF File:</label>
            <input 
              id="file-upload" 
              type="file" 
              accept="application/pdf" 
              onChange={handleFileChange} 
            />
          </div>
          
          <button type="submit" disabled={isLoading}>
            {isLoading ? 'Processing...' : 'Extract & Download'}
          </button>
        </form>

        {message && <p className={`message ${message.startsWith('Error') ? 'error' : 'success'}`}>{message}</p>}
      </header>
    </div>
  );
}

export default App;