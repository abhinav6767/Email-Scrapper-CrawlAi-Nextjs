"use client";

import React, { useState, useRef } from 'react';
import { Download, Globe, Mail, Search, AlertCircle, CheckCircle, Clock, FileText, Github, Linkedin } from 'lucide-react';
import * as XLSX from 'xlsx';

const EmailExtractorApp = () => {
  const [urls, setUrls] = useState('');
  const [isProcessing, setIsProcessing] = useState(false);
  const [results, setResults] = useState(null);
  const [currentProgress, setCurrentProgress] = useState('');
  const [error, setError] = useState('');
  const [maxPages, setMaxPages] = useState(5);
  const fileInputRef = useRef(null);

  // Sample file download function
  const downloadSampleFile = () => {
    const sampleContent = `https://example.com
https://google.com
https://github.com
https://stackoverflow.com
https://medium.com
https://techcrunch.com
facebook.com
twitter.com
linkedin.com
reddit.com

# Instructions:
# - Add one URL per line
# - URLs can include or exclude 'https://' prefix
# - Blank lines and lines starting with # are ignored
# - Maximum recommended: 50 URLs per batch for optimal performance`;

    const blob = new Blob([sampleContent], { type: 'text/plain' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'sample_urls.txt';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  // Email extraction regex patterns
  const extractEmailsFromText = (text) => {
    if (!text) return [];
    
    const emailPatterns = [
      /\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b/g,
      /mailto:([A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,})/g,
      /["\']([A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,})["\']/g,
    ];
    
    const emails = new Set();
    
    emailPatterns.forEach(pattern => {
      const matches = text.match(pattern);
      if (matches) {
        matches.forEach(match => {
          const email = match.replace(/mailto:|["\']|>/g, '').toLowerCase().trim();
          if (email.includes('@') && email.includes('.') && email.length > 5) {
            emails.add(email);
          }
        });
      }
    });
    
    return Array.from(emails);
  };

  // Simulate web scraping (in a real app, this would call your backend API)
  const simulateWebScraping = async (urlList) => {
    const mockResults = [];
    
    for (let i = 0; i < urlList.length; i++) {
      const url = urlList[i];
      setCurrentProgress(`Processing ${url} (${i + 1}/${urlList.length})`);
      
      // Simulate processing delay
      await new Promise(resolve => setTimeout(resolve, 2000));
      
      // Generate mock email data (replace with actual API call)
      const mockEmails = [
        `info@${new URL(url).hostname.replace('www.', '')}`,
        `contact@${new URL(url).hostname.replace('www.', '')}`,
        `support@${new URL(url).hostname.replace('www.', '')}`,
      ].filter(() => Math.random() > 0.3); // Randomly include emails
      
      const mockPages = Math.floor(Math.random() * maxPages) + 1;
      
      mockResults.push({
        baseUrl: url,
        emailsFound: mockEmails,
        pagesScraped: mockPages,
        status: mockEmails.length > 0 ? 'success' : 'no_emails',
        pageResults: Array.from({ length: mockPages }, (_, idx) => ({
          url: `${url}${idx === 0 ? '' : '/page-' + idx}`,
          emails: idx === 0 ? mockEmails : [],
          success: true
        }))
      });
    }
    
    return mockResults;
  };

  const handleSubmit = async () => {
    if (!urls.trim()) {
      setError('Please enter at least one URL');
      return;
    }

    const urlList = urls.split('\n')
      .map(url => url.trim())
      .filter(url => url.length > 0)
      .map(url => url.startsWith('http') ? url : `https://${url}`);

    if (urlList.length === 0) {
      setError('Please enter valid URLs');
      return;
    }

    setIsProcessing(true);
    setError('');
    setResults(null);
    setCurrentProgress('Starting extraction...');

    try {
      const extractionResults = await simulateWebScraping(urlList);
      setResults(extractionResults);
      setCurrentProgress('Extraction completed!');
    } catch (err) {
      setError('Failed to extract emails. Please try again.');
      console.error(err);
    } finally {
      setIsProcessing(false);
    }
  };

  const downloadExcel = () => {
    if (!results) return;

    const wb = XLSX.utils.book_new();

    // Summary Sheet
    const summaryData = results.map((result, idx) => ({
      'S.No': idx + 1,
      'Website': result.baseUrl,
      'Pages Scraped': result.pagesScraped,
      'Emails Found': result.emailsFound.length,
      'Status': result.status === 'success' ? 'Success' : 'No Emails',
      'Email List': result.emailsFound.join('; ')
    }));

    const summaryWs = XLSX.utils.json_to_sheet(summaryData);
    XLSX.utils.book_append_sheet(wb, summaryWs, 'Summary');

    // All Unique Emails Sheet
    const allEmails = new Set();
    results.forEach(result => {
      result.emailsFound.forEach(email => allEmails.add(email));
    });

    const uniqueEmailsData = Array.from(allEmails).map((email, idx) => ({
      'S.No': idx + 1,
      'Email': email,
      'Domain': email.split('@')[1],
      'Found On': results.filter(r => r.emailsFound.includes(email)).map(r => r.baseUrl).join('; ')
    }));

    if (uniqueEmailsData.length > 0) {
      const emailsWs = XLSX.utils.json_to_sheet(uniqueEmailsData);
      XLSX.utils.book_append_sheet(wb, emailsWs, 'All Unique Emails');
    }

    // Detailed Results Sheet
    const detailedData = [];
    results.forEach(result => {
      result.pageResults.forEach(page => {
        detailedData.push({
          'Base Website': result.baseUrl,
          'Page URL': page.url,
          'Success': page.success ? 'Yes' : 'No',
          'Emails Found': page.emails.length,
          'Email List': page.emails.join('; ')
        });
      });
    });

    const detailedWs = XLSX.utils.json_to_sheet(detailedData);
    XLSX.utils.book_append_sheet(wb, detailedWs, 'Detailed Results');

    // Statistics Sheet
    const stats = [
      ['Total Websites Processed', results.length],
      ['Websites with Emails', results.filter(r => r.emailsFound.length > 0).length],
      ['Total Pages Scraped', results.reduce((sum, r) => sum + r.pagesScraped, 0)],
      ['Total Emails Found', results.reduce((sum, r) => sum + r.emailsFound.length, 0)],
      ['Unique Emails', allEmails.size],
      ['Success Rate (%)', Math.round((results.filter(r => r.emailsFound.length > 0).length / results.length) * 100)],
      ['Report Generated', new Date().toLocaleString()]
    ];

    const statsWs = XLSX.utils.aoa_to_sheet([['Metric', 'Value'], ...stats]);
    XLSX.utils.book_append_sheet(wb, statsWs, 'Statistics');

    // Download file
    XLSX.writeFile(wb, `email_extraction_report_${Date.now()}.xlsx`);
  };

  const handleFileUpload = (event) => {
    const file = event.target.files[0];
    if (file) {
      const reader = new FileReader();
      reader.onload = (e) => {
        const content = e.target.result;
        // Filter out comments and empty lines
        const cleanUrls = content
          .split('\n')
          .map(line => line.trim())
          .filter(line => line.length > 0 && !line.startsWith('#'))
          .join('\n');
        setUrls(cleanUrls);
      };
      reader.readAsText(file);
    }
  };

  const totalEmails = results ? results.reduce((sum, r) => sum + r.emailsFound.length, 0) : 0;
  const uniqueEmails = results ? new Set(results.flatMap(r => r.emailsFound)).size : 0;
  const successRate = results ? Math.round((results.filter(r => r.emailsFound.length > 0).length / results.length) * 100) : 0;

  return (
    <div className="min-h-screen bg-gradient-to-br from-blue-50 via-white to-purple-50">
      {/* Header */}
      <div className="bg-white shadow-sm border-b">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-6">
          <div className="flex items-center justify-between">
            <div className="flex items-center space-x-3">
              <div className="bg-gradient-to-r from-blue-600 to-purple-600 p-3 rounded-xl">
                <Mail className="h-8 w-8 text-white" />
              </div>
              <div>
                <h1 className="text-3xl font-bold text-gray-900">Email Extractor Pro</h1>
                <p className="text-gray-600">Deep web crawling for lead generation</p>
              </div>
            </div>
            <div className="flex items-center space-x-4">
              <a href="https://github.com/abhinav6767/" target="_blank" rel="noopener noreferrer" className="flex items-center space-x-2 text-gray-600 hover:text-blue-600 transition-colors">
                <Github className="h-5 w-5" />
                <span>GitHub</span>
              </a>
              <a href="https://www.linkedin.com/in/abhinav-saxena-b423981b1/" target="_blank" rel="noopener noreferrer" className="flex items-center space-x-2 text-gray-600 hover:text-blue-600 transition-colors">
                <Linkedin className="h-5 w-5" />
                <span>LinkedIn</span>
              </a>
            </div>
          </div>
        </div>
      </div>

      <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-8">
        <div className="grid grid-cols-1 lg:grid-cols-3 gap-8">
          {/* Input Panel */}
          <div className="lg:col-span-1">
            <div className="bg-white rounded-2xl shadow-xl p-6 border border-gray-100">
              <h2 className="text-xl font-bold text-gray-900 mb-6 flex items-center">
                <Globe className="h-6 w-6 text-blue-600 mr-2" />
                Input URLs
              </h2>

              <div className="space-y-6">
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-2">
                    Website URLs (one per line)
                  </label>
                  <textarea
                    value={urls}
                    onChange={(e) => setUrls(e.target.value)}
                    placeholder="https://example.com&#10;https://another-site.com&#10;company-website.com"
                    className="w-full h-40 px-4 py-3 border border-gray-300 rounded-xl focus:ring-2 focus:ring-blue-500 focus:border-transparent resize-none text-sm text-black"
                    disabled={isProcessing}
                  />
                </div>

                <div className="space-y-3">
                  <div className="flex items-center justify-between">
                    <button
                      onClick={() => fileInputRef.current?.click()}
                      className="flex items-center space-x-2 text-sm text-blue-600 hover:text-blue-700 transition-colors"
                      disabled={isProcessing}
                    >
                      <FileText className="h-4 w-4" />
                      <span>Upload URL file</span>
                    </button>
                    <button
                      onClick={downloadSampleFile}
                      className="flex items-center space-x-2 text-sm text-green-600 hover:text-green-700 transition-colors font-medium"
                    >
                      <Download className="h-4 w-4" />
                      <span>Download Sample</span>
                    </button>
                  </div>
                  <div className="text-xs text-gray-500 bg-blue-50 p-2 rounded-lg">
                    💡 <strong>Pro tip:</strong> Download the sample file to see the correct format and avoid upload errors
                  </div>
                  <input
                    ref={fileInputRef}
                    type="file"
                    accept=".txt,.csv"
                    onChange={handleFileUpload}
                    className="hidden"
                  />
                </div>

                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-2">
                    Max pages per site
                  </label>
                  <select
                    value={maxPages}
                    onChange={(e) => setMaxPages(Number(e.target.value))}
                    className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-blue-500 focus:border-transparent text-black"
                    disabled={isProcessing}
                  >
                    <option value={3}>3 pages</option>
                    <option value={5}>5 pages</option>
                    <option value={7}>7 pages</option>
                    <option value={10}>10 pages</option>
                  </select>
                </div>

                {error && (
                  <div className="flex items-center space-x-2 text-red-600 bg-red-50 p-3 rounded-lg">
                    <AlertCircle className="h-5 w-5 flex-shrink-0" />
                    <span className="text-sm">{error}</span>
                  </div>
                )}

                <button
                  onClick={handleSubmit}
                  disabled={isProcessing}
                  className="w-full bg-gradient-to-r from-blue-600 to-purple-600 text-white py-3 px-6 rounded-xl font-semibold hover:from-blue-700 hover:to-purple-700 disabled:opacity-50 disabled:cursor-not-allowed transition-all duration-200 flex items-center justify-center space-x-2"
                >
                  {isProcessing ? (
                    <>
                      <Clock className="h-5 w-5 animate-spin" />
                      <span>Processing...</span>
                    </>
                  ) : (
                    <>
                      <Search className="h-5 w-5" />
                      <span>Extract Emails</span>
                    </>
                  )}
                </button>

                {isProcessing && currentProgress && (
                  <div className="text-center text-sm text-gray-600 bg-blue-50 p-3 rounded-lg">
                    {currentProgress}
                  </div>
                )}
              </div>
            </div>
          </div>

          {/* Results Panel */}
          <div className="lg:col-span-2">
            {results ? (
              <div className="space-y-6">
                {/* Statistics Cards */}
                <div className="grid grid-cols-2 md:grid-cols-4 gap-4">
                  <div className="bg-white p-6 rounded-xl shadow-lg border border-gray-100">
                    <div className="text-3xl font-bold text-blue-600">{results.length}</div>
                    <div className="text-sm text-gray-600">Websites</div>
                  </div>
                  <div className="bg-white p-6 rounded-xl shadow-lg border border-gray-100">
                    <div className="text-3xl font-bold text-green-600">{totalEmails}</div>
                    <div className="text-sm text-gray-600">Total Emails</div>
                  </div>
                  <div className="bg-white p-6 rounded-xl shadow-lg border border-gray-100">
                    <div className="text-3xl font-bold text-purple-600">{uniqueEmails}</div>
                    <div className="text-sm text-gray-600">Unique Emails</div>
                  </div>
                  <div className="bg-white p-6 rounded-xl shadow-lg border border-gray-100">
                    <div className="text-3xl font-bold text-orange-600">{successRate}%</div>
                    <div className="text-sm text-gray-600">Success Rate</div>
                  </div>
                </div>

                {/* Download Button */}
                <div className="flex justify-end">
                  <button
                    onClick={downloadExcel}
                    className="bg-green-600 hover:bg-green-700 text-white px-6 py-3 rounded-xl font-semibold transition-colors flex items-center space-x-2"
                  >
                    <Download className="h-5 w-5" />
                    <span>Download Excel Report</span>
                  </button>
                </div>

                {/* Results List */}
                <div className="bg-white rounded-2xl shadow-xl border border-gray-100">
                  <div className="p-6 border-b border-gray-200">
                    <h2 className="text-xl font-bold text-gray-900">Extraction Results</h2>
                  </div>
                  <div className="divide-y divide-gray-200">
                    {results.map((result, index) => (
                      <div key={index} className="p-6">
                        <div className="flex items-start justify-between mb-4">
                          <div className="flex-1">
                            <div className="flex items-center space-x-2 mb-2">
                              <Globe className="h-5 w-5 text-gray-400" />
                              <span className="font-semibold text-gray-900 truncate">{result.baseUrl}</span>
                              {result.emailsFound.length > 0 ? (
                                <CheckCircle className="h-5 w-5 text-green-500 flex-shrink-0" />
                              ) : (
                                <AlertCircle className="h-5 w-5 text-yellow-500 flex-shrink-0" />
                              )}
                            </div>
                            <div className="text-sm text-gray-600">
                              {result.pagesScraped} pages scraped • {result.emailsFound.length} emails found
                            </div>
                          </div>
                        </div>
                        
                        {result.emailsFound.length > 0 && (
                          <div className="bg-gray-50 rounded-lg p-4">
                            <div className="text-sm font-medium text-gray-700 mb-2">Found Emails:</div>
                            <div className="flex flex-wrap gap-2">
                              {result.emailsFound.map((email, idx) => (
                                <span
                                  key={idx}
                                  className="bg-blue-100 text-blue-800 px-3 py-1 rounded-full text-sm font-medium"
                                >
                                  {email}
                                </span>
                              ))}
                            </div>
                          </div>
                        )}
                      </div>
                    ))}
                  </div>
                </div>
              </div>
            ) : (
              <div className="bg-white rounded-2xl shadow-xl p-12 text-center border border-gray-100">
                <div className="bg-gray-100 w-24 h-24 rounded-full flex items-center justify-center mx-auto mb-6">
                  <Mail className="h-12 w-12 text-gray-400" />
                </div>
                <h2 className="text-2xl font-bold text-gray-900 mb-4">Ready to Extract Emails</h2>
                <p className="text-gray-600 max-w-md mx-auto">
                  Enter your target websites and let our intelligent crawler find contact emails across multiple pages. 
                  Perfect for lead generation and business outreach campaigns.
                </p>
              </div>
            )}
          </div>
        </div>
      </div>
    </div>
  );
};

export default EmailExtractorApp;