import React, { useState, useEffect, useCallback, useRef } from 'react';
import axios from 'axios';
import { ToastContainer, toast } from 'react-toastify';
import * as XLSX from 'xlsx';
import { saveAs } from 'file-saver';
import 'react-toastify/dist/ReactToastify.css';
import './App.css';

// Global axios configuration
axios.defaults.timeout = 300000; // 5 minutes
axios.defaults.maxContentLength = 50 * 1024 * 1024; // 50MB

const App = () => {
  const [structure, setStructure] = useState(null);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState(null);
  const [expandedFolders, setExpandedFolders] = useState({});
  const [countryData, setCountryData] = useState({});
  const [pagination, setPagination] = useState({});
  const [searchTerm, setSearchTerm] = useState('');
  const [searchField, setSearchField] = useState('name');
  const [isTestData, setIsTestData] = useState(false);
  const [stats, setStats] = useState(null);
  const [currentSearches, setCurrentSearches] = useState({});
  const [searchLoading, setSearchLoading] = useState({});
  const [downloadLoading, setDownloadLoading] = useState({});

  // New states for advanced filters
  const [filters, setFilters] = useState({
    withEmail: false,
    withPhone: false,
    withCountryPhone: false
  });

  // Cache for country data and reference for debounce
  const [dataCache, setDataCache] = useState(new Map());
  const searchDebounceTimeout = useRef(null);

  // Function to format folder names
  const formatFolderName = (folderName) => {
    if (folderName.startsWith('folder_')) {
      const folderNumber = folderName.split('_')[1];
      return `Folder ${folderNumber}`;
    }
    return folderName;
  };

  const loadStructure = async () => {
    try {
      setLoading(true);
      setError(null);
      setIsTestData(false);
      const response = await axios.get('http://localhost:3001/api/structure');
      setStructure(response.data.data);
      setStats(response.data.stats);
      
      // Clear previous data but keep cache
      setCountryData({});
      setPagination({});
      setCurrentSearches({});
    } catch (err) {
      setError('Error loading structure: ' + (err.response?.data?.error || err.message));
    } finally {
      setLoading(false);
    }
  };

  const generateStartFromOptions = (totalRecords) => {
    const options = [<option key={0} value={0}>Start (0)</option>];
    const step = 500000;
    const maxOptions = 10;
    
    const maxReasonableStart = Math.min(totalRecords - step, totalRecords * 0.9);
    
    for (let i = step; i <= maxReasonableStart; i += step) {
      if (options.length >= maxOptions) break;
      options.push(
        <option key={i} value={i}>
          {i.toLocaleString()}
        </option>
      );
    }
    
    if (totalRecords > step * maxOptions) {
      const lastOption = Math.floor(maxReasonableStart / step) * step;
      if (!options.some(opt => opt.props.value === lastOption)) {
        options.push(
          <option key={lastOption} value={lastOption}>
            {lastOption.toLocaleString()} (maximum)
          </option>
        );
      }
    }
    
    return options;
  };

  const showDownloadConfirmation = (downloadInfo) => {
    return new Promise((resolve) => {
      let localStartFrom = 0;

      const CustomToast = ({ closeToast }) => {
        const [startFrom, setStartFrom] = useState(0);
        const [inputError, setInputError] = useState('');

        const handleStartFromChange = (e) => {
          const value = Number(e.target.value);
          setStartFrom(value);
          localStartFrom = value;

          if (value < 0) {
            setInputError('Value cannot be negative');
          } else if (value >= downloadInfo.totalRecords) {
            setInputError(`Value cannot be greater than or equal to total records (${downloadInfo.totalRecords.toLocaleString()})`);
          } else {
            setInputError('');
          }
        };

        const isInputValid = startFrom >= 0 && startFrom < downloadInfo.totalRecords;

        return (
          <div className="download-confirmation-toast">
            <h3>⚠️ Massive Download</h3>
            <p>{downloadInfo.warning}</p>
            <div className="download-info">
              <p><strong>Total estimated records:</strong> {downloadInfo.estimatedResults.toLocaleString()}</p>
              <p><strong>Download limit:</strong> {downloadInfo.maxDownloadLimit.toLocaleString()}</p>
              <p><strong>Total records in the country:</strong> {downloadInfo.totalRecords.toLocaleString()}</p>
            </div>
            
            {downloadInfo.estimatedResults > 500000 && (
              <div className="download-start-selector">
                <label htmlFor="startFrom">
                  <strong>Start download from record:</strong>
                </label>
                <input
                  id="startFrom"
                  type="number"
                  value={startFrom}
                  onChange={handleStartFromChange}
                  min="0"
                  max={downloadInfo.totalRecords - 1}
                  className={`start-from-input ${inputError ? 'input-error' : ''}`}
                  placeholder="0"
                />
                {inputError && <div className="input-error-message">{inputError}</div>}
                <small>
                  Enter the record number from which you want to start the download (0 - {(downloadInfo.totalRecords - 1).toLocaleString()})
                  {startFrom > 0 && (
                    <span className="download-preview">
                      <br />Records from <strong>{startFrom.toLocaleString()}</strong> to <strong>{(startFrom + downloadInfo.maxDownloadLimit - 1).toLocaleString()}</strong> will be downloaded
                    </span>
                  )}
                </small>
              </div>
            )}

            <div className="download-actions">
              <button 
                onClick={() => {
                  resolve({ shouldContinue: true, startFrom: localStartFrom });
                  closeToast();
                }}
                className="confirm-download-btn"
                disabled={!isInputValid}
              >
                ✅ Continue Download
              </button>
              <button 
                onClick={() => {
                  resolve({ shouldContinue: false, startFrom: 0 });
                  closeToast();
                }}
                className="cancel-download-btn"
              >
                ❌ Cancel
              </button>
            </div>
          </div>
        );
      };

      toast(<CustomToast />, {
        position: "top-center",
        autoClose: false,
        closeOnClick: false,
        draggable: false,
        closeButton: false,
        className: 'download-confirmation-toast-container'
      });
    });
  };

  // Optimized function to download data with better error handling
  const downloadCountryData = async (continent, country, folder = null) => {
    const key = folder ? `${continent}/${country}/${folder}` : `${continent}/${country}`;
    const currentSearch = currentSearches[key] || '';
    
    // Declare toastId outside try to access in catch
    let toastId = null;

    try {
      setDownloadLoading(prev => ({ ...prev, [key]: true }));
      
      // FIRST: Get information about download size
      let infoUrl = `http://localhost:3001/api/download-info/${continent}/${country}`;
      const params = new URLSearchParams();
      
      if (currentSearch) {
        params.append('q', currentSearch);
        params.append('field', searchField);
      }
      
      // Add filters to download
      if (filters.withEmail) params.append('withEmail', 'true');
      if (filters.withPhone) params.append('withPhone', 'true');
      
      // Add folder parameter if exists
      if (folder) {
        params.append('folder', folder);
      }
      
      if (params.toString()) {
        infoUrl += `?${params.toString()}`;
      }

      const infoResponse = await axios.get(infoUrl);
      const downloadInfo = infoResponse.data;

      // Validate info response
      if (!downloadInfo || !downloadInfo.success) {
        throw new Error(downloadInfo?.error || 'Error getting download information');
      }

      // SHOW WARNING WITH CUSTOM TOAST IF THERE ARE MANY RECORDS
      let startFrom = 0;
      if (downloadInfo.warning) {
        const result = await showDownloadConfirmation(downloadInfo);
        
        if (!result.shouldContinue) {
          setDownloadLoading(prev => ({ ...prev, [key]: false }));
          toast.info('Download cancelled by user', {
            position: "top-right",
            autoClose: 3000,
          });
          return;
        }
        startFrom = result.startFrom;
      }

      const downloadMessage = getDownloadMessage(currentSearch, country, downloadInfo, startFrom, filters, folder);
      
      toastId = toast.loading(
        downloadMessage,
        {
          position: "top-right",
          autoClose: false,
          closeOnClick: false,
          draggable: false,
        }
      );

      // SECOND: Perform download with limit and offset
      let url = `http://localhost:3001/api/download/${continent}/${country}?maxRecords=${downloadInfo.maxDownloadLimit}&startFrom=${startFrom}`;
      
      // Add search parameters and filters
      const downloadParams = new URLSearchParams();
      if (currentSearch) {
        downloadParams.append('q', currentSearch);
        downloadParams.append('field', searchField);
      }
      if (filters.withEmail) downloadParams.append('withEmail', 'true');
      if (filters.withPhone) downloadParams.append('withPhone', 'true');
      
      // Add folder parameter if exists
      if (folder) {
        downloadParams.append('folder', folder);
      }
      
      if (downloadParams.toString()) {
        url += `&${downloadParams.toString()}`;
      }

      const response = await axios.get(url, {
        timeout: 300000, // 5 minutes timeout
        onDownloadProgress: (progressEvent) => {
          const percentage = Math.round((progressEvent.loaded * 100) / progressEvent.total);
          if (toastId) {
            toast.update(toastId, {
              render: `📥 Downloading...`
            });
          }
        }
      });

      // VALIDATE RESPONSE STRUCTURE
      if (!response.data) {
        throw new Error('Empty server response');
      }

      if (!response.data.success) {
        throw new Error(response.data.error || 'Download error');
      }

      // Ensure data is an array
      const allData = Array.isArray(response.data.data) ? response.data.data : [];
      
      if (allData.length === 0) {
        if (toastId) {
          toast.update(toastId, {
            render: '⚠️ No records found to download',
            type: "warning",
            isLoading: false,
            autoClose: 5000,
            closeOnClick: true,
            draggable: true
          });
        }
        return;
      }

      // THIRD: Prepare data for Excel in chunks
      if (toastId) {
        toast.update(toastId, {
          render: `⚡ Processing ${allData.length.toLocaleString()} records for Excel...`,
        });
      }

      // Split into chunks to avoid browser blocking
      const excelChunks = [];
      const CHUNK_SIZE = 50000;
      
      for (let i = 0; i < allData.length; i += CHUNK_SIZE) {
        const chunk = allData.slice(i, i + CHUNK_SIZE);
        
        // Validate each record before processing
        const validChunk = chunk.filter(record => 
          record && typeof record === 'object'
        );
        
        const excelChunk = validChunk.map(item => ({
          Name: item.name || 'Not available',
          Email: item.email ? (Array.isArray(item.email) ? item.email.join(', ') : String(item.email)) : 'Not available',
          Phone: item.phone ? (Array.isArray(item.phone) ? item.phone.join(', ') : String(item.phone)) : 'Not available',
          LinkedIn: item.linkedin || 'Not available',
          Address: item.address || 'Not available',
        }));
        
        excelChunks.push(excelChunk);
        
        // Update progress
        const progress = Math.min(100, Math.round((i / allData.length) * 100));
        if (toastId) {
          toast.update(toastId, {
            render: `⚡ Processing data... ${progress}%`
          });
        }
        
        // Small pause to not block the browser
        if (i % CHUNK_SIZE === 0) {
          await new Promise(resolve => setTimeout(resolve, 100));
        }
      }

      // FOURTH: Create Excel workbook
      if (toastId) {
        toast.update(toastId, {
          render: `📊 Creating Excel file...`,
        });
      }

      const workbook = XLSX.utils.book_new();
      
      // If there is a lot of data, split into multiple sheets
      const MAX_SHEET_ROWS = 500000; // 500K per sheet
      let sheetIndex = 1;
      let currentSheetData = [];

      for (const chunk of excelChunks) {
        for (const record of chunk) {
          currentSheetData.push(record);
          
          // Create new sheet if limit is reached
          if (currentSheetData.length >= MAX_SHEET_ROWS) {
            const worksheet = XLSX.utils.json_to_sheet(currentSheetData);
            XLSX.utils.book_append_sheet(workbook, worksheet, `Data_${sheetIndex}`);
            
            currentSheetData = [];
            sheetIndex++;
          }
        }
      }

      // Add last sheet if it has data
      if (currentSheetData.length > 0) {
        const worksheet = XLSX.utils.json_to_sheet(currentSheetData);
        XLSX.utils.book_append_sheet(workbook, worksheet, `Data_${sheetIndex}`);
      }

      // Adjust column widths
      if (workbook.SheetNames.length > 0) {
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];
        const colWidths = [
          { wch: 25 }, { wch: 30 }, { wch: 20 }, { wch: 40 },
          { wch: 35 }, { wch: 15 }, { wch: 20 }, { wch: 25 }, { wch: 25 }
        ];
        worksheet['!cols'] = colWidths;
      }

      // FIFTH: Generate and download file
      if (toastId) {
        toast.update(toastId, {
          render: `💾 Generating download file...`,
        });
      }

      const excelBuffer = XLSX.write(workbook, { 
        bookType: 'xlsx', 
        type: 'array',
        compression: true
      });
      
      const blob = new Blob([excelBuffer], { 
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' 
      });

      // Create filename with filter and folder information
      const timestamp = new Date().toISOString().split('T')[0];
      const startFromSuffix = startFrom > 0 ? `_from_${startFrom.toLocaleString()}` : '';
      const filterSuffix = getFilterSuffix(filters);
      const folderSuffix = folder ? `_${formatFolderName(folder)}` : '';
      
      const fileName = currentSearch 
        ? `Data_${country}${folderSuffix}_Filtered_${currentSearch.substring(0, 20)}${filterSuffix}_${timestamp}${startFromSuffix}.xlsx`
        : `Data_${country}${folderSuffix}_Complete${filterSuffix}_${timestamp}${startFromSuffix}.xlsx`;

      // Download
      saveAs(blob, fileName);

      // Final message with information
      let successMessage = `✅ Download completed: ${allData.length.toLocaleString()} records`;
      if (folder) {
        successMessage += `\n📁 Folder: ${formatFolderName(folder)}`;
      }
      if (startFrom > 0) {
        successMessage += `\n📊 Download started from record: ${startFrom.toLocaleString()}`;
        successMessage += `\n📋 Downloaded range: ${startFrom.toLocaleString()} - ${(startFrom + allData.length - 1).toLocaleString()}`;
      }
      if (response.data.warning) {
        successMessage += `\n⚠️ ${response.data.warning}`;
      }
      if (workbook.SheetNames.length > 1) {
        successMessage += `\n📑 Split into ${workbook.SheetNames.length} Excel sheets`;
      }
      if (filterSuffix) {
        successMessage += `\n🎯 Filters applied: ${getFilterDescription(filters)}`;
      }

      if (toastId) {
        toast.update(toastId, {
          render: successMessage,
          type: "success",
          isLoading: false,
          autoClose: 8000,
          closeOnClick: true,
          draggable: true
        });
      }

    } catch (err) {
      console.error('Download error:', err);
      
      // CLOSE LOADING TOAST IN CASE OF ERROR
      if (toastId) {
        toast.dismiss(toastId);
      }

      let errorMessage = `❌ Download error: `;
      if (err.code === 'ECONNABORTED') {
        errorMessage += 'Timeout. The download is too large.';
      } else if (err.response?.status === 413) {
        errorMessage += 'Too much data. Try with more specific filters.';
      } else if (err.response?.data?.error) {
        errorMessage += err.response.data.error;
      } else if (err.message) {
        errorMessage += err.message;
      } else {
        errorMessage += 'Unknown error';
      }

      toast.error(errorMessage, {
        position: "top-right",
        autoClose: 8000,
        closeOnClick: true,
        draggable: true
      });
    } finally {
      // Ensure loading state is always cleared
      setDownloadLoading(prev => ({ ...prev, [key]: false }));
    }
  };

  // Helper function to get download message
  const getDownloadMessage = (currentSearch, country, downloadInfo, startFrom, filters, folder) => {
    let baseMessage = currentSearch 
      ? `📥 Preparing download of ${downloadInfo.estimatedResults.toLocaleString()} filtered results for ${country}`
      : `📥 Preparing complete download of ${downloadInfo.totalRecords.toLocaleString()} records for ${country}`;
    
    if (folder) {
      baseMessage += ` (${formatFolderName(folder)})`;
    }
    
    if (startFrom > 0) {
      baseMessage += ` from record ${startFrom.toLocaleString()}`;
    }
    
    const filterDesc = getFilterDescription(filters);
    if (filterDesc) {
      baseMessage += ` (${filterDesc})`;
    }
    
    return baseMessage + '...';
  };

  // Helper function to get file suffix based on filters
  const getFilterSuffix = (filters) => {
    const parts = [];
    if (filters.withEmail) parts.push('with-email');
    if (filters.withPhone) parts.push('with-phone');
    
    return parts.length > 0 ? `_${parts.join('-')}` : '';
  };

  // Helper function to get filter description
  const getFilterDescription = (filters) => {
    const parts = [];
    if (filters.withEmail) parts.push('with email');
    if (filters.withPhone) parts.push('with phone');
    
    return parts.join(' + ');
  };

  // Search with debounce - MODIFIED: Allows search without term if there are filters
  const handleSearch = useCallback((continent, country, folder = null) => {
    const key = folder ? `${continent}/${country}/${folder}` : `${continent}/${country}`;
    
    // Allow search if there is a term OR if at least one filter is active
    const hasSearchTerm = searchTerm.trim().length > 0;
    const hasActiveFilters = Object.values(filters).some(Boolean);
    
    if (!hasSearchTerm && !hasActiveFilters) {
      toast.warning('⚠️ Please enter a search term or activate at least one filter');
      return;
    }

    // Cancel previous search
    if (searchDebounceTimeout.current) {
      clearTimeout(searchDebounceTimeout.current);
    }

    // 500ms debounce
    searchDebounceTimeout.current = setTimeout(async () => {
      await performSearch(continent, country, hasSearchTerm ? searchTerm : '', folder);
    }, 500);
  }, [searchTerm, filters]);

  // Optimized search function - IMPROVED
  const performSearch = async (continent, country, query, folder = null) => {
    const key = folder ? `${continent}/${country}/${folder}` : `${continent}/${country}`;
    
    try {
      setSearchLoading(prev => ({ ...prev, [key]: true }));

      // Check cache first
      const cacheKey = `${key}_${query}_${searchField}_${filters.withEmail}_${filters.withPhone}_${filters.withCountryPhone}_1`;
      if (dataCache.has(cacheKey)) {
        const cachedData = dataCache.get(cacheKey);
        setCountryData(prev => ({ ...prev, [key]: cachedData.data }));
        setPagination(prev => ({ ...prev, [key]: cachedData.pagination }));
        setCurrentSearches(prev => ({ ...prev, [key]: query }));
        return;
      }

      const params = new URLSearchParams({
        field: searchField,
        page: 1,
        limit: 50
      });

      // Add search term only if it exists
      if (query.trim()) {
        params.append('q', query);
      }

      // Add filters to search
      if (filters.withEmail) params.append('withEmail', 'true');
      if (filters.withPhone) params.append('withPhone', 'true');

      // Add folder parameter if exists
      if (folder) {
        params.append('folder', folder);
      }

      const response = await axios.get(
        `http://localhost:3001/api/search/${continent}/${country}?${params.toString()}`
      );

      // Update state
      setCountryData(prev => ({ ...prev, [key]: response.data.data }));
      setPagination(prev => ({ ...prev, [key]: response.data.pagination }));
      setCurrentSearches(prev => ({ ...prev, [key]: query }));

      // Update cache
      setDataCache(prev => {
        const newCache = new Map(prev);
        // Limit cache to 50 entries
        if (newCache.size >= 50) {
          const firstKey = newCache.keys().next().value;
          newCache.delete(firstKey);
        }
        newCache.set(cacheKey, {
          data: response.data.data,
          pagination: response.data.pagination,
          timestamp: Date.now()
        });
        return newCache;
      });

      const filterDesc = getFilterDescription(filters);
      const searchText = query ? ` for "${query}"` : ' with filters';
      const filterText = filterDesc ? ` (${filterDesc})` : '';
      const folderText = folder ? ` in ${formatFolderName(folder)}` : '';
      
      toast.success(`✅ ${response.data.pagination.total.toLocaleString()} results found${searchText}${folderText}${filterText}`);

    } catch (err) {
      console.error('Search error:', err);
      toast.error(`❌ Search error: ${err.response?.data?.error || err.message}`);
    } finally {
      setSearchLoading(prev => ({ ...prev, [key]: false }));
    }
  };

  const loadCountryData = async (continent, country, page = 1, searchQuery = '', folder = null) => {
    const key = folder ? `${continent}/${country}/${folder}` : `${continent}/${country}`;
    const cacheKey = `${key}_${searchQuery}_${searchField}_${filters.withEmail}_${filters.withPhone}_${filters.withCountryPhone}_${page}`;

    // Check cache
    if (dataCache.has(cacheKey)) {
      const cachedData = dataCache.get(cacheKey);
      setCountryData(prev => ({ ...prev, [key]: cachedData.data }));
      setPagination(prev => ({ ...prev, [key]: cachedData.pagination }));
      if (searchQuery) {
        setCurrentSearches(prev => ({ ...prev, [key]: searchQuery }));
      }
      return;
    }

    try {
      setLoading(true);
      
      let url;
      const params = new URLSearchParams({
        page: page,
        limit: 50
      });

      // Add folder parameter if exists
      if (folder) {
        params.append('folder', folder);
      }

      // Determine which endpoint to use based on whether we have search or filters
      const hasSearchOrFilters = searchQuery || Object.values(filters).some(Boolean);
      
      if (hasSearchOrFilters) {
        // Use search endpoint when we have search terms or filters
        if (searchQuery) {
          params.append('q', searchQuery);
          params.append('field', searchField);
        }

        if (filters.withEmail) params.append('withEmail', 'true');
        if (filters.withPhone) params.append('withPhone', 'true');

        url = `http://localhost:3001/api/search/${continent}/${country}?${params.toString()}`;
      } else {
        // Use data endpoint for initial folder loading (no search, no filters)
        url = `http://localhost:3001/api/data/${continent}/${country}?${params.toString()}`;
      }

      const response = await axios.get(url);

      // Handle response and ensure proper pagination
      let paginationInfo;
      
      if (hasSearchOrFilters) {
        // Search endpoint returns pagination in the expected format
        paginationInfo = response.data.pagination;
      } else {
        // For data endpoint, we need to calculate pagination based on total records
        const data = response.data.data || [];
        const totalRecords = response.data.totalRecords || data.length;
        const limit = 50;
        const totalPages = Math.ceil(totalRecords / limit);
        console.log(response);
        
        paginationInfo = {
          page: page,
          limit: limit,
          total: totalRecords,
          totalPages: totalPages,
          hasNext: page < totalPages,
          hasPrev: page > 1
        };
      }
      
      setCountryData(prev => ({ ...prev, [key]: response.data.data }));
      setPagination(prev => ({ ...prev, [key]: paginationInfo }));

      if (searchQuery) {
        setCurrentSearches(prev => ({ ...prev, [key]: searchQuery }));
      }

      // Update cache
      setDataCache(prev => {
        const newCache = new Map(prev);
        if (newCache.size >= 50) {
          const firstKey = newCache.keys().next().value;
          newCache.delete(firstKey);
        }
        newCache.set(cacheKey, {
          data: response.data.data,
          pagination: paginationInfo,
          timestamp: Date.now()
        });
        return newCache;
      });

    } catch (err) {
      console.error('Error loading country data:', err);
      setError(`Error loading data: ${err.response?.data?.error || err.message}`);
    } finally {
      setLoading(false);
    }
  };

  // Clear cache periodically
  useEffect(() => {
    const interval = setInterval(() => {
      const now = Date.now();
      setDataCache(prev => {
        const newCache = new Map();
        for (let [key, value] of prev) {
          if (now - value.timestamp < 10 * 60 * 1000) { // 10 minutes
            newCache.set(key, value);
          }
        }
        return newCache;
      });
    }, 60000); // Every minute

    return () => clearInterval(interval);
  }, []);

  const toggleFolder = async (path, continent, country = null, folder = null) => {
    // Only load data if this is a folder that contains records (not a container folder)
    if (country && !expandedFolders[path]) {
      // Load with empty search and no filters to use data endpoint for initial loading
      await loadCountryData(continent, country, 1, '', folder);
    }

    setExpandedFolders(prev => ({
      ...prev,
      [path]: !prev[path]
    }));
  };

  const handlePageChange = async (continent, country, newPage, folder = null) => {
    const key = folder ? `${continent}/${country}/${folder}` : `${continent}/${country}`;
    const currentSearch = currentSearches[key] || '';
    await loadCountryData(continent, country, newPage, currentSearch, folder);
  };

  const clearSearch = async (continent, country, folder = null) => {
    setSearchTerm('');
    await loadCountryData(continent, country, 1, '', folder);
    
    toast.info('🧹 Search cleared', {
      position: "top-right",
      autoClose: 2000,
    });
  };

  const handleKeyPress = (e, continent, country, folder = null) => {
    if (e.key === 'Enter') {
      handleSearch(continent, country, folder);
    }
  };

  // Function to clear all filters
  const clearAllFilters = async (continent, country, folder = null) => {
    setFilters({
      withEmail: false,
      withPhone: false,
      withCountryPhone: false
    });
    
    // If there is an active search, reload without filters
    const key = folder ? `${continent}/${country}/${folder}` : `${continent}/${country}`;
    const currentSearch = currentSearches[key] || '';
    if (currentSearch) {
      await loadCountryData(continent, country, 1, currentSearch, folder);
    }
    
    toast.info('🧹 Filters cleared', {
      position: "top-right",
      autoClose: 2000,
    });
  };

  const renderTree = () => {
    if (!structure) return null;

    return Object.entries(structure).map(([continent, countries]) => {
      const continentPath = continent;
      const totalContinents = countries.reduce((sum, country) => sum + country.count, 0);
      
      return (
        <div key={continentPath} className="folder-container">
          <div 
            onClick={() => toggleFolder(continentPath, continent)}
            className="folder-header continent"
          >
            <span className="folder-icon">
              {expandedFolders[continentPath] ? '📂' : '📁'}
            </span>
            <span className="folder-name">{continent}</span>
            <span className="item-count">{totalContinents.toLocaleString()} records</span>
            <span className="folder-arrow">
              {expandedFolders[continentPath] ? '▼' : '▶'}
            </span>
          </div>
          
          {expandedFolders[continentPath] && (
            <div className="folder-content">
              {countries.map(country => {
                const countryPath = `${continentPath}/${country.name}`;
                const isSearching = searchLoading[countryPath];
                const isDownloading = downloadLoading[countryPath];
                
                return (
                  <div key={countryPath} className="folder-container">
                    <div 
                      onClick={() => toggleFolder(countryPath, continent, country.name)}
                      className="folder-header country"
                    >
                      <span className="folder-icon">
                        {expandedFolders[countryPath] ? '📂' : '📁'}
                      </span>
                      <span className="folder-name">{country.name}</span>
                      <span className="item-count">
                        {country.count.toLocaleString()} records
                        {country.files > 1 && ` (${country.files} files)`}
                        {country.hasMultipleFolders && ` (${country.folders} folders)`}
                        {isSearching && ' 🔍'}
                        {isDownloading && ' 📥'}
                      </span>
                      <span className="folder-arrow">
                        {expandedFolders[countryPath] ? '▼' : '▶'}
                      </span>
                    </div>
                    
                    {expandedFolders[countryPath] && (
                      <div className="folder-content">
                        {/* Show distribution information if it has multiple folders */}
                        {country.hasMultipleFolders && (
                          <div className="folder-distribution-info">
                            <span className="folder-badge">📁 Distributed in {country.folders} folders</span>
                            <span className="folder-details">
                              (Each folder contains up to 10M records)
                            </span>
                          </div>
                        )}
                        
                        {/* Render folders if they exist */}
                        {country.hasMultipleFolders ? (
                          // If it has multiple folders, show each folder (these contain records)
                          Array.from({ length: country.folders }, (_, i) => {
                            const folderNumber = i + 1;
                            const folderName = `folder_${folderNumber}`;
                            const formattedFolderName = formatFolderName(folderName);
                            const folderPath = `${countryPath}/${folderName}`;
                            const folderRecords = Math.min(10000000, country.count - (i * 10000000));
                            const isFolderSearching = searchLoading[folderPath];
                            const isFolderDownloading = downloadLoading[folderPath];
                            
                            return (
                              <div key={folderPath} className="folder-container">
                                <div 
                                  onClick={() => toggleFolder(folderPath, continent, country.name, folderName)}
                                  className="folder-header folder"
                                >
                                  <span className="folder-icon">
                                    {expandedFolders[folderPath] ? '📂' : '📁'}
                                  </span>
                                  <span className="folder-name">{formattedFolderName}</span>
                                  <span className="item-count">
                                    {folderRecords.toLocaleString()} records
                                    {isFolderSearching && ' 🔍'}
                                    {isFolderDownloading && ' 📥'}
                                  </span>
                                  <span className="folder-arrow">
                                    {expandedFolders[folderPath] ? '▼' : '▶'}
                                  </span>
                                </div>
                                
                                {expandedFolders[folderPath] && (
                                  <div className="folder-content">
                                    {/* This is a folder with records, so render the data with pagination */}
                                    {renderCountryData(continent, country.name, folderPath, folderName, folderRecords)}
                                  </div>
                                )}
                              </div>
                            );
                          })
                        ) : (
                          // If it doesn't have multiple folders, show data directly (this country folder contains records)
                          renderCountryData(continent, country.name, countryPath)
                        )}
                      </div>
                    )}
                  </div>
                );
              })}
            </div>
          )}
        </div>
      );
    });
  };

  const renderCountryData = (continent, country, dataPath, folder = null, folderRecords = null) => {
    const key = folder ? `${continent}/${country}/${folder}` : `${continent}/${country}`;
    const data = countryData[key];
    const pageInfo = pagination[key];
    const currentSearch = currentSearches[key] || '';
    const isSearching = searchLoading[key];
    const isDownloading = downloadLoading[key];
    
    // Calcular totalPages basado en si hay búsqueda/filtros o no
    const totalPages = currentSearch || Object.values(filters).some(Boolean) 
      ? (pageInfo?.totalPages || 1)
      : Math.ceil(folderRecords / 50);
    
    // Calcular hasNext/hasPrev correctamente
    const hasNext = currentSearch || Object.values(filters).some(Boolean)
      ? (pageInfo?.hasNext || false)
      : (pageInfo?.page || 1) < totalPages;
    
    const hasPrev = currentSearch || Object.values(filters).some(Boolean)
      ? (pageInfo?.hasPrev || false)
      : (pageInfo?.page || 1) > 1;

    if (!data) {
      return (
        <div className="no-data">
          {loading ? '🔄 Loading...' : 'Click to load data'}
        </div>
      );
    }

    if (data.length === 0) {
      return (
        <div className="no-data">
          {currentSearch ? `No results found for "${currentSearch}"` : 'No data available'}
          {Object.values(filters).some(Boolean) && ' with applied filters'}
          {folder && ` in folder ${formatFolderName(folder)}`}
        </div>
      );
    }

    return (
      <div className="country-data">
        {/* Current folder information */}
        {folder && (
          <div className="current-folder-info">
            <span className="folder-badge">📁 Current folder: {formatFolderName(folder)}</span>
          </div>
        )}

        {/* Search controls */}
        <div className="search-controls">
          <div className="search-fields">
            <select 
              value={searchField} 
              onChange={(e) => setSearchField(e.target.value)}
              className="search-field"
              disabled={isSearching}
            >
              <option value="name">Name</option>
              <option value="email">Email</option>
              <option value="linkedin">LinkedIn</option>
              <option value="phone">Phone</option>
              <option value="address">Address</option>
            </select>
            
            <input
              type="text"
              value={searchTerm}
              onChange={(e) => setSearchTerm(e.target.value)}
              onKeyPress={(e) => handleKeyPress(e, continent, country, folder)}
              placeholder={`Search by ${searchField}...`}
              className="search-input"
              disabled={isSearching}
            />
          </div>
          
          <div className="search-buttons">
            <button 
              onClick={() => handleSearch(continent, country, folder)}
              disabled={loading || isSearching || (!searchTerm.trim() && !Object.values(filters).some(Boolean))}
              className="search-button"
            >
              {isSearching ? (
                <>
                  <span className="search-spinner">⏳</span>
                  Searching...
                </>
              ) : (
                <>
                  🔍 Search
                </>
              )}
            </button>
            
            {currentSearch && (
              <button 
                onClick={() => clearSearch(continent, country, folder)}
                disabled={isSearching}
                className="clear-button"
              >
                ✕ Clear
              </button>
            )}
          </div>
        </div>

        {/* Advanced filters with improved styles */}
        <div className="advanced-filters">
          <div className="filters-header">
            <h4>🎯 Advanced Filters</h4>
            <span className="filters-subtitle">(Applied when searching)</span>
          </div>
          <div className="filter-options">
            <label className="filter-checkbox">
              <input
                type="checkbox"
                checked={filters.withEmail}
                onChange={(e) => setFilters(prev => ({ ...prev, withEmail: e.target.checked }))}
              />
              <span className="checkmark"></span>
              <span className="filter-label">📧 With Email</span>
            </label>
            
            <label className="filter-checkbox">
              <input
                type="checkbox"
                checked={filters.withPhone}
                onChange={(e) => setFilters(prev => ({ ...prev, withPhone: e.target.checked }))}
              />
              <span className="checkmark"></span>
              <span className="filter-label">📞 With Phone</span>
            </label>

            {(filters.withEmail || filters.withPhone) && (
              <button 
                onClick={() => clearAllFilters(continent, country, folder)}
                className="clear-filters-button"
              >
                🧹 Clear Filters
              </button>
            )}
          </div>
        </div>

        {/* Search information and export button */}
        <div className="results-header">
          <div className="search-info">
            {currentSearch || Object.values(filters).some(Boolean) ? (
              <p>
                🔍 <strong>{(pageInfo?.total || data.length).toLocaleString()}</strong> results
                {currentSearch && ` for "${currentSearch}"`}
                {folder && ` in ${formatFolderName(folder)}`}
                {Object.values(filters).some(Boolean) && (
                  <span className="filters-applied"> 🎯 ({getFilterDescription(filters)})</span>
                )}
                {isSearching && <span className="searching-indicator"> 🔍 Searching...</span>}
              </p>
            ) : (
              <p>
                📊 Showing <strong>{data.length}</strong> of <strong>{folderRecords?.toLocaleString() || (pageInfo?.total || data.length).toLocaleString()}</strong> records 
                in <strong>{country}</strong>
                {folder && ` (${formatFolderName(folder)})`}
              </p>
            )}
          </div>

          {/* EXPORT BUTTON */}
          <button 
            onClick={() => downloadCountryData(continent, country, folder)}
            disabled={isDownloading || isSearching}
            className="export-excel-button"
            title={currentSearch ? "Export filtered results to Excel" : "Export all data to Excel"}
          >
            {isDownloading ? (
              <>
                <span className="download-spinner">⏳</span>
                Exporting...
              </>
            ) : (
              <>
                <span className="excel-icon">📊</span>
                Export to Excel
              </>
            )}
          </button>
        </div>

        {/* Pagination controls - ONLY for folders with records */}
        {pageInfo && (
          <>
            <div className="pagination-controls">
              <button 
                disabled={!hasPrev || isSearching}
                onClick={() => handlePageChange(continent, country, pageInfo.page - 1, folder)}
                className="pagination-btn"
              >
                ◀ Previous
              </button>
              
              <span className="pagination-info">
                Page <strong>{pageInfo.page}</strong> of <strong>{totalPages}</strong>
              </span>
              
              <button 
                disabled={!hasNext || isSearching}
                onClick={() => handlePageChange(continent, country, pageInfo.page + 1, folder)}
                className="pagination-btn"
              >
                Next ▶
              </button>
            </div>

            {/* Users list */}
            <div className="users-list">
              {data.map((item, index) => (
                <div key={index} className="user-card">
                  <div className="user-header">
                    <h4>{item.name || 'Name not available'}</h4>
                    {item.country && <span className="user-country">{item.country}</span>}
                  </div>
                  
                  <div className="user-details">
                    {item.email && item.email.length > 0 && (
                      <p>
                        <span className="detail-label">📧 Email:</span>
                        <span className="detail-value">{item.email.join(', ')}</span>
                      </p>
                    )}
                    
                    {item.phone && item.phone.length > 0 && (
                      <p>
                        <span className="detail-label">📞 Phone:</span>
                        <span className="detail-value">{item.phone.join(', ')}</span>
                      </p>
                    )}
                    
                    {item.linkedin && (
                      <p>
                        <span className="detail-label">💼 LinkedIn:</span>
                        <span className="detail-value">
                          <a href={item.linkedin} target="_blank" rel="noopener noreferrer">
                            {item.linkedin}
                          </a>
                        </span>
                      </p>
                    )}
                    
                    {item.address && (
                      <p>
                        <span className="detail-label">🏠 Address:</span>
                        <span className="detail-value">{item.address}</span>
                      </p>
                    )}
                    
                    {!item.email && !item.phone && !item.linkedin && !item.address && (
                      <p className="no-details">No contact information available</p>
                    )}
                  </div>
                </div>
              ))}
            </div>

            {/* Bottom pagination */}
            <div className="pagination-controls bottom">
              <button 
                disabled={!hasPrev || isSearching}
                onClick={() => handlePageChange(continent, country, pageInfo.page - 1, folder)}
                className="pagination-btn"
              >
                ◀ Previous
              </button>
              
              <span className="pagination-info">
                Page <strong>{pageInfo.page}</strong> of <strong>{totalPages}</strong>
                {!currentSearch && !Object.values(filters).some(Boolean) && folderRecords && (
                  <span className="pagination-total">
                    {' '}(Total: {folderRecords.toLocaleString()} records)
                  </span>
                )}
              </span>
              
              <button 
                disabled={!hasNext || isSearching}
                onClick={() => handlePageChange(continent, country, pageInfo.page + 1, folder)}
                className="pagination-btn"
              >
                Next ▶
              </button>
            </div>
          </>
        )}

        {/* If no pagination needed, just show the users list */}
        {(!pageInfo || totalPages <= 1) && (
          <div className="users-list">
            {data.map((item, index) => (
              <div key={index} className="user-card">
                <div className="user-header">
                  <h4>{item.name || 'Name not available'}</h4>
                  {item.country && <span className="user-country">{item.country}</span>}
                </div>
                
                <div className="user-details">
                  {item.email && item.email.length > 0 && (
                    <p>
                      <span className="detail-label">📧 Email:</span>
                      <span className="detail-value">{item.email.join(', ')}</span>
                    </p>
                  )}
                  
                  {item.phone && item.phone.length > 0 && (
                    <p>
                      <span className="detail-label">📞 Phone:</span>
                      <span className="detail-value">{item.phone.join(', ')}</span>
                    </p>
                  )}
                  
                  {item.linkedin && (
                    <p>
                      <span className="detail-label">💼 LinkedIn:</span>
                      <span className="detail-value">
                        <a href={item.linkedin} target="_blank" rel="noopener noreferrer">
                          {item.linkedin}
                        </a>
                      </span>
                    </p>
                  )}
                  
                  {item.address && (
                    <p>
                      <span className="detail-label">🏠 Address:</span>
                      <span className="detail-value">{item.address}</span>
                    </p>
                  )}
                  
                  {!item.email && !item.phone && !item.linkedin && !item.address && (
                    <p className="no-details">No contact information available</p>
                  )}
                </div>
              </div>
            ))}
          </div>
        )}
      </div>
    );
  };

  useEffect(() => {
    loadStructure();
  }, []);

  return (
    <div className="app">
      <header className="app-header">
        <div className="header-content">
          <h1>🗂️ Data Manager - PeopleDataLabs</h1>
          <p>Structure organized by continents and countries {isTestData && '(Test Mode)'}</p>
        </div>
      </header>

      <main className="app-main">
        <div className="controls-panel">
          <div className="controls-left">
            <button onClick={loadStructure} disabled={loading} className="control-btn real">
              {loading ? '🔄 Loading...' : '🚀 Real Data'}
            </button>
          </div>
          
          <div className="controls-right">
            <span className="info-badge">
              {isTestData ? '🧪 Test Mode' : '🚀 Real Data'}
              {stats && ` • ${stats.totalProcessed?.toLocaleString() || stats.totalRecords?.toLocaleString()} records`}
              {stats && stats.maxRecordsPerFolder && ` • ${(stats.maxRecordsPerFolder / 1000000).toFixed(0)}M records/folder`}
            </span>
          </div>
        </div>

        {error && (
          <div className="error-message">
            <span className="error-icon">❌</span>
            <span className="error-text">{error}</span>
            <button onClick={() => setError(null)} className="close-error">×</button>
          </div>
        )}

        {loading && !Object.values(searchLoading).some(Boolean) && (
          <div className="loading-state">
            <div className="loading-spinner">⏳</div>
            <span className="loading-text">
              {isTestData ? 'Loading test data...' : 'Processing real data...'}
            </span>
          </div>
        )}

        <div className="data-container">
          <div className="container-header">
            <h2>
              {isTestData ? '🧪 Test Data' : '🌍 Real Data'} 
              {stats && stats.maxRecordsPerFile && (
                <span className="file-limit"> • Limit: {stats.maxRecordsPerFile.toLocaleString()}/file</span>
              )}
              {stats && stats.maxRecordsPerFolder && (
                <span className="folder-limit"> • {stats.maxRecordsPerFolder.toLocaleString()}/folder</span>
              )}
            </h2>
          </div>
          
          <div className="tree-view">
            {renderTree()}
          </div>
        </div>
      </main>

      {/* Toastify notifications container */}
      <ToastContainer
        position="top-right"
        autoClose={5000}
        hideProgressBar={false}
        newestOnTop={false}
        closeOnClick
        rtl={false}
        pauseOnFocusLoss
        draggable
        pauseOnHover
        theme="light"
        style={{
          fontSize: '14px',
          zIndex: 9999,
        }}
      />
    </div>
  );
};

export default App;