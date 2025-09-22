import { read, utils } from 'xlsx';

/**
 * Parses an Excel file and returns the data as an array of objects
 * @param file - The Excel file to parse
 * @returns Promise that resolves to an array of objects representing the Excel data
 */
export const parseExcelFile = async (file: File): Promise<Record<string, unknown>[]> => {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();

    reader.onload = (e) => {
      try {
        const data = e.target?.result;
        const workbook = read(data, { type: 'binary' });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];

        // Use default header detection (first row as headers)
        const jsonData = utils.sheet_to_json(worksheet, {
          raw: false,
          defval: null
        });

        resolve(jsonData as Record<string, unknown>[]);
      } catch (error) {
        reject(error);
      }
    };

    reader.onerror = (error) => {
      reject(error);
    };

    reader.readAsBinaryString(file);
  });
};
/**
  data processing for the open and lcosed tickets 
 */


/**
 * Calculates metrics from ticket data
 * @param data - Array of ticket data
 * @returns Object containing calculated metrics
 */
export const calculateMetrics = (data: Record<string, unknown>[]) => {
  if (!data || data.length === 0) {
    return {
      totalTickets: 0,
      openTickets: 0,
      resolvedTickets: 0,
    };
  }

  const totalTickets = data.length;

  // Define status arrays (case-insensitive)
  const openStatuses = ['open', 'in progress', 'hold', 'in review', 'new', 'pending'];
  const closedStatuses = ['closed', 'resolved', 'completed', 'cancelled'];

  // Count resolved tickets based on their state
  const resolvedTickets = data.filter(ticket => {
    // Get the status from State field first, then fallback to status field
    const ticketState = (ticket.State || ticket.status || '')
      .toString()
      .toLowerCase()
      .trim();

    // Debug log
    console.log('Checking ticket state:', {
      state: ticketState,
      isClosed: closedStatuses.includes(ticketState),
      originalState: ticket.State || ticket.status
    });

    return closedStatuses.includes(ticketState);
  }).length;

  // Count open tickets (those not in resolved status)
  const openTickets = data.filter(ticket => {
    const ticketState = (ticket.State || ticket.status || '')
      .toString()
      .toLowerCase()
      .trim();
    
    return openStatuses.includes(ticketState);
  }).length;

  // Debug logging
  console.log('Metrics calculation:', {
    total: totalTickets,
    open: openTickets,
    resolved: resolvedTickets,
    statusBreakdown: data.map(t => ({
      state: t.State || t.status,
      type: t.ticketType || t.Type
    }))
  });

  return {
    totalTickets,
    openTickets,
    resolvedTickets
  };
};



/**
 * Prepare data for time series chart
 * @param data - Array of ticket data
 * @returns Prepared data for time series chart
 */
export const prepareTimeSeriesData = (data: Record<string, unknown>[]) => {
  if (!data || data.length === 0) return [];

  // Create a map to store daily counts
  const dailyCounts = new Map<string, {
    date: string;
    count: number;
  }>();

  // Process each ticket
  data.forEach(ticket => {
    // Try different date fields in order of preference
    const dateValue = (ticket as Record<string, unknown>).Date ||
                     (ticket as Record<string, unknown>).date ||
                     (ticket as Record<string, unknown>)['Created Date'] ||
                     (ticket as Record<string, unknown>)['Assigned Date'] ||
                     (ticket as Record<string, unknown>).startDate;

    if (dateValue) {
      try {
        // Convert to Date object only if dateValue is string, number, or Date
        if (
          typeof dateValue === 'string' ||
          typeof dateValue === 'number' ||
          dateValue instanceof Date
        ) {
          const date = new Date(dateValue as string | number | Date);
          
          if (!isNaN(date.getTime())) {
            // Format date as YYYY-MM-DD
            const dateStr = date.toISOString().split('T')[0];
            
            if (!dailyCounts.has(dateStr)) {
              dailyCounts.set(dateStr, {
                date: dateStr,
                count: 0
              });
            }
            
            const entry = dailyCounts.get(dateStr)!;
            entry.count += 1;
          }
        }
      } catch (error) {
        console.error('Error processing date:', dateValue, error);
      }
    }
  });

  // Convert to array and sort by date
  const timeSeriesData = Array.from(dailyCounts.values())
    .sort((a, b) => new Date(a.date).getTime() - new Date(b.date).getTime());

  // Debug logging
  console.log('Time Series Data:', {
    totalPoints: timeSeriesData.length,
    firstPoint: timeSeriesData[0],
    lastPoint: timeSeriesData[timeSeriesData.length - 1],
    data: timeSeriesData
  });

  return timeSeriesData;
};

/**
 * Prepare data for categorical charts (bar, pie, etc)
 * @param data - Array of ticket data
 * @param category - The category to group by
 * @returns Prepared data for categorical chart
 */
export const prepareCategoryData = (
  data: Record<string, unknown>[],
  category: string,
  columnLabels?: Record<string, string | null>,
  columnMapping?: Record<string, string | null | undefined>
) => {
  if (!data || data.length === 0) return [];

  const ticketsByCategory: Record<string, number> = {};

  // Try to resolve the actual field name in the data
  let field = category;
  let actualColumnName: string | null = null;

  if (columnLabels && columnMapping) {
    const dashboardField = Object.keys(columnLabels).find(key => columnLabels[key] === category);
    if (dashboardField && columnMapping[dashboardField]) {
      field = dashboardField;
      actualColumnName = columnMapping[dashboardField];
    } else if (columnMapping[category]) {
      field = category;
      actualColumnName = columnMapping[category];
    }
  }

  data.forEach(ticket => {
    let categoryValue: unknown = undefined;

    // Try all possible keys dynamically
    const possibleKeys = [
      actualColumnName,
      field,
      field.toLowerCase(),
      field.replace(/([A-Z])/g, ' $1').trim(),
      field.replace(/ ([a-z])/g, (match) => match[1].toUpperCase())
    ].filter(Boolean);

    for (const key of possibleKeys) {
      if (key && ticket[key] !== undefined) {
        categoryValue = ticket[key];
        break;
      }
    }

    // Fallback: try to find a key that includes the field name
    if (categoryValue === undefined) {
      const foundKey = Object.keys(ticket).find(k => k.toLowerCase().includes(field.toLowerCase()));
      if (foundKey) categoryValue = ticket[foundKey];
    }

    const value = (categoryValue !== undefined && categoryValue !== null && categoryValue !== '')
      ? String(categoryValue)
      : 'Unknown';

    ticketsByCategory[value] = (ticketsByCategory[value] || 0) + 1;
  });

  return Object.entries(ticketsByCategory).map(([name, value]) => ({ name, value }));
};

/**
 * Prepare resolve time data for incidents
 * @param data - Array of ticket data
 * @param mapping - Column mapping
 * @returns Object containing average, minimum, and maximum resolve times in hours, or null if no incident data
 */
export const prepareResolveTimeData = (
  data: Record<string, unknown>[],
  mapping: Record<string, string | null>
) => {
  // Get field names from mapping
  const typeField = mapping.ticketType || 'Type';

  // First check if this is an incident file
  const isIncidentFile = data.some(ticket => {
    const ticketType = String(ticket[typeField] || '').toLowerCase();
    return ticketType.includes('incident');
  });

  // Return null for non-incident files to prevent chart display
  if (!isIncidentFile) {
    return null;
  }

  // Only process incident tickets
  const incidents = data.filter(ticket => {
    const ticketType = String(ticket[typeField] || '').toLowerCase();
    return ticketType.includes('incident');
  });

  // Return null if no incidents found
  if (incidents.length === 0) {
    return null;
  }

  const resolveField = mapping.resolvedTime || 'Resolve Time';
  const validIncidents = incidents.filter(ticket => {
    const resolveTime = ticket[resolveField];
    return resolveTime !== undefined && 
           resolveTime !== null && 
           !isNaN(Number(resolveTime));
  });

  // Return null if no valid resolve times found
  if (validIncidents.length === 0) {
    return null;
  }

  // Calculate stats
  const resolveTimes = validIncidents.map(ticket => 
    Number(ticket[resolveField]) / 60
  );

  const avg = resolveTimes.reduce((sum, val) => sum + val, 0) / resolveTimes.length;
  const min = Math.min(...resolveTimes);
  const max = Math.max(...resolveTimes);

  // Only return stats if we have valid numbers
  if (isNaN(avg) || isNaN(min) || isNaN(max)) {
    return null;
  }

  return { avg, min, max };
};


/**
 * Normalizes and maps column headers to target fields using a lookup dictionary and fuzzy match logic.
 * Returns both the mapping for data access and the display label for UI.
 * @param headers - Array of column headers from the Excel file
 * @returns { mapping: Record<string, string|null>, labels: Record<string, string|null> }
 */
export function mapExcelColumns(headers: string[]): { mapping: Record<string, string | null>, labels: Record<string, string | null> } {
  console.log('Mapping columns for headers:', headers);
  
  // Lookup dictionary: dashboard field -> possible header names (lowercased, trimmed)
  const lookup: Record<string, string[]> = {
    startDate: [
      'start date', 
      'created', 
      'planned start date',
      'created date',
      'Created Date',
      'Creation Date',
      'creation date',
      'Date',
      'date',
      'Open Date',
      'opened',
      'Opened Date'
    ],
    endDate: ['end date', 'closed', 'planned end date'],
    assignedTo: ['assigned to', 'assignedto', 'assigned_to'],
    customer: ['customer', 'client', 'site'],
    assignmentGroup: ['assignment group', 'group'],
    state: ['state', 'status'],
    priority: ['priority'],
    createdBy: ['created by', 'creator'],
    closedBy: ['closed by', 'closer'],
    technology: ['technology', 'technology/platform'],
    configurationItem: ['configuration item', 'configuration', 'ci', 'config item'],
    resolvedTime: [
      'resolve time',
      'Resolve time', 
      'Resolve Time',
      'resolved time',
      'Resolution Time',
      'resolution time',
      'Resolved Time',
      'RESOLVED TIME',
      'Resolution Duration',
      'Resolve Duration',
      'resolve duration',
      'Duration'
    ],
    ticketType: [
      'ticket type',
      'Ticket Type',
      'Type',
      'ticket_type',
      'Request Type',
      'Record Type',
      'Task Type'  // Added this
    ],
  };

  // Normalize a string for comparison
  const normalize = (str: string) => str.toLowerCase().replace(/\s+/g, ' ').trim();

  // Build a normalized header map: normalized -> original
  const normalizedHeaderMap: Record<string, string> = {};
  headers.forEach(h => {
    normalizedHeaderMap[normalize(h)] = h;
  });
  
  console.log('Normalized header map:', normalizedHeaderMap);

  // Result: dashboard field -> actual column name (or null if not found)
  const mapping: Record<string, string | null> = {};
  const labels: Record<string, string | null> = {};
  Object.entries(lookup).forEach(([field, possibleNames]) => {
    // Try to find a matching header
    let found: string | null = null;
    let label: string | null = null;
    for (const name of possibleNames) {
      if (normalizedHeaderMap[name]) {
        found = normalizedHeaderMap[name];
        label = normalizedHeaderMap[name];
        break;
      }
      // Fuzzy: allow partial match (e.g., 'created' matches 'created date')
      const match = Object.keys(normalizedHeaderMap).find(h => h.includes(name));
      if (match) {
        found = normalizedHeaderMap[match];
        label = normalizedHeaderMap[match];
        break;
      }
    }
    // Special logic for customer/client/site: prefer 'Client' if present
    if (field === 'customer') {
      if (headers.includes('Client')) {
        found = 'Client';
        label = 'Client';
      } else if (headers.includes('Customer')) {
        found = 'Customer';
        label = 'Customer';
      } else if (headers.includes('Site')) {
        found = 'Site';
        label = 'Site';
      }
    }
    // For technology, use the actual column name found
    if (field === 'technology' && found) {
      label = found;
    }
    // For assignmentGroup, use the actual column name found
    if (field === 'assignmentGroup' && found) {
      label = found;
    }
    // For assignedTo, use the actual column name found
    if (field === 'assignedTo' && found) {
      label = found;
    }
    // For createdBy, use the actual column name found
    if (field === 'createdBy' && found) {
      label = found;
    }
    // For priority, use the actual column name found
    if (field === 'priority' && found) {
      label = found;
    }
    mapping[field] = found;
    labels[field] = label;
  });
  
  console.log('Final column mapping:', mapping);
  console.log('Final column labels:', labels);
  
  return { mapping, labels };
}