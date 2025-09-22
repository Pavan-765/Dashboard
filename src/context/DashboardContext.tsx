/* eslint-disable @typescript-eslint/no-explicit-any */
import React, {
  createContext,
  useState,
  useEffect,
  useContext,
  useCallback,
  ReactNode,
} from "react";
import { addMonths } from "date-fns";
import { mapExcelColumns } from "../utils/dataProcessor";
import { toast } from "sonner";

export interface FilterState {
  uploadedFile: any;
  startDate: Date | null;
  endDate: Date | null;
  technology: string[];
  client: string[];
  ticketType: string[];
  assignedTo: string[];
  status: string[];
  ticketNumber: string[];
  site?: string[];
  configurationItem?: string[];
  createdBy?: string[];
  assignmentGroup?: string[];
  priority?: string[];
  closedBy?: string[];
}

export interface TicketData {
  id: string | number;
  date: Date | string;
  technology: string;
  client: string;
  ticketType: string;
  assignedTo: string;
  status: string;
  ticketNumber: string;
  responseTime?: number;
  satisfaction?: number;
  [key: string]: any;
}

interface DashboardContextType {
  rawData: any[] | null;
  allData: TicketData[]; // ✅ NEW
  processedData: TicketData[] | null;
  filteredData: TicketData[] | null;
  selectedTickets: TicketData[] | null;
  selectedCategory: string | null;
  selectedValue: string | null;
  filters: FilterState;
  uniqueValues: Record<string, string[]>;
  isLoading: boolean;
  isDarkMode: boolean;
  isPanelOpen: boolean;
  updateFilters: (
    newFilters: Partial<FilterState>,
    applyImmediately?: boolean
  ) => void;
  resetFilters: () => void;
  applyFilters: (filtersToApply?: FilterState) => void;
  loadExcelData: (data: any[]) => void;
  toggleDarkMode: () => void;
  selectTicketsByCategory: (
    category: string,
    values: string[] | string
  ) => void;
  clearSelectedTickets: () => void;
  togglePanel: () => void;
  setSelectedTickets: (tickets: TicketData[]) => void;
  setSelectedCategory: (category: string) => void;
  setSelectedValue: (value: string) => void;
  columnMapping: Record<string, string | null>;
  columnLabels: Record<string, string | null>;
}

// eslint-disable-next-line react-refresh/only-export-components
export const DashboardContext = createContext<DashboardContextType>(
  {} as DashboardContextType
);

export const DashboardProvider = ({ children }: { children: ReactNode }) => {
  const defaultStartDate = addMonths(new Date(), -2);
  const defaultEndDate = new Date();

  const [rawData, setRawData] = useState<any[] | null>(null);
  const [allData, setAllData] = useState<TicketData[]>([]); // ✅ NEW
  const [processedData, setProcessedData] = useState<TicketData[] | null>(null);
  const [filteredData, setFilteredData] = useState<TicketData[] | null>(null);
  const [selectedTickets, setSelectedTickets] = useState<TicketData[] | null>(
    null
  );
  const [selectedCategory, setSelectedCategory] = useState<string | null>(null);
  const [selectedValue, setSelectedValue] = useState<string | null>(null);
  const [isLoading, setIsLoading] = useState<boolean>(false);
  const [isDarkMode, setIsDarkMode] = useState<boolean>(false);
  const [isPanelOpen, setIsPanelOpen] = useState<boolean>(false);
  const [columnMapping, setColumnMapping] = useState<
    Record<string, string | null>
  >({});
  const [columnLabels, setColumnLabels] = useState<
    Record<string, string | null>
  >({});

  const [filters, setFilters] = useState<FilterState>({
    uploadedFile: null,
    startDate: null, // <-- set to null
    endDate: null,   // <-- set to null
    technology: ["All"],
    client: ["All"],
    ticketType: ["All"],
    assignedTo: ["All"],
    status: ["All"],
    ticketNumber: ["All"],
    site: ["All"],
    configurationItem: ["All"],
    createdBy: ["All"],
    assignmentGroup: ["All"],
    priority: ["All"],
    closedBy: ["All"],
  });

  const [uniqueValues, setUniqueValues] = useState<Record<string, string[]>>({
    technology: ["All"],
    client: ["All"],
    ticketType: ["All"],
    assignedTo: ["All"],
    status: ["All"],
    ticketNumber: ["All"],
    site: ["All"],
    configurationItem: ["All"],
    createdBy: ["All"],
    assignmentGroup: ["All"],
    priority: ["All"],
    closedBy: ["All"],
  });

  const normalize = (val: string): string =>
    val?.toString().toLowerCase().trim();

  // Adding ITSOLI members list
  const ITSOLI_MEMBERS = [
    "Asmait Tekeste",
    "Pete Ovalle",
    "Durgakumar Kollepara",
    "Brett Redding",
    "Rusli Hidayat",
    "Jesus Bueno",
    "Ajay Chagan",
    "Bryan Cortez",
    "Denise Transo",
    "Madhuri Nagadi",
    "Heather Duong",
    "Elisa Cambronero",
    "Faan Chan",
    "Nicholas Udell",
    "Akhil Kadakia",
    "John Hedstrom",
    "Rohith Kurra",
    "Roopa Dondapati",
    "Sharath Avunoori",
    "Kenneth Clifford",
    "Mark Cooper",
    "Nisheetha Paimagham",
    "Thomas Sweeney",
    "Suganya Sundararajan",
    "Dhanvin Shah",
    "Jeffrey Guo",
    "Midhun Krothapalli",
    "SatyaBhargav Vietla",
    "Sravya Akella",
    "Yashwanth Mouli Pathipati",
    "Andre Ordona",
    "Kavita Kadian",
    "Pooja Pandya",
    "Ryan Tran",
    "Shrikanth Kanameni",
    "Sree Pendyam",
    "Sree Praneeth Kothamasu",
    "Tatjana Ukrainczyk",
    "Vishnu Vempalli",
    "Thilakraj Neelgandan",
    "Cynthia Atwater",
    "Eduardo Valdez",
    "Manasa Tanniru",
    "Naganarender Yenamadala",
    "Narmada Tulasi",
    "Rajesh Mannam",
    "Sai Kiran Reddy",
    "Sampath Sagar",
    "Srinivas Swaraj Gunturu",
    "Umaimah Syed",
    "Vishal Roshan",
    "Prasanna Karnati",
    "Waleed Hindawi",
    "Sravan Dhulipala",
    "Madhulatha Mareedu",
    "Andrew Tran",
    "Balakrishna Tummala",
    "Drew Hund",
    "Hari Vivekanandham",
    "Megha Sukumaran",
    "Raga Manvitha Vanguru",
    "Sirisha Makeneni",
    "Venkata Subbaraju Dommaraju",
    "Vinod Veerapuram",
  ];

  const extractUniqueValues = (data: TicketData[]) => {
    const unique: Record<string, string[]> = {
      technology: ["All"],
      client: ["All"],
      ticketType: ["All"],
      assignedTo: ["All"],
      status: ["All"],
      ticketNumber: ["All"],
      site: ["All"],
      configurationItem: ["All"],
      createdBy: ["All"],
      assignmentGroup: ["All"],
      priority: ["All"],
      closedBy: ["All"],
    };

    data.forEach((ticket) => {
      Object.keys(unique).forEach((key) => {
        let value = ticket[key]?.toString().trim() || '';
        
        // Special handling for ticket type
        if (key === 'ticketType' && value && value !== 'Unknown') {
          // Remove any 'unknown' values and ensure proper formatting
          value = value.charAt(0).toUpperCase() + value.slice(1).toLowerCase();
        }

        if (value && !unique[key].includes(value) && value !== 'Unknown') {
          unique[key].push(value);
        }
      });
    });

    // Sort values alphabetically (except "All" which stays first)
    Object.keys(unique).forEach(key => {
      const allValue = unique[key].shift(); // Remove "All"
      unique[key] = [
        allValue as string,
        ...unique[key].sort((a, b) => a.localeCompare(b))
      ];
    });

    // Debug log
    console.log('Extracted unique values:', {
      ticketTypes: unique.ticketType,
      rawData: data.map(t => t.ticketType)
    });

    return unique;
  };

  // Update the processRawData function
  const processRawData = (data: any[], mapping: Record<string, string>): TicketData[] => {
    return data.map((row, index) => {
      // Get the ticket type, trying multiple possible field names
      const ticketType = (() => {
        // Check each possible field in order
        const typeField =
          mapping.ticketType ||
          (Object.prototype.hasOwnProperty.call(row, 'Type') ? 'Type' : undefined) ||
          (Object.prototype.hasOwnProperty.call(row, 'Ticket Type') ? 'Ticket Type' : undefined);

        const rawType = typeField ? row[typeField] : undefined;
        if (!rawType) return 'Unknown';
        
        // Normalize the ticket type
        const normalizedType = rawType.toString().trim();
        return normalizedType || 'Unknown';
      })();

      // Debug log
      console.log('Processing ticket:', {
        rawType: row[mapping.ticketType || 'Type'],
        processedType: ticketType,
        availableFields: Object.keys(row)
      });

      const ticket: TicketData = {
        id: row[mapping.ticketNumber || "ID"] || `ticket-${index}`,
        ticketNumber: (row[mapping.ticketNumber || "Ticket Number"] || "Unknown").toString().trim(),
        date: row[mapping.startDate || "Assigned Date"] || "Unknown",
        technology: (row[mapping.technology || "Technology/Platform"] || "Unknown").toString().trim(),
        client: (row[mapping.customer || "Client"] || "Unknown").toString().trim(),
        ticketType: ticketType, // Use the processed ticket type
        assignedTo: (row[mapping.assignedTo || "Assigned to"] || row[mapping.assignedTo || "AssignedTo"] || "Unassigned").toString().trim(),
        status: status,
        site: (row[mapping.site || "Site"] || "").toString().trim(),
        configurationItem: (row[mapping.configurationItem || "Configuration Item"] || "Unknown").toString().trim(),
        createdBy: (row[mapping.createdBy || "Created By"] || "").toString().trim(),
        assignmentGroup: (row[mapping.assignmentGroup || "Assignment Group"] || "").toString().trim(),
        priority: (row[mapping.priority || "Priority"] || "").toString().trim(),
        closedBy: (row[mapping.closedBy || "Closed By"] || "").toString().trim(),
        resolvedTime: Number(row[mapping.resolvedTime]) || 0,
        ...row,
      };

      return ticket;
    });
  };

  const applyFilters = useCallback(
    (filtersToApply?: FilterState) => {
      if (!processedData) return;

      const current = filtersToApply || filters;

      const filtered = processedData.filter((ticket) => {
        const ticketDate = new Date(ticket.date);

        if (!current.startDate || !current.endDate) {
          return false;
        }

        return (
          ticketDate >= current.startDate &&
          ticketDate <= current.endDate &&
          (current.technology.includes("All") ||
            current.technology
              .map(normalize)
              .includes(normalize(ticket.technology))) &&
          (current.client.includes("All") ||
            current.client.map(normalize).includes(normalize(ticket.client))) &&
          (current.ticketType.includes("All") ||
            current.ticketType
              .map(normalize)
              .includes(normalize(ticket.ticketType))) &&
          (current.assignedTo.includes("All") ||
            current.assignedTo
              .map(normalize)
              .includes(normalize(ticket.assignedTo))) &&
          (current.status.includes("All") ||
            current.status.map(normalize).includes(normalize(ticket.status))) &&
          (current.ticketNumber.includes("All") ||
            current.ticketNumber.includes(ticket.ticketNumber))
        );
      });

      setFilteredData(filtered);
      setSelectedTickets(null);
      setSelectedCategory(null);
      setSelectedValue(null);

      const updatedUnique = extractUniqueValues(filtered);
      setUniqueValues(updatedUnique);

      // Check if no data is available after filtering
      if (filtered.length === 0 && processedData.length > 0) {
        const activeFilters: string[] = [];

        // Check which filters are active (not 'All')
        if (!current.technology.includes("All")) {
          activeFilters.push(`Technology: ${current.technology.join(", ")}`);
        }
        if (!current.client.includes("All")) {
          activeFilters.push(`Client: ${current.client.join(", ")}`);
        }
        if (!current.ticketType.includes("All")) {
          activeFilters.push(`Ticket Type: ${current.ticketType.join(", ")}`);
        }
        if (!current.assignedTo.includes("All")) {
          activeFilters.push(`Assigned To: ${current.assignedTo.join(", ")}`);
        }
        if (!current.status.includes("All")) {
          activeFilters.push(`Status: ${current.status.join(", ")}`);
        }
        if (!current.ticketNumber.includes("All")) {
          activeFilters.push(
            `Ticket Number: ${current.ticketNumber.join(", ")}`
          );
        }

        const dateRange = `${current.startDate ? new Date(current.startDate).toLocaleDateString() : "N/A"} - ${current.endDate ? new Date(current.endDate).toLocaleDateString() : "N/A"}`;

        let message = `No data found for the selected date range: ${dateRange}`;
        if (activeFilters.length > 0) {
          message += ` and filters: ${activeFilters.join(", ")}`;
        }
        message += ". Please adjust your filters or date range.";

        toast.error("No Data Available", {
          description: message,
          duration: 5000,
        });
      }
    },
     
    [filters, processedData]
  );

  const updateFilters = (
    newFilters: Partial<FilterState>,
    applyImmediately = false
  ) => {
    setFilters((prev) => {
      const updated = { ...prev, ...newFilters };
      if (applyImmediately) applyFilters(updated);
      return updated;
    });
  };

  const resetFilters = () => {
    const reset: FilterState = {
      uploadedFile: null,
      startDate: null, // <-- set to null
      endDate: null,   // <-- set to null
      technology: ["All"],
      client: ["All"],
      ticketType: ["All"],
      assignedTo: ["All"],
      status: ["All"],
      ticketNumber: ["All"],
      site: ["All"],
      configurationItem: ["All"],
      createdBy: ["All"],
      assignmentGroup: ["All"],
      priority: ["All"],
      closedBy: ["All"],
    };
    setFilters(reset);
    setFilteredData(processedData);
    setUniqueValues(extractUniqueValues(processedData || []));
  };

  // the loadExcelData function
  const loadExcelData = (data: any[]) => {
    console.log("loadExcelData called with data length:", data.length);
    
    setIsLoading(true);
    
    try {
      // Get headers from first row
      const headers = data.length > 0 ? Object.keys(data[0]) : [];
      const { mapping, labels } = mapExcelColumns(headers);
      
      setColumnMapping(mapping);
      setColumnLabels(labels);
      
      // Convert mapping values from null to empty string for type compatibility
      const cleanedMapping: Record<string, string> = Object.fromEntries(
        Object.entries(mapping).map(([key, value]) => [key, value ?? ""])
      );
      const processed = processRawData(data, cleanedMapping);

      // Get all valid dates from the data
      const dates = processed
        .map(ticket => new Date(ticket.date))
        .filter(date => !isNaN(date.getTime()))
        .sort((a, b) => a.getTime() - b.getTime());

      if (dates.length > 0) {
        // Set start date to earliest date and end date to latest date
        const startDate = dates[0];
        const endDate = dates[dates.length - 1];

        // First set the data
        setRawData(data);
        setAllData(processed);
        setProcessedData(processed);
        
        // Also set the filtered data immediately
        setFilteredData(processed);
        
        // Update unique values for filters
        const uniqueVals = extractUniqueValues(processed);
        setUniqueValues(uniqueVals);

        // Then update filters with dates
        setFilters(prev => ({
          ...prev,
          startDate,
          endDate,
          // Keep all other filters as "All"
          technology: ["All"],
          client: ["All"],
          ticketType: ["All"],
          assignedTo: ["All"],
          status: ["All"],
          ticketNumber: ["All"],
          site: ["All"],
          configurationItem: ["All"],
          createdBy: ["All"],
          assignmentGroup: ["All"],
          priority: ["All"],
          closedBy: ["All"]
        }));

        console.log("Data loaded and displayed automatically:", {
          totalRecords: processed.length,
          dateRange: {
            start: startDate.toLocaleDateString(),
            end: endDate.toLocaleDateString()
          }
        });
      }
    } catch (error) {
      console.error("Error loading data:", error);
      toast.error("Error loading data", {
        description: "There was an error processing your file. Please try again.",
      });
    } finally {
      setIsLoading(false);
    }
  };

  const toggleDarkMode = () => {
    const newMode = !isDarkMode;
    setIsDarkMode(newMode);
    document.documentElement.classList.toggle("dark", newMode);
    localStorage.setItem("darkMode", JSON.stringify(newMode));
  };

const normalizeDateIfDateCategory = (category: string, value: string | Date) => {
  if (category !== "date" || !value) return normalize(value?.toString?.() ?? "");

  let dateObj: Date;
  if (value instanceof Date) {
    dateObj = value;
  } else {
    dateObj = new Date(value.replace(/-/g, "/"));
  }
  if (isNaN(dateObj.getTime())) return "";

  return dateObj.toLocaleDateString("en-US", {
    month: "2-digit",
    day: "2-digit",
    year: "numeric",
  });
};


 const selectTicketsByCategory = (
  category: string,
  values: string[] | string
) => {
  if (!filteredData) return;

  const normalizedValues = Array.isArray(values)
    ? values.map(v => v.toString().toLowerCase().trim())
    : [values.toString().toLowerCase().trim()];

  console.log("Selecting tickets by category:", category, normalizedValues);

  const tickets = filteredData.filter((item) => {
    let itemValue: string;

    // Handle different categories
    switch(category.toLowerCase()) {
      case 'state':
      case 'status':
        itemValue = (item.State || item.status || '').toString().toLowerCase().trim();
        break;
      case 'technology':
        itemValue = (item.technology || item['Technology/Platform'] || '').toString().toLowerCase().trim();
        break;
      case 'tickettype':
      case 'type':
        itemValue = (item.Type || item.ticketType || '').toString().toLowerCase().trim();
        break;
      case 'client':
      case 'customer':
        itemValue = (item.client || item.Client || item.customer || '').toString().toLowerCase().trim();
        break;
      case 'assignedto':
        itemValue = (item.assignedTo || item['Assigned To'] || '').toString().toLowerCase().trim();
        break;
      case 'configurationitem':
        itemValue = (item.configurationItem || item['Configuration Item'] || '').toString().toLowerCase().trim();
        break;
      case 'createdby':
        itemValue = (item.createdBy || item['Created By'] || '').toString().toLowerCase().trim();
        break;
      case 'assignmentgroup':
        itemValue = (item.assignmentGroup || item['Assignment Group'] || '').toString().toLowerCase().trim();
        break;
      case 'priority':
        itemValue = (item.priority || item.Priority || '').toString().toLowerCase().trim();
        break;
      case 'date':
        // Handle date comparison
        const ticketDate = new Date(item.date).toLocaleDateString("en-US", {
          month: "2-digit",
          day: "2-digit",
          year: "numeric"
        });
        itemValue = ticketDate.toLowerCase().trim();
        break;
      default:
        itemValue = (item[category] || '').toString().toLowerCase().trim();
    }

    console.log("Comparing values:", {
      category,
      itemValue,
      normalizedValues,
      matches: normalizedValues.includes(itemValue)
    });

    return normalizedValues.includes(itemValue);
  });

  console.log("Found tickets:", tickets.length);

  setSelectedTickets(tickets);
  setSelectedCategory(category);
  setSelectedValue(Array.isArray(values) ? values.join(", ") : values);
  setIsPanelOpen(true);
};


  const clearSelectedTickets = () => {
    setSelectedTickets(null);
    setSelectedCategory(null);
    setSelectedValue(null);
    setIsPanelOpen(false);
  };

  const togglePanel = () => setIsPanelOpen((prev) => !prev);

  useEffect(() => {
    const storedMode = localStorage.getItem("darkMode");
    const prefersDark = window.matchMedia(
      "(prefers-color-scheme: dark)"
    ).matches;
    const isDark = storedMode !== null ? JSON.parse(storedMode) : prefersDark;
    setIsDarkMode(isDark);
    document.documentElement.classList.toggle("dark", isDark);
  }, []);

  return (
    <DashboardContext.Provider
      value={{
        rawData,
        allData, // ✅ exposed
        processedData,
        filteredData,
        selectedTickets,
        selectedCategory,
        selectedValue,
        filters,
        uniqueValues,
        isLoading,
        isDarkMode,
        isPanelOpen,
        updateFilters,
        resetFilters,
        applyFilters,
        loadExcelData,
        toggleDarkMode,
        selectTicketsByCategory,
        clearSelectedTickets,
        togglePanel,
        setSelectedTickets,
        setSelectedCategory,
        setSelectedValue,
        columnMapping,
        columnLabels,
      }}
    >
      {children}
    </DashboardContext.Provider>
  );
};

// eslint-disable-next-line react-refresh/only-export-components
export const useDashboard = () => {
  const context = useContext(DashboardContext);
  if (!context)
    throw new Error("useDashboard must be used within a DashboardProvider");
  return context;
};
