"use client";

import React, { useEffect, useState, useRef } from "react";
import toast from "react-hot-toast";
import io from "socket.io-client";

// Declare external libraries
declare global {
    interface Window {
        XLSX: any;
        jspdf: any;
    }
}

// --- INLINE ASSETS & ICONS ---
const IconReport = ({ className = "h-5 w-5" }) => (
    <svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" className={className}>
        <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"></path>
        <polyline points="14 2 14 8 20 8"></polyline>
        <line x1="16" y1="13" x2="8" y2="13"></line>
        <line x1="16" y1="17" x2="8" y2="17"></line>
        <polyline points="10 9 9 9 8 9"></polyline>
    </svg>
);
const IconDownload = ({ className = "h-5 w-5" }) => (
    <svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" className={className}><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"></path><polyline points="7 10 12 15 17 10"></polyline><line x1="12" y1="15" x2="12" y2="3"></line></svg>
);

// --- UTILITY COMPONENTS ---
const Loading = () => (
    <div className="flex flex-col items-center justify-center gap-4 h-96">
        <svg className="animate-spin h-10 w-10 text-blue-500" xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24"><circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4"></circle><path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8V0C5.373 0 0 5.373 0 12h4zm2 5.291A7.962 7.962 0 014 12H0c0 3.042 1.135 5.824 3 7.938l3-2.647z"></path></svg>
        <p className="text-gray-600">Loading Data...</p>
    </div>
);

// --- INTERFACE ---
interface Order {
    _id: string;
    tableId: string | number;
    customerName: string;
    phoneNumber: string;
    userEmail?: string;
    source?: string;
    items: Array<{ name: string; price: number; quantity: number; }>;
    total: number;
    status: "pending" | "confirmed" | "completed" | "cancelled";
    orderTime: string;
}

// --- HELPER FUNCTIONS ---
const formatDate = (dateString: string) => new Date(dateString).toLocaleString('en-US', {
    year: 'numeric', month: 'long', day: 'numeric', hour: '2-digit', minute: '2-digit'
});

// --- REPORTS PAGE COMPONENT ---
const ReportsPage = ({ orders }: { orders: Order[] }) => {
    const [format, setFormat] = useState('excel');
    const [status, setStatus] = useState('all');
    const [startDate, setStartDate] = useState('');
    const [endDate, setEndDate] = useState('');
    const [librariesLoaded, setLibrariesLoaded] = useState(false);

    // Check if required libraries are loaded
    useEffect(() => {
        const checkLibraries = () => {
            const xlsxLoaded = typeof window.XLSX !== 'undefined';
            const jspdfLoaded = typeof window.jspdf !== 'undefined';
            
            // Check for alternative global names
            const xlsxAlternative = window.XLSX || (window as any).xlsx || (window as any).SheetJS;
            const jspdfAlternative = window.jspdf || (window as any).jsPDF;
            
            // Check if AutoTable plugin is available
            let autoTableAvailable = false;
            if (jspdfAlternative && jspdfAlternative.jsPDF) {
                try {
                    const testDoc = new jspdfAlternative.jsPDF();
                    autoTableAvailable = typeof testDoc.autoTable === 'function';
                } catch (e) {
                    console.log('Could not test AutoTable:', e);
                }
            }
            
            // Check script loading status
            const scripts = Array.from(document.scripts);
            const xlsxScript = scripts.find(s => s.src.includes('xlsx'));
            const jspdfScript = scripts.find(s => s.src.includes('jspdf'));
            const autoTableScript = scripts.find(s => s.src.includes('autotable'));
            
            console.log('=== LIBRARY STATUS CHECK ===');
            console.log('XLSX available:', xlsxLoaded);
            console.log('jsPDF available:', jspdfLoaded);
            console.log('AutoTable plugin available:', autoTableAvailable);
            console.log('XLSX object:', window.XLSX);
            console.log('jsPDF object:', window.jspdf);
            console.log('Alternative XLSX:', xlsxAlternative);
            console.log('Alternative jsPDF:', jspdfAlternative);
            console.log('Scripts found:', {
                xlsx: xlsxScript?.src,
                jspdf: jspdfScript?.src,
                autoTable: autoTableScript?.src
            });
            console.log('All window properties:', Object.keys(window).filter(key => key.toLowerCase().includes('xlsx') || key.toLowerCase().includes('jspdf')));
            console.log('==========================');
            
            if (xlsxLoaded && jspdfLoaded) {
                console.log('All libraries loaded successfully!');
                setLibrariesLoaded(true);
            } else if (xlsxAlternative && jspdfAlternative) {
                console.log('Libraries found under alternative names!');
                // Update the global references
                window.XLSX = xlsxAlternative;
                window.jspdf = jspdfAlternative;
                setLibrariesLoaded(true);
            } else {
                console.log('Libraries not ready, will retry...');
                
                // Try to dynamically load libraries if they're not available
                if (!xlsxLoaded && !xlsxAlternative) {
                    console.log('Attempting to load XLSX dynamically...');
                    const script = document.createElement('script');
                    script.src = 'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js';
                    script.onload = () => {
                        console.log('XLSX loaded dynamically!');
                        checkLibraries();
                    };
                    script.onerror = () => console.error('Failed to load XLSX dynamically');
                    document.head.appendChild(script);
                }
                
                if (!jspdfLoaded && !jspdfAlternative) {
                    console.log('Attempting to load jsPDF dynamically...');
                    const script = document.createElement('script');
                    script.src = 'https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js';
                    script.onload = () => {
                        console.log('jsPDF loaded dynamically!');
                        // After jsPDF loads, try to load AutoTable plugin
                        setTimeout(() => {
                            const autoTableScript = document.createElement('script');
                            autoTableScript.src = 'https://cdnjs.cloudflare.com/ajax/libs/jspdf-autotable/3.5.23/jspdf.plugin.autotable.min.js';
                            autoTableScript.onload = () => {
                                console.log('AutoTable plugin loaded dynamically!');
                                checkLibraries();
                            };
                            autoTableScript.onerror = () => console.error('Failed to load AutoTable plugin dynamically');
                            document.head.appendChild(autoTableScript);
                        }, 500);
                    };
                    script.onerror = () => console.error('Failed to load jsPDF dynamically');
                    document.head.appendChild(script);
                }
            }
        };
        
        // Check immediately
        checkLibraries();
        
        // Check after delays
        const timer1 = setTimeout(checkLibraries, 1000);
        const timer2 = setTimeout(checkLibraries, 2000);
        const timer3 = setTimeout(checkLibraries, 5000);
        
        // Additional check for script loading verification
        const scriptCheckTimer = setTimeout(() => {
            console.log('=== SCRIPT LOADING VERIFICATION ===');
            const allScripts = Array.from(document.scripts);
            console.log('Total scripts loaded:', allScripts.length);
            allScripts.forEach((script, index) => {
                if (script.src) {
                    console.log(`Script ${index}:`, script.src);
                }
            });
            console.log('===============================');
        }, 3000);
        
        // Cleanup timers
        return () => {
            clearTimeout(timer1);
            clearTimeout(timer2);
            clearTimeout(timer3);
            clearTimeout(scriptCheckTimer);
        };
    }, []);

    const handleDownload = () => {
        // Filter orders based on status and date range
        const filteredData = orders.filter((order: Order) => {
            const orderDate = new Date(order.orderTime);
            const start = startDate ? new Date(startDate) : null;
            const end = endDate ? new Date(endDate) : null;

            if (start) start.setHours(0, 0, 0, 0);
            if (end) end.setHours(23, 59, 59, 999);

            const statusMatch = status === 'all' || order.status === status;
            const startDateMatch = !start || orderDate >= start;
            const endDateMatch = !end || orderDate <= end;

            return statusMatch && startDateMatch && endDateMatch;
        });

        if (filteredData.length === 0) {
            toast.error("No data available for the selected filters.");
            return;
        }

        if (format === 'pdf') {
            downloadPdf(filteredData);
        } else {
            downloadExcel(filteredData);
        }
    };

    const downloadExcel = (data: Order[]) => {
        // Check if the XLSX (SheetJS) library is loaded
        if (!librariesLoaded || typeof window.XLSX === 'undefined') {
            toast.error("XLSX library not loaded. Please wait for libraries to load or refresh the page.");
            console.error("XLSX library not available:", window.XLSX);
            return;
        }

        const worksheetData = data.map((order: Order) => ({
            'Order ID': "#" + String(order._id).slice(-6),
            'Customer Name': order.customerName || 'N/A',
            'Phone Number': order.phoneNumber || 'N/A',
            'Email': order.userEmail || 'N/A',
            'Order Time': formatDate(order.orderTime),
            'Table': order.tableId,
            'Source': order.source,
            'Status': order.status,
            'Items': order.items.map((i: { name: string; price: number; quantity: number }) => `${i.quantity}x ${i.name} (₹${i.price})`).join('; '),
            'Total Amount (₹)': order.total
        }));

        const worksheet = window.XLSX.utils.json_to_sheet(worksheetData);
        const workbook = window.XLSX.utils.book_new();
        window.XLSX.utils.book_append_sheet(workbook, worksheet, "Orders");
        window.XLSX.writeFile(workbook, "order_report.xlsx");
        toast.success("Excel report downloaded!");
    };

    
   const downloadPdf = (data: Order[]) => {
        // Check if the jsPDF library is loaded
        if (!librariesLoaded || typeof window.jspdf === 'undefined' || typeof window.jspdf.jsPDF === 'undefined') {
            toast.error("jsPDF library not loaded. Please wait for libraries to load or refresh the page.");
            return;
        }

        try {
            const { jsPDF } = window.jspdf;
            const doc = new jsPDF();

            // Add title
            doc.setFontSize(18);
            doc.text("Tastoria Cafe - Order Report", 14, 20);
            
            // Add subtitle
            doc.setFontSize(12);
            doc.text(`Generated on: ${new Date().toLocaleDateString()}`, 14, 30);
            doc.text(`Total Orders: ${data.length}`, 14, 40);

            // Check if autoTable is available
            if (typeof doc.autoTable === 'function') {
                doc.autoTable({
                    head: [['Order ID', 'Customer', 'Date', 'Status', 'Items', 'Total (₹)']],
                    body: data.map((order: Order) => [
                        "#" + String(order._id).slice(-6),
                        order.customerName || 'N/A',
                        formatDate(order.orderTime),
                        order.status,
                        order.items.map((i: { name: string; quantity: number }) => `${i.quantity}x ${i.name}`).join(', '),
                        order.total.toFixed(2)
                    ]),
                    startY: 50,
                    headStyles: {
                        fillColor: [59, 130, 246], // Blue color
                        textColor: 255,
                        fontSize: 10
                    },
                    styles: {
                        fontSize: 8,
                        cellPadding: 2
                    },
                    columnStyles: {
                        0: { cellWidth: 20 }, // Order ID
                        1: { cellWidth: 30 }, // Customer
                        2: { cellWidth: 35 }, // Date
                        3: { cellWidth: 20 }, // Status
                        4: { cellWidth: 50 }, // Items
                        5: { cellWidth: 20 }  // Total
                    }
                });
            } else {
                // Fallback: create simple table without autoTable
                console.warn('AutoTable plugin not available, using fallback PDF generation');
                
                let yPosition = 50;
                doc.setFontSize(10);
                
                // Headers
                const headers = ['Order ID', 'Customer', 'Date', 'Status', 'Total (₹)'];
                const columnWidths = [20, 30, 35, 20, 20];
                let xPosition = 14;
                
                headers.forEach((header, index) => {
                    doc.text(header, xPosition, yPosition);
                    xPosition += columnWidths[index];
                });
                
                yPosition += 10;
                
                // Data rows
                data.forEach((order, index) => {
                    if (yPosition > 250) { // Check if we need a new page
                        doc.addPage();
                        yPosition = 20;
                    }
                    
                    xPosition = 14;
                    const rowData = [
                        "#" + String(order._id).slice(-6),
                        order.customerName || 'N/A',
                        formatDate(order.orderTime),
                        order.status,
                        order.total.toFixed(2)
                    ];
                    
                    rowData.forEach((cell, cellIndex) => {
                        doc.text(cell, xPosition, yPosition);
                        xPosition += columnWidths[cellIndex];
                    });
                    
                    yPosition += 8;
                });
            }

            doc.save('tastoria_order_report.pdf');
            toast.success("PDF report downloaded successfully!");
            
        } catch (error) {
            console.error('PDF generation error:', error);
            toast.error("Failed to generate PDF. Please try again.");
        }
    };
    

    return (
        <div>
            <header className="text-center mb-8">
                <div className="inline-flex items-center justify-center w-16 h-16 bg-gradient-to-r from-blue-500 to-indigo-600 rounded-full mb-4 shadow-lg">
                    <IconReport className="h-8 w-8 text-white" />
                </div>
                <h1 className="text-2xl sm:text-3xl font-bold text-gray-800 mb-2">Generate Reports</h1>
                <p className="max-w-2xl mx-auto text-gray-600">Download order data in Excel or PDF format based on your filters.</p>
            </header>

            <div className="max-w-4xl mx-auto bg-white p-6 sm:p-8 rounded-xl shadow-lg">
                <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-6">
                    {/* Format Selector */}
                    <div>
                        <label className="block text-sm font-medium text-gray-700 mb-1">Format</label>
                        <select value={format} onChange={e => setFormat(e.target.value)} className="w-full p-2 border rounded-md bg-gray-50 focus:outline-none focus:ring-2 focus:ring-blue-500">
                            <option value="excel">Excel (XLSX)</option>
                            {/* <option value="pdf">PDF</option> */}
                        </select>
                    </div>

                    {/* Status Selector */}
                    <div>
                        <label className="block text-sm font-medium text-gray-700 mb-1">Status</label>
                        <select value={status} onChange={e => setStatus(e.target.value)} className="w-full p-2 border rounded-md bg-gray-50 focus:outline-none focus:ring-2 focus:ring-blue-500">
                            <option value="all">All Orders</option>
                            <option value="pending">Pending</option>
                            <option value="confirmed">Confirmed</option>
                            <option value="completed">Completed</option>
                            <option value="cancelled">Cancelled</option>
                        </select>
                    </div>

                    {/* Start Date */}
                    <div>
                        <label className="block text-sm font-medium text-gray-700 mb-1">Start Date</label>
                        <input type="date" value={startDate} onChange={e => setStartDate(e.target.value)} className="w-full p-2 border rounded-md bg-gray-50 focus:outline-none focus:ring-2 focus:ring-blue-500" />
                    </div>

                    {/* End Date */}
                    <div>
                        <label className="block text-sm font-medium text-gray-700 mb-1">End Date</label>
                        <input type="date" value={endDate} onChange={e => setEndDate(e.target.value)} className="w-full p-2 border rounded-md bg-gray-50 focus:outline-none focus:ring-2 focus:ring-blue-500" />
                    </div>
                </div>

                <div className="mt-8 text-center">
                    {!librariesLoaded && (
                        <div className="mb-4 p-3 bg-yellow-100 border border-yellow-300 rounded-lg">
                            <p className="text-yellow-800 text-sm">
                                ⚠️ Loading required libraries... Please wait a moment before downloading.
                            </p>
                            <div className="mt-2 space-x-2">
                                <button 
                                    onClick={() => window.location.reload()}
                                    className="bg-yellow-600 hover:bg-blue-700 text-white px-3 py-1 rounded text-xs"
                                >
                                    Retry Loading
                                </button>
                                <button 
                                    onClick={() => {
                                        console.log('=== MANUAL LIBRARY CHECK ===');
                                        console.log('XLSX:', typeof window.XLSX, window.XLSX);
                                        console.log('jsPDF:', typeof window.jspdf, window.jspdf);
                                        console.log('==========================');
                                        
                                        // Try to access XLSX methods
                                        if (window.XLSX) {
                                            console.log('XLSX utils:', window.XLSX.utils);
                                            console.log('XLSX version:', window.XLSX.version);
                                        }
                                        
                                        if (window.jspdf) {
                                            console.log('jsPDF version:', window.jspdf.version);
                                        }
                                        
                                        // Test XLSX functionality
                                        try {
                                            if (window.XLSX && window.XLSX.utils) {
                                                console.log('Testing XLSX functionality...');
                                                const testData = [{ test: 'data' }];
                                                const ws = window.XLSX.utils.json_to_sheet(testData);
                                                console.log('XLSX test successful!', ws);
                                            }
                                        } catch (error) {
                                            console.error('XLSX test failed:', error);
                                        }
                                        
                                        // Test PDF functionality
                                        try {
                                            if (window.jspdf && window.jspdf.jsPDF) {
                                                console.log('Testing PDF functionality...');
                                                const { jsPDF } = window.jspdf;
                                                const testDoc = new jsPDF();
                                                console.log('jsPDF test successful!', testDoc);
                                                
                                                // Test AutoTable if available
                                                if (typeof testDoc.autoTable === 'function') {
                                                    console.log('AutoTable plugin is available!');
                                                } else {
                                                    console.log('AutoTable plugin NOT available');
                                                }
                                                
                                                // Test basic PDF generation
                                                try {
                                                    testDoc.text('Test PDF', 20, 20);
                                                    console.log('Basic PDF generation test successful!');
                                                } catch (e) {
                                                    console.error('Basic PDF generation test failed:', e);
                                                }
                                            }
                                        } catch (error) {
                                            console.error('PDF test failed:', error);
                                        }
                                    }}
                                    className="bg-blue-600 hover:bg-blue-700 text-white px-3 py-1 rounded text-xs"
                                >
                                    Check Console
                                </button>
                            </div>
                        </div>
                    )}
                    
                    <div className="space-y-3">
                        <button
                            onClick={handleDownload}
                            disabled={!librariesLoaded}
                            className={`inline-flex items-center gap-2 shadow-lg transform transition-all duration-300 text-white font-bold py-3 px-8 rounded-lg ${
                                librariesLoaded 
                                    ? 'bg-gradient-to-r from-blue-500 to-indigo-600 hover:from-blue-600 hover:to-indigo-700 hover:scale-105' 
                                    : 'bg-gray-400 cursor-not-allowed'
                            }`}
                        >
                            <IconDownload />
                            {librariesLoaded ? 'Download Report' : 'Loading Libraries...'}
                        </button>
                        

                    </div>
                </div>
            </div>
        </div>
    );
};

// --- MAIN APP COMPONENT (PARENT) ---
export default function App() {
    const [orders, setOrders] = useState<Order[]>([]);
    const [loading, setLoading] = useState(true);
    const socket = useRef<any>(null);

    // Use environment variable for the API URL
    const apiUrl = process.env.NEXT_PUBLIC_API_URL || " ";

    useEffect(() => {
        // Initialize socket connection
        socket.current = io(apiUrl);

        const fetchOrders = async () => {
            setLoading(true);
            try {
                const response = await fetch(`${apiUrl}api/orders`);
                if (!response.ok) throw new Error("Failed to fetch orders");
                const data = await response.json();
                // Sort orders by date, newest first
                const sortedOrders = data.orders.sort((a: Order, b: Order) => new Date(b.orderTime).getTime() - new Date(a.orderTime).getTime());
                setOrders(sortedOrders);
            } catch (error) {
                console.error("Error fetching orders:", error);
                toast.error("Failed to fetch orders");
            } finally {
                setLoading(false);
            }
        };

        fetchOrders();

        socket.current.on("new-order", (newOrder: Order) => {
            setOrders((prev) => [newOrder, ...prev]);
            toast.success("🛎️ New Order Received");
        });

        socket.current.on("order-updated", (updatedOrder: Order) => {
            setOrders((prev) => prev.map((o) => (o._id === updatedOrder._id ? updatedOrder : o)));
            toast.success("An order has been updated.");
        });

        return () => {
            if (socket.current) {
                socket.current.off("new-order");
                socket.current.off("order-updated");
                socket.current.disconnect();
            }
        };
    }, [apiUrl]);

    return (
        <div className="min-h-screen bg-gradient-to-br from-blue-50 via-white to-indigo-50 font-sans p-4 sm:p-10">
            <div className="container mx-auto">
                {loading ? (
                    <Loading />
                ) : (
                    <ReportsPage orders={orders} />
                )}
            </div>
        </div>
    );
}