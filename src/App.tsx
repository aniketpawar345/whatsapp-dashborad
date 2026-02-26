/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useRef, useEffect } from 'react';
import { 
  Plus, 
  Trash2, 
  Download, 
  Upload, 
  MessageSquare, 
  UserPlus, 
  FileSpreadsheet,
  Save,
  Copy,
  CheckCircle2,
  Phone,
  User,
  X
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import * as XLSX from 'xlsx';
import { clsx, type ClassValue } from 'clsx';
import { twMerge } from 'tailwind-merge';

// --- Utilities ---
function cn(...inputs: ClassValue[]) {
  return twMerge(clsx(inputs));
}

interface Contact {
  id: string;
  name: string;
  phone: string;
}

export default function App() {
  const [contacts, setContacts] = useState<Contact[]>([
    { id: '1', name: 'John Doe', phone: '+1234567890' },
    { id: '2', name: 'Jane Smith', phone: '+0987654321' },
  ]);
  const [isImporting, setIsImporting] = useState(false);
  const [copySuccess, setCopySuccess] = useState(false);
  const fileInputRef = useRef<HTMLInputElement>(null);

  // --- Handlers ---
  const addRow = () => {
    const newContact: Contact = {
      id: Math.random().toString(36).substr(2, 9),
      name: '',
      phone: '',
    };
    setContacts([...contacts, newContact]);
  };

  const updateContact = (id: string, field: keyof Contact, value: string) => {
    setContacts(contacts.map(c => c.id === id ? { ...c, [field]: value } : c));
  };

  const removeContact = (id: string) => {
    setContacts(contacts.filter(c => c.id !== id));
  };

  const exportToExcel = () => {
    const data = contacts.map(({ name, phone }) => ({ Name: name, 'Phone Number': phone }));
    const ws = XLSX.utils.json_to_sheet(data);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Contacts");
    XLSX.writeFile(wb, "contacts.xlsx");
  };

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      const bstr = evt.target?.result;
      const wb = XLSX.read(bstr, { type: 'binary' });
      const wsname = wb.SheetNames[0];
      const ws = wb.Sheets[wsname];
      const data = XLSX.utils.sheet_to_json(ws) as any[];
      
      const newContacts: Contact[] = data.map((item: any) => ({
        id: Math.random().toString(36).substr(2, 9),
        name: String(item.Name || item.name || ''),
        phone: String(item['Phone Number'] || item.phone || item.Phone || ''),
      }));

      setContacts([...contacts, ...newContacts]);
    };
    reader.readAsBinaryString(file);
  };

  const generateVCard = () => {
    let vcard = "";
    contacts.forEach(contact => {
      if (contact.name && contact.phone) {
        vcard += "BEGIN:VCARD\n";
        vcard += "VERSION:3.0\n";
        vcard += `FN:${contact.name}\n`;
        vcard += `TEL;TYPE=CELL:${contact.phone}\n`;
        vcard += "END:VCARD\n";
      }
    });

    const blob = new Blob([vcard], { type: "text/vcard" });
    const url = window.URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.setAttribute('download', 'contacts.vcf');
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  };

  const copyNumbersForWhatsApp = () => {
    const numbers = contacts
      .map(c => String(c.phone || '').replace(/\D/g, ''))
      .filter(n => n.length > 0)
      .join(', ');
    
    navigator.clipboard.writeText(numbers);
    setCopySuccess(true);
    setTimeout(() => setCopySuccess(false), 2000);
  };

  return (
    <div className="min-h-screen bg-[#F8F9FA] text-[#1A1A1A] font-sans selection:bg-emerald-100">
      {/* Header */}
      <header className="bg-white border-b border-gray-200 sticky top-0 z-10">
        <div className="max-w-6xl mx-auto px-6 py-4 flex flex-col md:flex-row md:items-center justify-between gap-4">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 bg-emerald-500 rounded-xl flex items-center justify-center text-white shadow-lg shadow-emerald-200">
              <UserPlus size={24} />
            </div>
            <div>
              <h1 className="text-xl font-semibold tracking-tight">ContactSync</h1>
              <p className="text-xs text-gray-500 font-medium uppercase tracking-wider">WhatsApp Group Tool</p>
            </div>
          </div>

          <div className="flex items-center gap-2 overflow-x-auto pb-2 md:pb-0">
            <button 
              onClick={() => fileInputRef.current?.click()}
              className="flex items-center gap-2 px-4 py-2 bg-white border border-gray-200 rounded-lg text-sm font-medium hover:bg-gray-50 transition-colors whitespace-nowrap"
            >
              <Upload size={16} />
              Import Excel
            </button>
            <input 
              type="file" 
              ref={fileInputRef} 
              className="hidden" 
              accept=".xlsx, .xls, .csv"
              onChange={handleFileUpload}
            />
            <button 
              onClick={exportToExcel}
              className="flex items-center gap-2 px-4 py-2 bg-white border border-gray-200 rounded-lg text-sm font-medium hover:bg-gray-50 transition-colors whitespace-nowrap"
            >
              <Download size={16} />
              Export Excel
            </button>
          </div>
        </div>
      </header>

      <main className="max-w-6xl mx-auto px-6 py-8">
        <div className="grid grid-cols-1 lg:grid-cols-4 gap-8">
          
          {/* Main Spreadsheet Area */}
          <div className="lg:col-span-3 space-y-6">
            <div className="bg-white rounded-2xl border border-gray-200 shadow-sm overflow-hidden">
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="bg-gray-50 border-b border-gray-200">
                      <th className="px-6 py-4 text-xs font-semibold text-gray-500 uppercase tracking-wider w-12 text-center">#</th>
                      <th className="px-6 py-4 text-xs font-semibold text-gray-500 uppercase tracking-wider">
                        <div className="flex items-center gap-2">
                          <User size={14} />
                          Full Name
                        </div>
                      </th>
                      <th className="px-6 py-4 text-xs font-semibold text-gray-500 uppercase tracking-wider">
                        <div className="flex items-center gap-2">
                          <Phone size={14} />
                          Phone Number
                        </div>
                      </th>
                      <th className="px-6 py-4 text-xs font-semibold text-gray-500 uppercase tracking-wider w-20"></th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-gray-100">
                    <AnimatePresence initial={false}>
                      {contacts.map((contact, index) => (
                        <motion.tr 
                          key={contact.id}
                          initial={{ opacity: 0, y: 10 }}
                          animate={{ opacity: 1, y: 0 }}
                          exit={{ opacity: 0, scale: 0.95 }}
                          className="group hover:bg-gray-50/50 transition-colors"
                        >
                          <td className="px-6 py-4 text-sm text-gray-400 text-center font-mono">
                            {index + 1}
                          </td>
                          <td className="px-6 py-3">
                            <input 
                              type="text" 
                              value={contact.name}
                              onChange={(e) => updateContact(contact.id, 'name', e.target.value)}
                              placeholder="Enter name..."
                              className="w-full bg-transparent border-none focus:ring-0 text-sm font-medium placeholder:text-gray-300"
                            />
                          </td>
                          <td className="px-6 py-3">
                            <input 
                              type="tel" 
                              value={contact.phone}
                              onChange={(e) => updateContact(contact.id, 'phone', e.target.value)}
                              placeholder="+1 234 567 890"
                              className="w-full bg-transparent border-none focus:ring-0 text-sm font-mono placeholder:text-gray-300"
                            />
                          </td>
                          <td className="px-6 py-3 text-right">
                            <button 
                              onClick={() => removeContact(contact.id)}
                              className="p-2 text-gray-300 hover:text-red-500 transition-colors opacity-0 group-hover:opacity-100"
                            >
                              <Trash2 size={16} />
                            </button>
                          </td>
                        </motion.tr>
                      ))}
                    </AnimatePresence>
                  </tbody>
                </table>
              </div>
              
              <div className="p-4 bg-gray-50/50 border-t border-gray-100">
                <button 
                  onClick={addRow}
                  className="w-full py-3 flex items-center justify-center gap-2 text-sm font-medium text-emerald-600 hover:bg-emerald-50 rounded-xl transition-colors border-2 border-dashed border-emerald-200"
                >
                  <Plus size={18} />
                  Add New Contact
                </button>
              </div>
            </div>
          </div>

          {/* Sidebar Actions */}
          <div className="space-y-6">
            <div className="bg-white p-6 rounded-2xl border border-gray-200 shadow-sm space-y-6">
              <h2 className="text-sm font-semibold text-gray-900 uppercase tracking-wider">Actions</h2>
              
              <div className="space-y-3">
                <button 
                  onClick={generateVCard}
                  disabled={contacts.length === 0}
                  className="w-full flex items-center gap-3 p-4 bg-emerald-600 text-white rounded-xl font-medium hover:bg-emerald-700 transition-all shadow-lg shadow-emerald-200 disabled:opacity-50 disabled:shadow-none"
                >
                  <Save size={20} />
                  <div className="text-left">
                    <p className="text-sm">Sync to Phone</p>
                    <p className="text-[10px] opacity-80 font-normal">Download .vcf file</p>
                  </div>
                </button>

                <button 
                  onClick={copyNumbersForWhatsApp}
                  disabled={contacts.length === 0}
                  className={cn(
                    "w-full flex items-center gap-3 p-4 rounded-xl font-medium transition-all border",
                    copySuccess 
                      ? "bg-emerald-50 border-emerald-200 text-emerald-700" 
                      : "bg-white border-gray-200 text-gray-700 hover:bg-gray-50"
                  )}
                >
                  {copySuccess ? <CheckCircle2 size={20} /> : <Copy size={20} />}
                  <div className="text-left">
                    <p className="text-sm">WhatsApp Group Helper</p>
                    <p className="text-[10px] opacity-80 font-normal">Copy numbers for group</p>
                  </div>
                </button>
              </div>

              <div className="pt-4 border-t border-gray-100">
                <div className="flex items-start gap-3 p-4 bg-blue-50 rounded-xl text-blue-700">
                  <MessageSquare size={20} className="shrink-0 mt-0.5" />
                  <div className="text-xs space-y-2">
                    <p className="font-semibold">How to use:</p>
                    <ol className="list-decimal ml-4 space-y-1 opacity-90">
                      <li>Add names and numbers in the sheet.</li>
                      <li>Click <b>Sync to Phone</b> and open the file on your mobile.</li>
                      <li>Save all contacts to your phonebook.</li>
                      <li>Click <b>WhatsApp Helper</b> to copy numbers.</li>
                      <li>In WhatsApp, create a <b>New Group</b> and paste the numbers.</li>
                    </ol>
                  </div>
                </div>
              </div>
            </div>

            <div className="bg-emerald-900 p-6 rounded-2xl text-white shadow-xl">
              <div className="flex items-center gap-2 mb-4">
                <FileSpreadsheet size={20} className="text-emerald-400" />
                <h3 className="text-sm font-semibold">Stats</h3>
              </div>
              <div className="grid grid-cols-2 gap-4">
                <div>
                  <p className="text-2xl font-bold">{contacts.length}</p>
                  <p className="text-[10px] text-emerald-400 uppercase tracking-wider font-medium">Total Contacts</p>
                </div>
                <div>
                  <p className="text-2xl font-bold">{contacts.filter(c => c.name && c.phone).length}</p>
                  <p className="text-[10px] text-emerald-400 uppercase tracking-wider font-medium">Complete</p>
                </div>
              </div>
            </div>
          </div>

        </div>
      </main>

      {/* Footer */}
      <footer className="max-w-6xl mx-auto px-6 py-12 border-t border-gray-200 mt-12">
        <div className="flex flex-col md:flex-row justify-between items-center gap-6 opacity-40 grayscale hover:grayscale-0 transition-all">
          <div className="flex items-center gap-2">
            <UserPlus size={16} />
            <span className="text-sm font-semibold tracking-tighter">CONTACTSYNC v1.0</span>
          </div>
          <p className="text-xs font-medium">Crafted for seamless mobile contact management.</p>
        </div>
      </footer>
    </div>
  );
}
