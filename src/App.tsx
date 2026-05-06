import * as React from 'react';
import { useState, useEffect, useRef } from 'react';
import { 
  LayoutDashboard, 
  Boxes, 
  ShoppingCart, 
  LogOut, 
  UserCircle, 
  Mars, 
  Venus, 
  FileSpreadsheet, 
  RotateCcw, 
  Edit3, 
  CheckCircle2, 
  XCircle,
  AlertCircle,
  Info,
  Shirt,
  Tag,
  TrendingUp,
  Settings,
  Shield,
  UserPlus,
  Trash2,
  Ban,
  Check,
  Search,
  Plus,
  University,
  GraduationCap,
  School,
  Watch,
  Mail,
  Eye,
  EyeOff,
  Bell,
  Calendar,
  Filter,
  MoreVertical,
  ChevronRight,
  Package,
  Truck,
  Clock,
  X,
  Menu,
  ChevronLeft,
  Download,
  Minus,
  Copy,
  FileText,
  ShoppingBag,
  Backpack,
  Box
} from 'lucide-react';
import * as XLSX from 'xlsx';
import { motion, AnimatePresence } from 'motion/react';
import { 
  BarChart, 
  Bar, 
  XAxis, 
  YAxis, 
  CartesianGrid, 
  Tooltip, 
  ResponsiveContainer, 
  Cell 
} from 'recharts';
import { 
  Inventory, 
  User, 
  DEFAULT_DATA, 
  ALLOWED_DOMAIN, 
  INITIAL_SUPERADMIN_EMAILS, 
  INITIAL_ADMIN_EMAILS,
  Product,
  NEU_LOGO_URL,
  ManagedUser,
  Order,
  CartItem,
  AppNotification
} from './types';
import { cn } from './lib/utils';
import { initializeApp } from 'firebase/app';
import { auth, db, googleProvider } from './firebase';
import { signInWithPopup, onAuthStateChanged, signOut } from 'firebase/auth';
import { 
  doc, 
  getDoc, 
  setDoc, 
  deleteDoc,
  collection, 
  onSnapshot,
  query,
  where,
  getDocsFromServer,
  getDocFromServer,
  addDoc,
  serverTimestamp
} from 'firebase/firestore';

// Call this to test the connection on boot
export async function testFirestoreConnection(db: any) {
  try {
    // Attempt to read a non-existent doc to trigger a server roundtrip
    await getDocFromServer(doc(db, '_connection_test', 'initial'));
    console.log("Firebase connection established successfully");
  } catch (error: any) {
    if (error.message && error.message.includes('the client is offline')) {
      console.error("Firebase connection failed: Client is offline or API key is invalid.");
    }
    // Permissions errors are expected for the test collection if it's protected
  }
}

enum OperationType {
  CREATE = 'create',
  UPDATE = 'update',
  DELETE = 'delete',
  LIST = 'list',
  GET = 'get',
  WRITE = 'write',
}

interface FirestoreErrorInfo {
  error: string;
  operationType: OperationType;
  path: string | null;
  authInfo: {
    userId: string | undefined;
    email: string | null | undefined;
    emailVerified: boolean | undefined;
    isAnonymous: boolean | undefined;
    tenantId: string | null | undefined;
    providerInfo: {
      providerId: string;
      displayName: string | null;
      email: string | null;
      photoUrl: string | null;
    }[];
  }
}

function handleFirestoreError(error: unknown, operationType: OperationType, path: string | null) {
  const errInfo: FirestoreErrorInfo = {
    error: error instanceof Error ? error.message : String(error),
    authInfo: {
      userId: auth.currentUser?.uid,
      email: auth.currentUser?.email,
      emailVerified: auth.currentUser?.emailVerified,
      isAnonymous: auth.currentUser?.isAnonymous,
      tenantId: auth.currentUser?.tenantId,
      providerInfo: auth.currentUser?.providerData.map(provider => ({
        providerId: provider.providerId,
        displayName: provider.displayName,
        email: provider.email,
        photoUrl: provider.photoURL
      })) || []
    },
    operationType,
    path
  }
  console.error('Firestore Error: ', JSON.stringify(errInfo));
  throw new Error(JSON.stringify(errInfo));
}

interface ErrorBoundaryProps {
  children: React.ReactNode;
}

interface ErrorBoundaryState {
  hasError: boolean;
  error: any;
}

class ErrorBoundary extends React.Component<ErrorBoundaryProps, ErrorBoundaryState> {
  constructor(props: ErrorBoundaryProps) {
    super(props);
    (this as any).state = { hasError: false, error: null };
  }

  static getDerivedStateFromError(error: any) {
    return { hasError: true, error };
  }

  componentDidCatch(error: any, errorInfo: any) {
    console.error("ErrorBoundary caught an error", error, errorInfo);
  }

  render() {
    const state = (this as any).state;
    const props = (this as any).props;
    if (state.hasError) {
      let errorMessage = "An unexpected error occurred.";
      try {
        const parsed = JSON.parse(state.error.message);
        if (parsed.error) {
          errorMessage = `Firestore Permission Error: ${parsed.error} during ${parsed.operationType} on ${parsed.path}`;
        }
      } catch (e) {
        errorMessage = state.error.message || errorMessage;
      }

      return (
        <div className="min-h-screen flex items-center justify-center bg-gray-50 p-4">
          <div className="max-w-md w-full bg-white rounded-xl shadow-lg p-8 text-center">
            <AlertCircle className="w-16 h-16 text-red-500 mx-auto mb-4" />
            <h1 className="text-2xl font-bold text-gray-900 mb-2">Something went wrong</h1>
            <p className="text-gray-600 mb-6">{errorMessage}</p>
            <button
              onClick={() => window.location.reload()}
              className="w-full py-3 px-4 bg-blue-600 hover:bg-blue-700 text-white font-semibold rounded-lg transition-colors"
            >
              Reload Application
            </button>
          </div>
        </div>
      );
    }

    return props.children;
  }
}

function Skeleton({ className, ...props }: { className?: string; [key: string]: any }) {
  return <div className={cn("shimmer bg-slate-100 rounded", className)} {...props} />;
}

function InventorySkeleton() {
  return (
    <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-4 gap-6">
      {[1, 2, 3, 4, 5, 6, 7, 8].map(i => (
        <div key={i} className="bg-white rounded-2xl p-4 border border-slate-100 shadow-sm space-y-3">
          <Skeleton className="w-full aspect-square rounded-xl" />
          <div className="space-y-2">
            <Skeleton className="h-4 w-3/4" />
            <Skeleton className="h-3 w-1/2" />
          </div>
          <div className="flex justify-between items-center pt-2">
            <Skeleton className="h-6 w-1/4" />
            <Skeleton className="h-9 w-24 rounded-lg" />
          </div>
        </div>
      ))}
    </div>
  );
}

function EmptyState({ icon: Icon, title, description }: { icon: any, title: string, description: string }) {
  return (
    <div className="flex flex-col items-center justify-center py-20 text-center px-4">
      <div className="w-20 h-20 bg-slate-50 rounded-full flex items-center justify-center mb-6 border border-slate-100">
        <Icon size={40} className="text-slate-300" strokeWidth={1.5} />
      </div>
      <h3 className="text-lg font-black text-slate-800 mb-2 tracking-tight">{title}</h3>
      <p className="text-slate-500 text-sm max-w-xs leading-relaxed">{description}</p>
    </div>
  );
}

function App() {
  const [user, setUser] = useState<User | null>(null);
  const [inventory, setInventory] = useState<Inventory>(DEFAULT_DATA);
  const [activeTab, setActiveTab] = useState<'inventory' | 'dashboard' | 'orders' | 'settings'>('inventory');
  const [isDataLoaded, setIsDataLoaded] = useState(false);
  const [lastUpdated, setLastUpdated] = useState<string>('');

  useEffect(() => {
    if (user && isDataLoaded) {
      const interval = setInterval(() => {
        setLastUpdated(prev => prev);
      }, 60000);
      return () => clearInterval(interval);
    }
  }, [user, isDataLoaded]);

  const getTimeAgo = (dateStr: string) => {
    if (!dateStr) return 'Never';
    const date = new Date(dateStr);
    const now = new Date();
    const diff = Math.floor((now.getTime() - date.getTime()) / 60000);
    if (diff < 1) return 'Just now';
    if (diff < 60) return `${diff}m ago`;
    return date.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
  };

  // Set initial tab based on role when user logs in
  useEffect(() => {
    if (user) {
      if (user.role === 'superadmin' || user.role === 'admin') {
        setActiveTab('dashboard');
      } else {
        setActiveTab('inventory');
      }
    }
  }, [user]);
  const [toast, setToast] = useState<{ message: string; isError: boolean } | null>(null);
  const [loginError, setLoginError] = useState<string | null>(null);
  const [activeCategory, setActiveCategory] = useState<keyof Inventory>('college');
  const [managedUsers, setManagedUsers] = useState<ManagedUser[]>([]);
  const [allUsers, setAllUsers] = useState<User[]>([]);
  const [newAdminEmail, setNewAdminEmail] = useState('');
  const [newAdminRole, setNewAdminRole] = useState<'admin' | 'superadmin'>('admin');
  const [orders, setOrders] = useState<Order[]>([]);
  const [notifications, setNotifications] = useState<AppNotification[]>([]);
  const [csvMode, setCsvMode] = useState<'append' | 'overwrite'>('append');
  const [showNotifications, setShowNotifications] = useState(false);
  const [isSidebarCollapsed, setIsSidebarCollapsed] = useState(false);
  const [isProfileOpen, setIsProfileOpen] = useState(false);
  const [isInventoryMenuOpen, setIsInventoryMenuOpen] = useState(false);
  const [isMobileMenuOpen, setIsMobileMenuOpen] = useState(false);
  const [expandedOrderId, setExpandedOrderId] = useState<string | null>(null);
  const [orderFilter, setOrderFilter] = useState<'all' | 'pending' | 'approved' | 'ready' | 'completed' | 'cancelled'>('all');

  const profileRef = useRef<HTMLDivElement>(null);
  const notificationsRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    const handleClickOutside = (event: MouseEvent) => {
      if (profileRef.current && !profileRef.current.contains(event.target as Node)) {
        setIsProfileOpen(false);
      }
      if (notificationsRef.current && !notificationsRef.current.contains(event.target as Node)) {
        setShowNotifications(false);
      }
    };
    document.addEventListener('mousedown', handleClickOutside);
    return () => document.removeEventListener('mousedown', handleClickOutside);
  }, []);

  const [editingProduct, setEditingProduct] = useState<{ category: keyof Inventory, name: string, product: Product } | null>(null);

  const handleUpdateProduct = async (category: keyof Inventory, oldName: string, updatedProduct: Product) => {
    try {
      const oldProductId = `${category}_${oldName.replace(/\s+/g, '_').toLowerCase()}`;
      const newProductId = `${updatedProduct.category}_${updatedProduct.name.replace(/\s+/g, '_').toLowerCase()}`;

      if (oldName !== 'New Product' && oldProductId !== newProductId) {
        // Name or category changed, need to delete old and create new
        await deleteDoc(doc(db, 'inventory', oldProductId));
      }

      await setDoc(doc(db, 'inventory', newProductId), {
        ...updatedProduct
      });

      showToast(`Successfully ${oldName === 'New Product' ? 'added' : 'updated'} ${updatedProduct.name}`);
      setEditingProduct(null);
    } catch (error) {
      handleFirestoreError(error, OperationType.WRITE, `inventory/${oldName}`);
    }
  };

  // Calculate most purchased products
  const productPurchaseData = React.useMemo(() => {
    const counts: Record<string, number> = {};
    const relevantStatuses = ['approved', 'ready', 'completed'];
    orders.filter(o => relevantStatuses.includes(o.status)).forEach(order => {
      order.items.forEach(item => {
        counts[item.productName] = (counts[item.productName] || 0) + item.quantity;
      });
    });
    
    return Object.entries(counts)
      .map(([name, value]) => ({ name, value }))
      .sort((a, b) => b.value - a.value)
      .slice(0, 8); // Top 8 products
  }, [orders]);
  const [cart, setCart] = useState<CartItem[]>([]);
  const [successOverlay, setSuccessOverlay] = useState<{ message: string } | null>(null);
  const [searchQuery, setSearchQuery] = useState('');
  const [salesPeriod, setSalesPeriod] = useState<'daily' | 'weekly' | 'monthly'>('monthly');
  const [isCartOpen, setIsCartOpen] = useState(false);
  // Calculate Sales Figures
  const salesData = React.useMemo(() => {
    const now = new Date();
    const today = new Date(now.getFullYear(), now.getMonth(), now.getDate()).getTime();
    
    // Weekly (7 days ago)
    const sevenDaysAgo = today - (7 * 24 * 60 * 60 * 1000);
    
    // Monthly (30 days ago)
    const thirtyDaysAgo = today - (30 * 24 * 60 * 60 * 1000);
    const realizedStatuses = ['approved', 'ready', 'completed'];

    const realizedOrders = orders.filter(o => realizedStatuses.includes(o.status));
    const pendingOrders = orders.filter(o => o.status === 'pending');

    const daily = realizedOrders.filter(o => new Date(o.updatedAt || o.createdAt || 0).getTime() >= today)
      .reduce((sum, o) => sum + o.totalAmount, 0);
    
    const weekly = realizedOrders.filter(o => new Date(o.updatedAt || o.createdAt || 0).getTime() >= sevenDaysAgo)
      .reduce((sum, o) => sum + o.totalAmount, 0);
    
    const monthly = realizedOrders.filter(o => new Date(o.updatedAt || o.createdAt || 0).getTime() >= thirtyDaysAgo)
      .reduce((sum, o) => sum + o.totalAmount, 0);

    const projected = pendingOrders.reduce((sum, o) => sum + o.totalAmount, 0);

    const currentPeriodTotal = salesPeriod === 'daily' ? daily : salesPeriod === 'weekly' ? weekly : monthly;

    return { daily, weekly, monthly, projected, currentPeriodTotal };
  }, [orders, salesPeriod]);

  const handleDownloadInventory = () => {
    try {
      const data: any[] = [];
      Object.entries(inventory).forEach(([category, products]) => {
        Object.entries(products).forEach(([name, product]) => {
          Object.entries(product.sizes).forEach(([size, stock]) => {
            data.push({
              Category: category,
              Name: name,
              Size: size,
              Stock: stock,
              Price: product.prices[size] || 0,
              ImageUrl: product.imageUrl || ''
            });
          });
        });
      });

      const ws = XLSX.utils.json_to_sheet(data);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, "Inventory");
      XLSX.writeFile(wb, `NEUnifits_Inventory_${new Date().toISOString().split('T')[0]}.xlsx`);
      showToast("Inventory downloaded");
    } catch (error) {
      console.error("Download error:", error);
      showToast("Failed to download inventory", true);
    }
  };

  const handleDownloadTemplate = () => {
    try {
      const templateData = [
        { Category: 'college', Name: 'Male Polo', Size: 'M', Stock: 50, Price: 390, ImageUrl: '' },
        { Category: 'highschool', Name: 'Female Blouse', Size: 'S', Stock: 30, Price: 360, ImageUrl: '' },
        { Category: 'accessories', Name: 'Neu Patch', Size: 'Big', Stock: 100, Price: 50, ImageUrl: '' },
      ];

      const ws = XLSX.utils.json_to_sheet(templateData);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, "Template");
      XLSX.writeFile(wb, "NEUnifits_Inventory_Template.xlsx");
      showToast("Template downloaded");
    } catch (error) {
      console.error("Template error:", error);
      showToast("Failed to download template", true);
    }
  };

  const [pickupModal, setPickupModal] = useState<{
    isOpen: boolean;
    order: Order;
  } | null>(null);

  const [cancelModal, setCancelModal] = useState<{
    isOpen: boolean;
    order: Order;
  } | null>(null);
  const [cancellationReasonText, setCancellationReasonText] = useState("");
  
  // Auth Form State
  const [isLoading, setIsLoading] = useState(false);

  // Auth State Listener
  useEffect(() => {
    testFirestoreConnection(db);
    
    async function testConnection() {
      try {
        await getDocsFromServer(query(collection(db, 'inventory'), where('category', '==', 'college')));
      } catch (error) {
        if(error instanceof Error && error.message.includes('the client is offline')) {
          console.error("Please check your Firebase configuration. ");
        }
      }
    }
    testConnection();

    const unsubscribe = onAuthStateChanged(auth, async (firebaseUser) => {
      if (firebaseUser) {
        try {
          // Check managed_users first for roles/blocks
          const managedDoc = await getDoc(doc(db, 'managed_users', firebaseUser.email?.toLowerCase() || ''));
          const userDoc = await getDoc(doc(db, 'users', firebaseUser.uid));
          
          let role: User['role'] = 'student';
          let blocked = false;

          if (managedDoc.exists()) {
            role = managedDoc.data().role;
            blocked = managedDoc.data().blocked;
          } else if (userDoc.exists()) {
            role = userDoc.data().role;
            blocked = userDoc.data().blocked;
          } else {
            // New user or first time login
            const email = firebaseUser.email?.toLowerCase() || '';
            if (INITIAL_SUPERADMIN_EMAILS.includes(email)) {
              role = 'superadmin';
            } else if (INITIAL_ADMIN_EMAILS.includes(email)) {
              role = 'admin';
            }
          }

          if (blocked) {
            setLoginError("Your account has been blocked. Please contact a super admin.");
            signOut(auth);
            return;
          }

          // Sync to users collection
          await setDoc(doc(db, 'users', firebaseUser.uid), {
            email: firebaseUser.email?.toLowerCase() || '',
            name: firebaseUser.displayName || firebaseUser.email?.split('@')[0],
            role: role,
            blocked: false,
            picture: firebaseUser.photoURL || ''
          }, { merge: true });

          setUser({
            name: firebaseUser.displayName || firebaseUser.email?.split('@')[0] || 'User',
            email: firebaseUser.email?.toLowerCase() || '',
            picture: firebaseUser.photoURL || '',
            role: role
          });
        } catch (error: any) {
          if (error.code === 'permission-denied') {
            handleFirestoreError(error, OperationType.GET, 'auth_init_fetch');
          } else {
            console.error("Auth State Firestore Error:", error);
          }
        }
      } else {
        setUser(null);
      }
    });

    return () => unsubscribe();
  }, []);

  // Load inventory from Firestore
  useEffect(() => {
    if (!user) {
      setInventory({ college: {}, highschool: {}, accessories: {} });
      return;
    }

    const unsubscribe = onSnapshot(collection(db, 'inventory'), (snapshot) => {
      const newInventory: Inventory = { college: {}, highschool: {}, accessories: {} };
      snapshot.docs.forEach(doc => {
        const data = doc.data();
        const category = data.category as keyof Inventory;
        if (newInventory[category]) {
          newInventory[category][data.name] = {
            name: data.name,
            category: data.category,
            sizes: data.sizes,
            prices: data.prices,
            imageUrl: data.imageUrl,
            hidden: data.hidden
          };
        }
      });
      setInventory(newInventory);
      setIsDataLoaded(true);
      setLastUpdated(new Date().toISOString());
    }, (error) => {
      handleFirestoreError(error, OperationType.GET, 'inventory');
    });
    return () => unsubscribe();
  }, [user]);
  
  // Load notifications
  useEffect(() => {
    if (!user) {
      setNotifications([]);
      return;
    }

    const q = query(collection(db, 'notifications'), where('userId', '==', auth.currentUser?.uid));
    const unsubscribe = onSnapshot(q, (snapshot) => {
      const notifs = snapshot.docs.map(doc => ({
        id: doc.id,
        ...doc.data()
      } as AppNotification)).sort((a, b) => {
        const dateA = a.createdAt ? new Date(a.createdAt).getTime() : 0;
        const dateB = b.createdAt ? new Date(b.createdAt).getTime() : 0;
        return dateB - dateA;
      });

      // Show toast for new unread notifications
      const prevNotifs = notifications;
      if (prevNotifs.length > 0 && notifs.length > prevNotifs.length) {
        const newest = notifs[0];
        if (!newest.read && newest.createdAt && new Date(newest.createdAt).getTime() > Date.now() - 5000) {
           showToast(newest.title);
        }
      }

      setNotifications(notifs);
    }, (error) => {
      handleFirestoreError(error, OperationType.GET, 'notifications');
    });
    return () => unsubscribe();
  }, [user]);

  const [confirmModal, setConfirmModal] = useState<{
    isOpen: boolean;
    title: string;
    message: string;
    onConfirm: () => void;
  } | null>(null);

  const [promptModal, setPromptModal] = useState<{
    isOpen: boolean;
    title: string;
    message: string;
    defaultValue: string;
    onConfirm: (value: string) => void;
  } | null>(null);

  const handleMarkAsRead = async (notificationId: string) => {
    try {
      await setDoc(doc(db, 'notifications', notificationId), { read: true }, { merge: true });
    } catch (error) {
      handleFirestoreError(error, OperationType.UPDATE, `notifications/${notificationId}`);
    }
  };

  const exportOrdersToExcel = () => {
    const data = orders.map(order => ({
      'Order ID': order.id,
      'Student Name': order.studentName,
      'Email': order.studentEmail,
      'Items': order.items.map(i => `${i.productName} (${i.size}) x${i.quantity}`).join('; '),
      'Total Amount': `₱${order.totalAmount}`,
      'Status': order.status,
      'Pickup Date': order.pickupDate || 'N/A',
      'Date Created': new Date(order.createdAt).toLocaleString()
    }));
    
    const ws = XLSX.utils.json_to_sheet(data);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Orders");
    ws['!cols'] = [
      { wch: 15 }, { wch: 20 }, { wch: 25 }, { wch: 40 }, { wch: 15 }, { wch: 15 }, { wch: 15 }, { wch: 20 }
    ];
    XLSX.writeFile(wb, `NEUnifits_Orders_${new Date().toISOString().split('T')[0]}.xlsx`);
    showToast("Orders exported successfully");
  };
  const handleAddAdmin = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!newAdminEmail.endsWith(ALLOWED_DOMAIN)) {
      showToast(`Only ${ALLOWED_DOMAIN} emails are allowed.`, true);
      return;
    }
    
    try {
      // Use a dedicated 'managed_users' collection for pre-assigned roles.
      await setDoc(doc(db, 'managed_users', newAdminEmail.toLowerCase()), {
        email: newAdminEmail.toLowerCase(),
        role: newAdminRole,
        blocked: false,
        addedAt: new Date().toISOString()
      });
      
      setNewAdminEmail('');
      showToast(`Added ${newAdminEmail} as ${newAdminRole}`);
    } catch (error: any) {
      if (error.code === 'permission-denied') {
        handleFirestoreError(error, OperationType.WRITE, 'managed_users');
      } else {
        showToast(error.message, true);
      }
    }
  };

  const handleBlockUser = async (email: string, currentBlocked: boolean) => {
    if (email === user?.email) {
      showToast("You cannot block yourself", true);
      return;
    }
    
    setConfirmModal({
      isOpen: true,
      title: currentBlocked ? "Unblock User" : "Block User",
      message: `Are you sure you want to ${currentBlocked ? 'unblock' : 'block'} ${email}?`,
      onConfirm: async () => {
        try {
          await setDoc(doc(db, 'managed_users', email), { blocked: !currentBlocked }, { merge: true });
          showToast(`${currentBlocked ? 'Unblocked' : 'Blocked'} ${email}`);
        } catch (error: any) {
          if (error.code === 'permission-denied') {
            handleFirestoreError(error, OperationType.WRITE, `managed_users/${email}`);
          } else {
            showToast(error.message, true);
          }
        }
        setConfirmModal(null);
      }
    });
  };

  const addToCart = (item: CartItem) => {
    setCart(prev => {
      const existing = prev.find(i => i.productName === item.productName && i.size === item.size);
      if (existing) {
        return prev.map(i => i === existing ? { ...i, quantity: i.quantity + 1 } : i);
      }
      return [...prev, item];
    });
    setSuccessOverlay({ message: "Item has been added to your shopping cart" });
  };

  const removeFromCart = (index: number) => {
    setCart(prev => prev.filter((_, i) => i !== index));
  };

  const updateCartQuantity = (index: number, delta: number) => {
    setCart(prev => prev.map((item, i) => {
      if (i === index) {
        const newQty = Math.max(1, item.quantity + delta);
        return { ...item, quantity: newQty };
      }
      return item;
    }));
  };

  const clearCart = () => setCart([]);

  const handlePlaceOrder = async () => {
    if (!user || cart.length === 0) return;
    
    const totalAmount = cart.reduce((sum, item) => sum + (item.price * item.quantity), 0);
    
    try {
      await addDoc(collection(db, 'orders'), {
        studentEmail: user.email.toLowerCase(),
        studentName: user.name,
        studentUid: auth.currentUser?.uid,
        items: cart,
        totalAmount,
        status: 'pending',
        createdAt: serverTimestamp()
      });
      clearCart();
      setIsCartOpen(false);
      setSuccessOverlay({ message: "Order has been placed successfully!" });
    } catch (error: any) {
      handleFirestoreError(error, OperationType.CREATE, 'orders');
    }
  };

  const handleDeleteUser = async (email: string) => {
    if (email === user?.email) {
      showToast("You cannot delete yourself", true);
      return;
    }
    setConfirmModal({
      isOpen: true,
      title: "Delete User Account",
      message: `Are you sure you want to permanently delete ${email}? This action cannot be undone.`,
      onConfirm: async () => {
        try {
          // Delete from managed_users
          await deleteDoc(doc(db, 'managed_users', email));
          
          // Also try to find and delete from users collection if possible
          const userQuery = query(collection(db, 'users'), where('email', '==', email.toLowerCase()));
          const userSnap = await getDocsFromServer(userQuery);
          
          const deletePromises = userSnap.docs.map(d => 
            deleteDoc(doc(db, 'users', d.id)).catch(e => {
              handleFirestoreError(e, OperationType.DELETE, `users/${d.id}`);
              throw e;
            })
          );
          await Promise.all(deletePromises);

          showToast(`Successfully deleted ${email}`);
        } catch (error: any) {
          handleFirestoreError(error, OperationType.DELETE, `managed_users/${email}`);
        }
        setConfirmModal(null);
      }
    });
  };

  // Load managed users from Firestore
  useEffect(() => {
    if (!user || user.role !== 'superadmin') {
      setManagedUsers([]);
      return;
    }

    const unsubscribe = onSnapshot(collection(db, 'managed_users'), (snapshot) => {
      const users: ManagedUser[] = snapshot.docs.map(doc => ({
        email: doc.data().email,
        role: doc.data().role,
        blocked: doc.data().blocked || false,
        addedAt: doc.data().addedAt || new Date().toISOString()
      }));
      setManagedUsers(users);
    }, (error) => {
      handleFirestoreError(error, OperationType.GET, 'managed_users');
    });
    return () => unsubscribe();
  }, [user]);

  // Load all registered users from Firestore
  useEffect(() => {
    if (!user || user.role === 'student') return;

    const q = query(collection(db, 'orders'), where('status', '==', 'completed'));
    const unsubscribe = onSnapshot(q, (snapshot) => {
      const ords = snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() } as Order));
      setOrders(prev => {
        return prev; 
      });
    }, (error) => {
      handleFirestoreError(error, OperationType.LIST, 'orders');
    });
    // This is redundant if I already have a global orders listener.
    // Let's check for existing global orders listener.
  }, [user]);

  // Existing global orders listener (I need to find it and ensure it fetches everything for admins)

  useEffect(() => {
    if (!user || user.role === 'student') return;

    const unsubscribe = onSnapshot(collection(db, 'users'), (snapshot) => {
      const users: User[] = snapshot.docs.map(doc => ({
        name: doc.data().name || 'Unknown',
        email: doc.data().email || '',
        picture: doc.data().picture || '',
        role: doc.data().role || 'student',
        blocked: doc.data().blocked || false
      }));
      setAllUsers(users);
    }, (error) => {
      handleFirestoreError(error, OperationType.GET, 'users');
    });
    return () => unsubscribe();
  }, [user]);

  // Load orders from Firestore
  useEffect(() => {
    if (!user) {
      setOrders([]);
      return;
    }

    let q = query(collection(db, 'orders'));
    if (user.role === 'student') {
      q = query(collection(db, 'orders'), where('studentEmail', '==', user.email.toLowerCase()));
    }

    const unsubscribe = onSnapshot(q, (snapshot) => {
      const ordersData = snapshot.docs.map(doc => ({
        id: doc.id,
        ...doc.data()
      } as Order)).sort((a, b) => new Date(b.createdAt).getTime() - new Date(a.createdAt).getTime());
      setOrders(ordersData);
    }, (error) => {
      handleFirestoreError(error, OperationType.GET, 'orders');
    });
    return () => unsubscribe();
  }, [user]);

  const showToast = (message: string, isError: boolean = false) => {
    setToast({ message, isError });
    setTimeout(() => setToast(null), 4000);
  };

  const handleGoogleAuth = async () => {
    setLoginError(null);
    setIsLoading(true);
    try {
      const result = await signInWithPopup(auth, googleProvider);
      showToast("Logged in with Google!");
    } catch (error: any) {
      if (error.code === 'auth/operation-not-allowed') {
        setLoginError("Sign-in provider is not enabled in your Firebase Console. Please go to Authentication > Sign-in method and enable the provider.");
      } else if (error.code === 'auth/popup-closed-by-user' || error.code === 'auth/cancelled-popup-request') {
        setLoginError("Sign-in was cancelled. Please try again.");
      } else {
        setLoginError(error.message);
      }
    } finally {
      setIsLoading(false);
    }
  };

  const handleUpdateOrderPickupDate = async (order: Order, newDate: string) => {
    try {
      await setDoc(doc(db, 'orders', order.id), { 
        pickupDate: newDate,
        updatedAt: new Date().toISOString()
      }, { merge: true });
      
      const studentUid = order.studentUid;
      if (studentUid) {
        const dateObj = new Date(newDate);
        const formattedDate = isNaN(dateObj.getTime()) ? newDate : dateObj.toLocaleDateString();
        
        await setDoc(doc(collection(db, 'notifications')), {
          userId: studentUid,
          title: "Pickup Date Updated",
          message: `The pickup date for your order #${order.id.slice(-6)} has been updated to ${formattedDate}.`,
          read: false,
          type: 'order_update',
          createdAt: new Date().toISOString()
        });
      }
      
      showToast("Pickup date updated successfully");
    } catch (error) {
      handleFirestoreError(error, OperationType.UPDATE, `orders/${order.id}`);
    }
  };

  const handleLogout = async () => {
    await signOut(auth);
    setActiveTab('inventory');
    showToast("Logged out successfully");
  };

  const handleUpdateOrderStatus = async (order: Order, newStatus: Order['status'], pickupDate?: string, reason?: string) => {
    console.log('Updating order status:', { orderId: order.id, newStatus, pickupDate, reason });
    try {
      const updateData: any = { 
        status: newStatus,
        updatedAt: serverTimestamp()
      };
      
      // If reverting to pending, clear the pickup date
      if (newStatus === 'pending') {
        updateData.pickupDate = null;
        updateData.cancellationReason = null;
      } else if (pickupDate) {
        updateData.pickupDate = pickupDate;
      }

      if (reason) {
        updateData.cancellationReason = reason;
      }

      await setDoc(doc(db, 'orders', order.id), updateData, { merge: true });
      
      // Send notification to student
      let studentUid = order.studentUid;
      
      // Fallback: If UID is missing, try to find the user by email
      if (!studentUid && order.studentEmail) {
        const usersSnapshot = await getDocsFromServer(query(collection(db, 'users'), where('email', '==', order.studentEmail.toLowerCase())));
        if (!usersSnapshot.empty) {
          studentUid = usersSnapshot.docs[0].id;
        }
      }

      if (studentUid) {
        let title = "Order Update";
        let message = `Your order #${order.id.slice(-6)} status has been updated to ${newStatus}.`;
        
        if (newStatus === 'approved') {
          title = "Order Approved";
          message = `Your order #${order.id.slice(-6)} has been approved.`;
          if (pickupDate) {
            const dateObj = new Date(pickupDate);
            const formattedDate = isNaN(dateObj.getTime()) ? pickupDate : dateObj.toLocaleDateString();
            message += ` Pickup date: ${formattedDate}.`;
          }
        } else if (newStatus === 'ready') {
          title = "Order Ready for Pickup";
          message = `Your order #${order.id.slice(-6)} is now ready for pickup!`;
        } else if (newStatus === 'completed') {
          title = "Order Completed";
          message = `Your order #${order.id.slice(-6)} has been marked as completed. Thank you!`;
        } else if (newStatus === 'cancelled') {
          title = "Order Cancelled";
          message = `Your order #${order.id.slice(-6)} has been cancelled.`;
        }

        await addDoc(collection(db, 'notifications'), {
          userId: studentUid,
          title,
          message,
          read: false,
          type: 'order_update',
          createdAt: serverTimestamp()
        });
      }
      
      showToast(`Order status updated to ${newStatus}`);
    } catch (error: any) {
      handleFirestoreError(error, OperationType.UPDATE, `orders/${order.id}`);
    }
  };

  const handleDeleteOrder = async (orderId: string) => {
    if (!window.confirm("Are you sure you want to remove this order from your history?")) return;
    try {
      await deleteDoc(doc(db, 'orders', orderId));
      showToast("Order removed from history");
    } catch (error) {
      handleFirestoreError(error, OperationType.DELETE, `orders/${orderId}`);
    }
  };

  const handleHideOrderForStudent = async (orderId: string) => {
    try {
      await setDoc(doc(db, 'orders', orderId), {
        hiddenForStudent: true,
        updatedAt: serverTimestamp()
      }, { merge: true });
      showToast("Order erased from your view");
    } catch (error) {
      handleFirestoreError(error, OperationType.WRITE, `orders/${orderId}`);
    }
  };

  const handleExcelUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = async (evt) => {
      const bstr = evt.target?.result;
      const wb = XLSX.read(bstr, { type: 'binary' });
      const wsname = wb.SheetNames[0];
      const ws = wb.Sheets[wsname];
      const data = XLSX.utils.sheet_to_json(ws) as any[];

      if (data.length === 0) {
        showToast("Excel file is empty", true);
        return;
      }

      if (csvMode === 'overwrite') {
        try {
          const snapshot = await getDocsFromServer(collection(db, 'inventory'));
          for (const docRef of snapshot.docs) {
            await deleteDoc(doc(db, 'inventory', docRef.id));
          }
        } catch (error) {
          handleFirestoreError(error, OperationType.DELETE, 'inventory');
        }
        // Clear local state immediately to avoid race conditions
        setInventory({ college: {}, highschool: {}, accessories: {} });
      }

      let updatedCount = 0;
      try {
        for (const row of data) {
        // Flexible column matching based on user requested structure
        const getVal = (keys: string[]) => {
          for (const key of keys) {
            const foundKey = Object.keys(row).find(k => k.toLowerCase().trim() === key.toLowerCase().trim());
            if (foundKey) return row[foundKey];
          }
          return "";
        };

        let productName = getVal(['product_name', 'product', 'item', 'name', 'item_name']).toString().trim();
        let categoryRaw = getVal(['category', 'cat', 'category_name', 'type', 'department']).toString().toLowerCase().trim();
        let size = getVal(['size', 'measurement']).toString().trim();
        
        if (!productName || !size) {
          console.warn("Skipping row due to missing Product Name or Size:", row);
          continue;
        }

        console.log(`Processing row: ${productName}, ${categoryRaw}, ${size}`);
        
        let qtyRaw = getVal(['stock_quantity', 'quantity', 'qty', 'stock', 'count', 'stock_qty']);
        let qty = parseInt(qtyRaw);
        if (isNaN(qty)) qty = 0;

        let priceRaw = getVal(['price', 'cost', 'unit_price', 'amount', 'rate']);
        let price = parseFloat(priceRaw);
        if (isNaN(price)) price = 0;

        let status = getVal(['status', 'state', 'visibility']).toString().toLowerCase().trim();
        let imageUrlFromExcel = getVal(['image', 'url', 'image_url', 'photo', 'link']).toString().trim();

        if (!productName || !size) continue;

        // If category is missing, we'll try to infer or default to highschool if we have a product name
        let categoryKey: keyof Inventory | null = null;
        if (categoryRaw.includes('college') || categoryRaw.includes('univ')) categoryKey = 'college';
        else if (categoryRaw.includes('high') || categoryRaw.includes('school') || categoryRaw.includes('hs') || categoryRaw.includes('jhs') || categoryRaw.includes('shs')) categoryKey = 'highschool';
        else if (categoryRaw.includes('accessories') || categoryRaw.includes('acc') || categoryRaw.includes('uniform') || categoryRaw.includes('shoes') || categoryRaw.includes('patch')) categoryKey = 'accessories';
        else {
          // Default to highschool if category is completely missing or unrecognizable but we have a product
          categoryKey = 'highschool';
        }

        if (categoryKey) {
            const productId = `${categoryKey}_${productName.replace(/\s+/g, '_').toLowerCase()}`;
            try {
              const productDoc = await getDoc(doc(db, 'inventory', productId));
              
              let currentData = productDoc.exists() ? productDoc.data() : {
                name: productName,
                category: categoryKey,
                sizes: {},
                prices: {},
                imageUrl: "",
                hidden: false
              };

              const updatedSizes = { ...(currentData.sizes as any), [size]: qty };
              const updatedPrices = { ...(currentData.prices as any) };
              if (!isNaN(price) && price > 0) {
                updatedPrices[size] = price;
              }
              
              // Update image only if provided and valid
              let finalImageUrl = currentData.imageUrl;
              if (imageUrlFromExcel && (imageUrlFromExcel.startsWith('http') || imageUrlFromExcel.includes('//'))) {
                finalImageUrl = imageUrlFromExcel;
              }

              // Handle status
              const isHidden = status === 'hidden' || status === 'inactive';
              
              await setDoc(doc(db, 'inventory', productId), {
                ...currentData,
                sizes: updatedSizes,
                prices: updatedPrices,
                imageUrl: finalImageUrl,
                hidden: isHidden
              }, { merge: true });
              updatedCount++;
            } catch (error) {
              handleFirestoreError(error, OperationType.WRITE, `inventory/${productId}`);
            }
          }
        }
      } catch (error) {
        console.error("Critical upload error:", error);
      }

      if (updatedCount > 0) {
        showToast(`Successfully updated ${updatedCount} items!`);
      } else {
        showToast("No matching data found. Please check if your columns have headers like 'Item', 'Category', 'Size', and 'Quantity'.", true);
      }
    };
    reader.readAsBinaryString(file);
    e.target.value = '';
  };

  const handleReset = async () => {
    setConfirmModal({
      isOpen: true,
      title: "Reset Inventory",
      message: "This will DELETE all current products and reset to default values. Continue?",
      onConfirm: async () => {
        try {
          // Clear existing inventory first to remove duplicates
          const snapshot = await getDocsFromServer(collection(db, 'inventory'));
          for (const docRef of snapshot.docs) {
            await deleteDoc(doc(db, 'inventory', docRef.id));
          }

          for (const [category, products] of Object.entries(DEFAULT_DATA)) {
            for (const [name, info] of Object.entries(products)) {
              const productId = `${category}_${name.replace(/\s+/g, '_').toLowerCase()}`;
              await setDoc(doc(db, 'inventory', productId), {
                name,
                category,
                ...(info as any)
              });
            }
          }
          showToast("Inventory cleared and reset to default");
        } catch (error) {
          handleFirestoreError(error, OperationType.WRITE, 'inventory');
        }
        setConfirmModal(null);
      }
    });
  };

  const handleUpdateImage = async (category: keyof Inventory, productName: string) => {
    const productId = `${category}_${productName.replace(/\s+/g, '_').toLowerCase()}`;
    const productDoc = await getDoc(doc(db, 'inventory', productId));
    
    if (productDoc.exists()) {
      const currentUrl = productDoc.data().imageUrl || "";
      
      setPromptModal({
        isOpen: true,
        title: "Update Image URL",
        message: `Enter new image URL for "${productName}":\n(Make sure it starts with http:// or https://)`,
        defaultValue: currentUrl,
        onConfirm: async (newUrl: string) => {
          const trimmedUrl = newUrl.trim();
          // Basic URL validation
          if (trimmedUrl !== "" && !trimmedUrl.startsWith('http')) {
            showToast("Invalid URL. It must start with http:// or https://", true);
            return;
          }

          try {
            await setDoc(doc(db, 'inventory', productId), {
              imageUrl: trimmedUrl || `https://picsum.photos/seed/${productName.replace(/\s+/g, '_')}/400/300`
            }, { merge: true });
            showToast(`Updated image for ${productName}`);
          } catch (error) {
            handleFirestoreError(error, OperationType.WRITE, `inventory/${productId}`);
          }
          setPromptModal(null);
        }
      });
    }
  };

  const handleDeleteAllInventory = async () => {
    setConfirmModal({
      isOpen: true,
      title: "Clear All Inventory",
      message: "Are you sure you want to DELETE ALL products from the inventory? This action cannot be undone.",
      onConfirm: async () => {
        try {
          const snapshot = await getDocsFromServer(collection(db, 'inventory'));
          for (const docRef of snapshot.docs) {
            await deleteDoc(doc(db, 'inventory', docRef.id));
          }
          showToast("All inventory items deleted");
        } catch (error) {
          showToast("Error deleting inventory", true);
        }
        setConfirmModal(null);
      }
    });
  };

  const handleCleanDuplicates = async () => {
    setConfirmModal({
      isOpen: true,
      title: "Merge Duplicates",
      message: "This will attempt to merge duplicate products (e.g. 'Pants' into 'Male Pants') within the same category. Continue?",
      onConfirm: async () => {
        try {
          const snapshot = await getDocsFromServer(collection(db, 'inventory'));
          const products = snapshot.docs.map(d => ({ id: d.id, ...(d.data() as any) }));
          let mergedCount = 0;

          for (const p of products) {
            const name = p.name.toLowerCase().trim();
            const category = p.category;
            
            let targetName = "";
            if (name === 'pants') targetName = "Male Pants";
            else if (name === 'skirt') targetName = "Female Skirt";
            else if (name === 'blouse') targetName = "Female Blouse";
            else if (name === 'vest') targetName = "Male Vest";
            else if (name === 'polo' || name === 'polo shirt') targetName = "Male Polo";
            
            if (targetName) {
              const targetId = `${category}_${targetName.replace(/\s+/g, '_').toLowerCase()}`;
              const targetDoc = products.find(prod => prod.id === targetId);
              
              if (targetDoc && p.id !== targetId) {
                const mergedSizes = { ...targetDoc.sizes };
                Object.entries(p.sizes).forEach(([size, qty]) => {
                  mergedSizes[size] = (mergedSizes[size] || 0) + (qty as number);
                });
                
                const mergedPrices = { ...targetDoc.prices, ...p.prices };
                
                await setDoc(doc(db, 'inventory', targetId), {
                  sizes: mergedSizes,
                  prices: mergedPrices
                }, { merge: true });
                
                await deleteDoc(doc(db, 'inventory', p.id));
                mergedCount++;
              }
            }
          }
          showToast(`Merged ${mergedCount} duplicate entries`);
        } catch (error) {
          showToast("Error merging duplicates", true);
        }
        setConfirmModal(null);
      }
    });
  };

  const handleDeleteProduct = async (category: keyof Inventory, productName: string) => {
    setConfirmModal({
      isOpen: true,
      title: "Delete Product",
      message: `Are you sure you want to delete "${productName}"? This action cannot be undone.`,
      onConfirm: async () => {
        const productId = `${category}_${productName.replace(/\s+/g, '_').toLowerCase()}`;
        try {
          await deleteDoc(doc(db, 'inventory', productId));
          showToast(`Deleted ${productName}`);
        } catch (error) {
          showToast("Error deleting product", true);
        }
        setConfirmModal(null);
      }
    });
  };

  if (!user) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-surface p-4 relative overflow-hidden font-sans">
        {/* Subtle Background Decor */}
        <div className="absolute top-[-20%] left-[-10%] w-[60%] h-[60%] bg-primary/5 rounded-full blur-[120px] pointer-events-none" />
        <div className="absolute bottom-[-10%] right-[-10%] w-[50%] h-[50%] bg-accent/5 rounded-full blur-[120px] pointer-events-none" />
        
        <motion.div 
          initial={{ opacity: 0, y: 20 }}
          animate={{ opacity: 1, y: 0 }}
          transition={{ duration: 0.6, ease: [0.16, 1, 0.3, 1] }}
          className="relative z-10 w-full max-w-[440px]"
        >
          <div className="bg-white/80 backdrop-blur-xl rounded-xl p-6 md:p-8 border border-slate-200 shadow-[0_8px_30px_rgb(0,0,0,0.04)] text-center">
            <motion.div 
              initial={{ scale: 0.95 }}
              animate={{ scale: 1 }}
              className="mb-10"
            >
              <div className="w-20 h-20 bg-white rounded-md flex items-center justify-center mx-auto mb-6 shadow-subtle border border-slate-100 p-2">
                <img src={NEU_LOGO_URL} alt="NEU Logo" className="w-full h-full object-contain" />
              </div>
              
              <h1 className="text-3xl font-extrabold tracking-tight text-slate-900 mb-1">
                NEUnifits
              </h1>
              <p className="text-slate-500 text-[10px] font-black tracking-[0.2em] uppercase">
                School Uniform Portal
              </p>
            </motion.div>

            <motion.button
              onClick={handleGoogleAuth}
              disabled={isLoading}
              whileTap={{ scale: 0.98, opacity: 0.9 }}
              transition={{ duration: 0.15 }}
              className="w-full bg-white text-slate-900 font-bold py-4 rounded-lg flex items-center justify-center gap-3 border border-slate-200 hover:border-primary hover:bg-slate-50 transition-all mb-4 shadow-subtle active:scale-[0.98]"
            >
              <img src="https://www.gstatic.com/firebasejs/ui/2.0.0/images/auth/google.svg" className="w-5 h-5" alt="Google" />
              Sign in with Google
            </motion.button>

            <AnimatePresence>
              {loginError && (
                <motion.div 
                  initial={{ opacity: 0, y: 10 }}
                  animate={{ opacity: 1, y: 0 }}
                  exit={{ opacity: 0, y: -10 }}
                  className="mt-6 bg-red-50 text-red-600 p-4 rounded-lg text-xs font-bold border border-red-100 flex items-center gap-3"
                >
                  <AlertCircle size={16} className="shrink-0" />
                  <span>{loginError}</span>
                </motion.div>
              )}
            </AnimatePresence>
          </div>
          
          <motion.p 
            initial={{ opacity: 0 }}
            animate={{ opacity: 1 }}
            transition={{ delay: 0.6 }}
            className="mt-8 text-center text-slate-400 text-[10px] font-bold uppercase tracking-[0.2em]"
          >
            &copy; 2026 NEUnifits &bull; New Era University
          </motion.p>
        </motion.div>
      </div>
    );
  }

  return (
    <div className="flex min-h-screen bg-surface">
      {/* Mobile Drawer */}
      <AnimatePresence>
        {isMobileMenuOpen && (
          <>
            <motion.div
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              onClick={() => setIsMobileMenuOpen(false)}
              className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm z-[60] md:hidden"
            />
            <motion.aside
              initial={{ x: '-100%' }}
              animate={{ x: 0 }}
              exit={{ x: '-100%' }}
              transition={{ type: 'spring', damping: 25, stiffness: 200 }}
              className="fixed inset-y-0 left-0 w-72 bg-primary text-white p-6 flex flex-col z-[70] md:hidden shadow-2xl"
            >
              <div className="flex items-center justify-between mb-8">
                <div className="flex items-center gap-3">
                  <div className="w-10 h-10 bg-white rounded-xl flex items-center justify-center p-2 shrink-0">
                    <img src={NEU_LOGO_URL} alt="NEU Logo" className="w-full h-full object-contain" />
                  </div>
                  <h1 className="text-lg font-black tracking-tighter uppercase">NEU<span className="text-accent">nifits</span></h1>
                </div>
                <button onClick={() => setIsMobileMenuOpen(false)} className="p-2 hover:bg-white/10 rounded-lg transition-all text-white/60 hover:text-white">
                  <X size={24} />
                </button>
              </div>

              <nav className="flex-1 space-y-2">
                {user.role !== 'student' && (
                  <SidebarNavItem 
                    icon={<LayoutDashboard size={20} />} 
                    label="Dashboard" 
                    active={activeTab === 'dashboard'} 
                    onClick={() => { setActiveTab('dashboard'); setIsMobileMenuOpen(false); }}
                    isCollapsed={false}
                  />
                )}
                <SidebarNavItem 
                  icon={<Boxes size={20} />} 
                  label={user.role === 'student' ? "Shop" : "Inventory"} 
                  active={activeTab === 'inventory'} 
                  onClick={() => { setActiveTab('inventory'); setIsMobileMenuOpen(false); }}
                  isCollapsed={false}
                />
                <SidebarNavItem 
                  icon={<ShoppingCart size={20} />} 
                  label="Orders" 
                  active={activeTab === 'orders'} 
                  onClick={() => { setActiveTab('orders'); setIsMobileMenuOpen(false); }}
                  isCollapsed={false}
                />
                {(user.role === 'superadmin' || user.role === 'admin') && (
                  <SidebarNavItem 
                    icon={<Settings size={20} />} 
                    label="Settings" 
                    active={activeTab === 'settings'} 
                    onClick={() => { setActiveTab('settings'); setIsMobileMenuOpen(false); }}
                    isCollapsed={false}
                  />
                )}
              </nav>

              <div className="mt-auto pt-6 border-t border-white/5">
                <div className="flex items-center gap-3 mb-6 p-4 bg-white/5 rounded-2xl">
                  <div className="w-10 h-10 rounded-xl bg-accent/20 flex items-center justify-center border border-accent/20">
                    <UserCircle size={20} className="text-accent" />
                  </div>
                  <div className="flex-1 min-w-0">
                    <p className="text-xs font-black truncate">{user.displayName || user.email}</p>
                    <p className="text-[10px] text-white/40 uppercase font-black tracking-widest">{user.role}</p>
                  </div>
                </div>
                <button 
                  onClick={handleLogout}
                  className="w-full flex items-center gap-3 p-4 text-red-400 hover:text-red-300 hover:bg-red-500/10 rounded-2xl transition-all font-black text-xs uppercase tracking-widest"
                >
                  <LogOut size={18} />
                  Logout Account
                </button>
              </div>
            </motion.aside>
          </>
        )}
      </AnimatePresence>

      {/* Sidebar - Hidden on mobile, shown on md and up */}
      <aside className={cn(
        "hidden md:flex bg-primary text-white p-4 flex-col sticky top-0 h-screen overflow-y-auto transition-all duration-300 z-50",
        isSidebarCollapsed ? "w-16" : "w-60"
      )}>
        <div className={cn("flex items-center gap-2 mb-4", isSidebarCollapsed && "justify-center")}>
          <div className="w-8 h-8 bg-white rounded-md flex items-center justify-center p-1 shrink-0 border border-white/20">
            <img src={NEU_LOGO_URL} alt="NEU Logo" className="w-full h-full object-contain" />
          </div>
          {!isSidebarCollapsed && (
            <h1 className="text-sm font-black tracking-tight text-white uppercase">NEU<span className="text-accent">nifits</span></h1>
          )}
        </div>

        <nav className="flex-1 space-y-1">
          {user.role !== 'student' && (
            <SidebarNavItem 
              icon={<LayoutDashboard size={18} />} 
              label="Dashboard" 
              active={activeTab === 'dashboard'} 
              onClick={() => setActiveTab('dashboard')}
              isCollapsed={isSidebarCollapsed}
            />
          )}
          <SidebarNavItem 
            icon={<Boxes size={18} />} 
            label={user.role === 'student' ? "Shop" : "Inventory"} 
            active={activeTab === 'inventory'} 
            onClick={() => setActiveTab('inventory')}
            isCollapsed={isSidebarCollapsed}
          />
          <SidebarNavItem 
            icon={<ShoppingCart size={18} />} 
            label="Orders" 
            active={activeTab === 'orders'} 
            onClick={() => setActiveTab('orders')}
            isCollapsed={isSidebarCollapsed}
          />
          {(user.role === 'superadmin' || user.role === 'admin') && (
            <SidebarNavItem 
              icon={<Settings size={18} />} 
              label="Settings" 
              active={activeTab === 'settings'} 
              onClick={() => setActiveTab('settings')}
              isCollapsed={isSidebarCollapsed}
            />
          )}
        </nav>
      </aside>      {/* Main Content */}
      <main className="flex-1 overflow-y-auto bg-surface flex flex-col no-scrollbar">
        {/* Top Header Section */}
        <header className="bg-primary md:bg-white border-b border-primary-hover md:border-slate-100 px-4 md:px-6 h-16 sticky top-0 z-40 flex items-center justify-between shrink-0 shadow-sm transition-all">
          <div className="flex items-center gap-3 flex-1">
             <button 
               onClick={() => setIsMobileMenuOpen(true)}
               className="p-2.5 text-blue-100/60 hover:text-white md:text-slate-400 md:hover:text-slate-900 rounded-xl transition-all hover:bg-white/5 md:hover:bg-slate-50 md:hidden"
             >
               <Menu size={20} />
             </button>
             
             <button 
               onClick={() => setIsSidebarCollapsed(!isSidebarCollapsed)}
               className="hidden md:flex p-2.5 text-slate-400 hover:text-slate-900 rounded-xl transition-all hover:bg-slate-50"
             >
               <Menu size={20} />
             </button>
             
             <div className="md:hidden flex-1">
                <span className="text-base font-black text-white tracking-widest uppercase flex items-center gap-2">
                  <div className="w-7 h-7 bg-white/10 rounded-lg flex items-center justify-center border border-white/10">
                    <University size={14} className="text-accent" />
                  </div>
                  NEUnifits
                </span>
             </div>
             <div className="relative w-full max-w-xs group hidden md:block">
              <Search className="absolute left-0 top-1/2 -translate-y-1/2 text-slate-300" size={14} />
              <input 
                type="text" 
                placeholder="Search catalog..." 
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                className="w-full bg-transparent border-b border-slate-200 py-2 pl-6 pr-3 text-[11px] focus:border-accent outline-none transition-all font-bold tracking-tight text-slate-600"
              />
            </div>
          </div>
          
          <div className="flex items-center gap-2 md:gap-4">
            <div className="relative" ref={notificationsRef}>
              <button
                onClick={() => {
                  setShowNotifications(!showNotifications);
                  setIsProfileOpen(false);
                }}
                className="p-2 text-blue-100/60 hover:text-white md:text-slate-400 md:hover:text-slate-900 md:hover:bg-slate-50 rounded-xl transition-all relative"
              >
                <Bell size={18} />
                {notifications.filter(n => !n.read).length > 0 && (
                  <span className="absolute top-2.5 right-2.5 w-1.5 h-1.5 bg-accent rounded-full border-2 border-[#083344] md:border-white" />
                )}
              </button>

              <AnimatePresence>
                {showNotifications && (
                  <motion.div
                    initial={{ opacity: 0, y: 5, scale: 0.98 }}
                    animate={{ opacity: 1, y: 0, scale: 1 }}
                    exit={{ opacity: 0, y: 5, scale: 0.98 }}
                    className="absolute right-0 mt-2 w-72 bg-white rounded-lg shadow-modal border border-slate-200 z-50 overflow-hidden"
                  >
                    <div className="p-3 border-b border-slate-200 flex items-center justify-between bg-slate-50/50">
                      <h3 className="text-xs font-bold text-slate-900">Notifications</h3>
                      <button 
                        onClick={async () => {
                          try {
                            for (const n of notifications.filter(n => !n.read)) {
                              await setDoc(doc(db, 'notifications', n.id), { read: true }, { merge: true });
                            }
                          } catch (error) {
                            handleFirestoreError(error, OperationType.UPDATE, 'notifications');
                          }
                        }}
                        className="text-[9px] text-primary hover:text-primary-hover font-bold uppercase"
                      >
                        Mark Read
                      </button>
                    </div>
                    <div className="max-h-[300px] overflow-y-auto no-scrollbar">
                      {notifications.length === 0 ? (
                        <div className="p-8 text-center text-slate-400">
                          <p className="text-[10px] uppercase font-bold tracking-widest">No alerts</p>
                        </div>
                      ) : (
                        notifications.map(notif => (
                          <div 
                            key={notif.id} 
                            className={`p-3 border-b border-slate-50 hover:bg-slate-100 transition-colors cursor-pointer relative ${!notif.read ? 'bg-primary/5' : ''}`}
                            onClick={async () => {
                              if (!notif.read) {
                                try {
                                  await setDoc(doc(db, 'notifications', notif.id), { read: true }, { merge: true });
                                } catch (error) {
                                  handleFirestoreError(error, OperationType.UPDATE, `notifications/${notif.id}`);
                                }
                              }
                            }}
                          >
                            <div className="flex gap-3">
                              <div className="flex-1 min-w-0">
                                <h4 className="text-[11px] font-bold text-slate-900">{notif.title}</h4>
                                <p className="text-[10px] text-slate-500 mt-0.5 line-clamp-1">{notif.message}</p>
                              </div>
                            </div>
                          </div>
                        ))
                      )}
                    </div>
                  </motion.div>
                )}
              </AnimatePresence>
            </div>

            <div className="w-[1px] h-4 bg-slate-100 mx-1" />
            
            <div className="relative" ref={profileRef}>
              <button 
                onClick={() => {
                  setIsProfileOpen(!isProfileOpen);
                  setShowNotifications(false);
                }}
                className="flex items-center gap-1 p-1 md:bg-slate-50 md:border md:border-slate-100 rounded-2xl md:pl-1 md:pr-4 hover:border-slate-200 transition-all group"
              >
                <div className="w-8 h-8 rounded-xl bg-white/10 md:bg-white flex items-center justify-center text-white md:text-slate-600 text-[10px] font-bold overflow-hidden border border-white/5 md:border-slate-200">
                  {user.picture ? <img src={user.picture} alt={user.name} className="w-full h-full object-cover" /> : user.name.charAt(0)}
                </div>
                <div className="hidden sm:flex flex-col items-start gap-0.5 ml-1">
                  <span className="text-[11px] font-black text-white md:text-slate-900 tracking-tight">{user.name}</span>
                  <span className="text-[8px] text-accent font-black uppercase tracking-widest">{user.role}</span>
                </div>
                <ChevronRight size={14} className={cn("text-blue-100/40 md:text-slate-300 transition-transform ml-1", isProfileOpen && "rotate-90")} />
              </button>

              <AnimatePresence>
                {isProfileOpen && (
                  <motion.div
                    initial={{ opacity: 0, y: 5, scale: 0.98 }}
                    animate={{ opacity: 1, y: 0, scale: 1 }}
                    exit={{ opacity: 0, y: 5, scale: 0.98 }}
                    className="absolute right-0 mt-2 w-48 bg-white rounded-lg shadow-modal border border-slate-200 z-50 overflow-hidden p-1"
                  >
                    <div className="p-3 border-b border-slate-200 mb-1">
                      <p className="text-xs font-bold text-slate-800 truncate">{user.name}</p>
                      <p className="text-[9px] text-slate-500 truncate">{user.email}</p>
                    </div>
                    <button 
                      onClick={handleLogout}
                      className="w-full flex items-center gap-2.5 p-2.5 rounded-lg text-red-500 hover:bg-red-50 transition-all font-black text-[10px] uppercase tracking-widest"
                    >
                      <LogOut size={14} /> Logout
                    </button>
                  </motion.div>
                )}
              </AnimatePresence>
            </div>
          </div>
        </header>

        <div className="flex-1 p-4 md:p-6 overflow-y-auto no-scrollbar">

        {/* Category Navigation for Inventory (Students Only) */}
        {activeTab === 'inventory' && user.role === 'student' && (
          <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4 mb-6">
            <div className="flex gap-2.5 overflow-x-auto pb-4 md:pb-0 no-scrollbar w-full md:w-auto">
              {(['college', 'highschool', 'accessories'] as const).map((cat) => (
                <motion.button
                  key={cat}
                  onClick={() => setActiveCategory(cat)}
                  whileTap={{ scale: 0.97 }}
                  className={cn(
                    "px-6 py-3.5 md:py-2.5 rounded-2xl md:rounded-xl text-[11px] md:text-[10px] font-black uppercase tracking-widest transition-all border flex items-center gap-2 whitespace-nowrap min-w-[120px] md:min-w-0 justify-center shadow-subtle",
                    activeCategory === cat
                      ? "bg-primary text-white border-primary shadow-lg shadow-primary/20"
                      : "bg-white text-slate-500 border-slate-200 hover:border-accent/30 hover:bg-slate-50"
                  )}
                >
                  {cat === 'college' ? <School size={16} /> : cat === 'highschool' ? <Backpack size={16} /> : <Box size={16} />}
                  {cat.charAt(0).toUpperCase() + cat.slice(1)}
                </motion.button>
              ))}
            </div>
            
            <motion.button 
              onClick={() => setIsCartOpen(true)}
              whileTap={{ scale: 0.97 }}
              transition={{ duration: 0.15 }}
              className="hidden md:flex bg-primary text-white px-4 py-2 rounded-lg font-black text-[10px] uppercase tracking-widest items-center gap-2 hover:bg-primary-hover transition-all shadow-subtle"
            >
              <ShoppingCart size={14} />
              Bag ({cart.reduce((sum, i) => sum + i.quantity, 0)})
            </motion.button>
          </div>
        )}

        {/* Student Welcome Banner (Simplified) */}
        {user.role === 'student' && activeTab === 'inventory' && (
          <div className="bg-primary rounded-xl p-4 mb-4 text-white relative overflow-hidden shadow-lg shadow-primary/10">
            <div className="relative z-10">
              <h3 className="text-xl font-black mb-1">Student <span className="text-accent">Portal</span></h3>
              <p className="text-slate-300 text-[11px] max-w-md">Check uniform availability. Purchase items at the campus store.</p>
            </div>
            <University className="absolute right-4 top-1/2 -translate-y-1/2 w-16 h-16 text-white/5" />
          </div>
        )}

        {/* Admin Tools (Simplified) */}
        {(user.role === 'superadmin' || user.role === 'admin') && activeTab === 'inventory' && (
          <div className="bg-white rounded-lg p-3 mb-4 border border-slate-200 shadow-subtle flex flex-col md:flex-row justify-between items-start md:items-center gap-4">
            <div className="items-center gap-3 hidden md:flex">
              <div className="bg-primary w-8 h-8 rounded flex items-center justify-center text-white">
                <Boxes size={16} />
              </div>
              <h3 className="text-xs font-black text-primary uppercase tracking-widest">Inventory Logistics</h3>
            </div>

            <div className="flex flex-wrap items-center gap-2 w-full md:w-auto">
              <div className="flex items-center gap-2 bg-slate-50 p-1 rounded-md border border-slate-100">
                <div className="flex bg-white border border-slate-200 rounded p-0.5">
                  {(['append', 'overwrite'] as const).map(m => (
                    <button
                      key={m}
                      onClick={() => setCsvMode(m)}
                      className={cn(
                        "px-3 py-1 rounded text-[9px] font-black uppercase tracking-wider transition-all",
                        csvMode === m ? "bg-primary text-white" : "text-slate-400"
                      )}
                    >
                      {m}
                    </button>
                  ))}
                </div>
                <label className="bg-white border border-slate-200 px-3 py-1.5 rounded font-black text-[9px] uppercase tracking-widest cursor-pointer hover:bg-slate-50 flex items-center gap-2 text-slate-600">
                  <FileSpreadsheet size={12} className="text-green-600" /> Upload
                  <input type="file" className="hidden" accept=".xlsx, .xls" onChange={handleExcelUpload} />
                </label>
              </div>

              <div className="flex items-center gap-2">
                <button 
                  onClick={handleDownloadInventory}
                  className="bg-white border border-slate-200 px-3 py-1.5 rounded font-black text-[9px] uppercase tracking-widest hover:bg-slate-50 flex items-center gap-2 text-slate-600 shadow-sm"
                >
                  <Download size={12} className="text-blue-600" /> Export
                </button>
                <button 
                  onClick={handleDownloadTemplate}
                  className="bg-white border border-slate-200 px-3 py-1.5 rounded font-black text-[9px] uppercase tracking-widest hover:bg-slate-50 flex items-center gap-2 text-slate-600 shadow-sm"
                >
                  <FileText size={12} className="text-amber-600" /> Template
                </button>
              </div>
            </div>
          </div>
        )}

        {(user.role === 'superadmin' || user.role === 'admin') && activeTab === 'inventory' && (
          <div className="hidden md:flex items-center gap-2 mb-4">
            <motion.button 
              onClick={() => setEditingProduct({ 
                category: 'college', 
                name: 'New Product', 
                product: { name: '', category: 'college', sizes: {}, prices: {}, imageUrl: '', hidden: false } 
              })}
              whileTap={{ scale: 0.97 }}
              transition={{ duration: 0.15 }}
              className="bg-primary text-white px-3 py-1.5 rounded font-black text-[9px] uppercase tracking-widest hover:bg-primary-hover transition-all shadow-subtle flex items-center gap-2"
            >
              <Plus size={14} /> Add Product
            </motion.button>

            <div className="relative">
              <button 
                onClick={() => setIsInventoryMenuOpen(!isInventoryMenuOpen)}
                className={cn(
                  "p-2 bg-white border border-slate-200 rounded-lg transition-all shadow-sm",
                  isInventoryMenuOpen ? "border-primary bg-slate-50" : "hover:bg-slate-50"
                )}
              >
                <MoreVertical size={16} className={isInventoryMenuOpen ? "text-primary" : "text-slate-500"} />
              </button>
              <AnimatePresence>
                {isInventoryMenuOpen && (
                  <>
                    <div className="fixed inset-0 z-[90]" onClick={() => setIsInventoryMenuOpen(false)} />
                    <motion.div 
                      initial={{ opacity: 0, y: 10, scale: 0.95 }}
                      animate={{ opacity: 1, y: 0, scale: 1 }}
                      exit={{ opacity: 0, y: 10, scale: 0.95 }}
                      className="absolute right-0 top-full mt-2 w-56 bg-white rounded-lg shadow-modal border border-slate-200 py-2 z-[100] overflow-hidden"
                    >
                      <div className="px-4 py-2 border-b border-slate-50 mb-1">
                        <span className="text-[10px] font-black text-slate-400 uppercase tracking-widest">Maintenance</span>
                      </div>
                      <button 
                        onClick={() => {
                          handleCleanDuplicates();
                          setIsInventoryMenuOpen(false);
                        }}
                        className="w-full px-4 py-2 text-left text-[11px] font-bold text-slate-600 hover:bg-slate-50 flex items-center gap-3 transition-colors"
                      >
                        <RotateCcw size={14} className="text-purple-500" /> Clean Duplicates
                      </button>
                      {user.role === 'superadmin' && (
                        <>
                          <div className="h-px bg-slate-100 my-1 mx-2" />
                          <button 
                            onClick={() => {
                              handleReset();
                              setIsInventoryMenuOpen(false);
                            }}
                            className="w-full px-4 py-2 text-left text-[11px] font-bold text-amber-600 hover:bg-amber-50 flex items-center gap-3 transition-colors"
                          >
                            <RotateCcw size={14} /> Reset to Default
                          </button>
                          <button 
                            onClick={() => {
                              handleDeleteAllInventory();
                              setIsInventoryMenuOpen(false);
                            }}
                            className="w-full px-4 py-2 text-left text-[11px] font-bold text-red-600 hover:bg-red-50 flex items-center gap-3 transition-colors"
                          >
                            <Trash2 size={14} /> Delete All Inventory
                          </button>
                        </>
                      )}
                    </motion.div>
                  </>
                )}
              </AnimatePresence>
            </div>
          </div>
        )}

        {/* Settings Tab */}
        {activeTab === 'settings' && (user.role === 'superadmin' || user.role === 'admin') && (
          <motion.div 
            initial={{ opacity: 0, y: 20 }}
            animate={{ opacity: 1, y: 0 }}
            className="space-y-5 pb-24 md:pb-0"
          >
            {user.role === 'superadmin' && (
              <div className="bg-white rounded-xl p-6 shadow-sm border border-slate-200">
              <div className="flex items-center gap-4 mb-4">
                <div className="w-12 h-12 bg-primary/10 rounded-md flex items-center justify-center text-primary shadow-subtle">
                  <UserPlus size={24} />
                </div>
                <div>
                  <h3 className="text-xl font-bold text-slate-800">Add New Administrator</h3>
                  <p className="text-sm text-slate-500">Grant administrative access to specific emails</p>
                </div>
              </div>

              <form onSubmit={handleAddAdmin} className="flex flex-col md:flex-row gap-4">
                <div className="flex-1 relative">
                  <Mail className="absolute left-4 top-1/2 -translate-y-1/2 text-slate-400" size={18} />
                  <input 
                    type="email" 
                    placeholder="Enter email address"
                    className="w-full pl-12 pr-4 py-3.5 bg-transparent border-b border-slate-300 rounded-none text-sm focus:outline-none focus:border-primary transition-all font-medium"
                    value={newAdminEmail}
                    onChange={(e) => setNewAdminEmail(e.target.value)}
                    required
                  />
                </div>
                <select 
                  className="px-6 py-3.5 bg-transparent border-b border-slate-300 rounded-none text-sm font-bold text-slate-700 focus:outline-none focus:border-primary transition-all"
                  value={newAdminRole}
                  onChange={(e) => setNewAdminRole(e.target.value as 'admin' | 'superadmin')}
                >
                  <option value="admin">Administrator</option>
                  <option value="superadmin">Super Administrator</option>
                </select>
                <button 
                  type="submit"
                  className="bg-primary text-white px-8 py-3.5 rounded-lg font-bold text-sm hover:bg-primary-hover transition-all shadow-subtle flex items-center justify-center gap-2"
                >
                  <Plus size={18} /> Add User
                </button>
              </form>
            </div>
            )}

            <div className="space-y-5">
              {/* Admins Table */}
              {user.role === 'superadmin' && (
                <div className="bg-white rounded-xl overflow-hidden shadow-sm border border-slate-200">
                <div className="p-4 border-b border-slate-100 flex justify-between items-center bg-slate-50/50">
                  <div>
                    <h3 className="text-xl font-bold text-slate-800">Administrators</h3>
                    <p className="text-xs text-slate-500 mt-1">Manage system administrators and their roles</p>
                  </div>
                  <div className="flex items-center gap-4">
                    <div className="text-[10px] font-black text-slate-400 uppercase tracking-widest bg-white px-3 py-1 rounded-full border border-slate-100">
                      {managedUsers.filter(u => u.role !== 'student').length} Admins
                    </div>
                    <button 
                      onClick={() => {
                        const admins = managedUsers.filter(u => u.role !== 'student');
                        const ws = XLSX.utils.json_to_sheet(admins);
                        const wb = XLSX.utils.book_new();
                        XLSX.utils.book_append_sheet(wb, ws, "Admins");
                        XLSX.writeFile(wb, "NEUnifits_Admins.xlsx");
                      }}
                      className="p-2 text-blue-600 hover:bg-blue-50 rounded-lg transition-all"
                      title="Export Admins"
                    >
                      <Download size={18} />
                    </button>
                  </div>
                </div>
                <div className="overflow-x-auto">
                  <table className="w-full text-left">
                    <thead>
                      <tr className="bg-slate-50/50">
                        <th className="px-6 py-2.5 text-[10px] font-bold text-slate-400 uppercase tracking-label">Admin Email</th>
                        <th className="px-6 py-2.5 text-[10px] font-bold text-slate-400 uppercase tracking-label">Role</th>
                        <th className="px-6 py-2.5 text-[10px] font-bold text-slate-400 uppercase tracking-label">Status</th>
                        <th className="px-6 py-2.5 text-[10px] font-bold text-slate-400 uppercase tracking-label text-right">Actions</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-50">
                      {managedUsers.filter(u => u.role !== 'student').map((mUser) => (
                        <tr key={mUser.email} className="hover:bg-slate-50/30 transition-colors">
                          <td className="px-6 py-2.5">
                            <div className="flex items-center gap-3">
                              <div className="w-8 h-8 bg-blue-100 text-blue-600 rounded-md flex items-center justify-center font-bold text-xs">
                                {mUser.email.charAt(0).toUpperCase()}
                              </div>
                              <span className="font-bold text-slate-700 text-sm">{mUser.email}</span>
                            </div>
                          </td>
                          <td className="px-6 py-2.5">
                            <span className={cn(
                              "px-3 py-1 rounded-full text-[10px] font-bold uppercase tracking-label",
                              mUser.role === 'superadmin' ? "bg-purple-100 text-purple-600" : "bg-blue-100 text-blue-600"
                            )}>
                              {mUser.role}
                            </span>
                          </td>
                          <td className="px-6 py-2.5">
                            <div className="flex items-center gap-2">
                              <div className={cn("w-2 h-2 rounded-full", mUser.blocked ? "bg-red-500" : "bg-green-500")} />
                              <span className={cn("text-xs font-bold", mUser.blocked ? "text-red-500" : "text-green-500")}>
                                {mUser.blocked ? 'Blocked' : 'Active'}
                              </span>
                            </div>
                          </td>
                          <td className="px-6 py-2.5 text-right">
                            <div className="flex justify-end gap-2">
                              <button 
                                onClick={() => handleBlockUser(mUser.email, mUser.blocked)}
                                className={cn(
                                  "p-2 rounded-lg transition-all",
                                  mUser.blocked ? "bg-green-50 text-green-500 hover:bg-green-100" : "bg-amber-50 text-amber-500 hover:bg-amber-100"
                                )}
                                title={mUser.blocked ? "Unblock User" : "Block User"}
                              >
                                {mUser.blocked ? <Check size={16} /> : <Ban size={16} />}
                              </button>
                              <button 
                                onClick={() => handleDeleteUser(mUser.email)}
                                className="p-2 bg-red-50 text-red-500 rounded-lg hover:bg-red-100 transition-all"
                                title="Delete User"
                              >
                                <Trash2 size={16} />
                              </button>
                            </div>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
              )}

              {/* Registered Students Table */}
              <div className="bg-white rounded-xl overflow-hidden shadow-sm border border-slate-200">
                <div className="p-4 border-b border-slate-100 flex justify-between items-center bg-slate-50/50">
                  <div>
                    <h3 className="text-xl font-bold text-slate-800">Registered Students</h3>
                    <p className="text-xs text-slate-500 mt-1">View all students registered in the system</p>
                  </div>
                  <div className="flex items-center gap-4">
                    <div className="text-[10px] font-black text-slate-400 uppercase tracking-label bg-white px-3 py-1 rounded-full border border-slate-100">
                      {allUsers.filter(u => u.role === 'student').length} Students
                    </div>
                    <button 
                      onClick={() => {
                        const students = allUsers.filter(u => u.role === 'student');
                        const ws = XLSX.utils.json_to_sheet(students);
                        const wb = XLSX.utils.book_new();
                        XLSX.utils.book_append_sheet(wb, ws, "Students");
                        XLSX.writeFile(wb, "NEUnifits_Students.xlsx");
                      }}
                      className="p-2 text-blue-600 hover:bg-blue-50 rounded-lg transition-all"
                      title="Export Students"
                    >
                      <Download size={18} />
                    </button>
                  </div>
                </div>
                <div className="overflow-x-auto">
                  <table className="w-full text-left">
                    <thead>
                      <tr className="bg-slate-50/50">
                        <th className="px-6 py-2.5 text-[10px] font-bold text-slate-400 uppercase tracking-label">Student Name</th>
                        <th className="px-6 py-2.5 text-[10px] font-bold text-slate-400 uppercase tracking-label">Email</th>
                        <th className="px-6 py-2.5 text-[10px] font-bold text-slate-400 uppercase tracking-label">Status</th>
                        {user.role === 'superadmin' && (
                          <th className="px-6 py-2.5 text-[10px] font-bold text-slate-400 uppercase tracking-label text-right">Actions</th>
                        )}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-50 text-[13px]">
                      {allUsers.filter(u => u.role === 'student').length === 0 ? (
                        <tr>
                          <td colSpan={user.role === 'superadmin' ? 4 : 3} className="px-6 py-8 text-center text-slate-400 font-medium italic">
                            No registered students found
                          </td>
                        </tr>
                      ) : (
                        allUsers.filter(u => u.role === 'student').map((sUser) => (
                          <tr key={sUser.email} className="hover:bg-slate-50/30 transition-colors">
                            <td className="px-6 py-2.5">
                              <div className="flex items-center gap-3">
                                <div className="w-8 h-8 bg-slate-100 text-slate-600 rounded-xl flex items-center justify-center font-bold text-xs overflow-hidden">
                                  {sUser.picture ? (
                                    <img src={sUser.picture} alt="" className="w-full h-full object-cover" referrerPolicy="no-referrer" />
                                  ) : (
                                    sUser.name.charAt(0).toUpperCase()
                                  )}
                                </div>
                                <span className="font-bold text-slate-700 text-sm">{sUser.name}</span>
                              </div>
                            </td>
                            <td className="px-6 py-2.5">
                              <span className="text-slate-500 text-sm">{sUser.email}</span>
                            </td>
                            <td className="px-6 py-2.5">
                              <div className="flex items-center gap-2">
                                <div className={cn("w-2 h-2 rounded-full", sUser.blocked ? "bg-red-500" : "bg-green-500")} />
                                <span className={cn("text-xs font-bold", sUser.blocked ? "text-red-500" : "text-green-500")}>
                                  {sUser.blocked ? 'Blocked' : 'Active'}
                                </span>
                              </div>
                            </td>
                            {user.role === 'superadmin' && (
                              <td className="px-6 py-2.5 text-right">
                                <div className="flex justify-end gap-2">
                                  <button 
                                    onClick={() => handleBlockUser(sUser.email, sUser.blocked || false)}
                                    className={cn(
                                      "p-2 rounded-xl transition-all",
                                      sUser.blocked ? "bg-green-50 text-green-500 hover:bg-green-100" : "bg-amber-50 text-amber-500 hover:bg-amber-100"
                                    )}
                                    title={sUser.blocked ? "Unblock Student" : "Block Student"}
                                  >
                                    {sUser.blocked ? <Check size={16} /> : <Ban size={16} />}
                                  </button>
                                </div>
                              </td>
                            )}
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          </motion.div>
        )}
        <AnimatePresence>
          {isCartOpen && (
            <>
              <motion.div 
                initial={{ opacity: 0 }}
                animate={{ opacity: 1 }}
                exit={{ opacity: 0 }}
                onClick={() => setIsCartOpen(false)}
                className="fixed inset-0 bg-black/60 backdrop-blur-sm z-[100]"
              />
              <motion.div 
                initial={{ x: '100%' }}
                animate={{ x: 0 }}
                exit={{ x: '100%' }}
                transition={{ type: 'spring', damping: 25, stiffness: 200 }}
                className="fixed top-0 right-0 h-full w-full max-w-md bg-white shadow-modal z-[101] flex flex-col"
              >
                <div className="p-4 border-b border-slate-200 flex justify-between items-center bg-slate-50/50">
                  <div className="flex items-center gap-3">
                    <div className="w-8 h-8 bg-primary rounded-md flex items-center justify-center text-white shadow-subtle">
                      <ShoppingCart size={16} />
                    </div>
                    <h3 className="text-lg font-black text-slate-800">Your Cart</h3>
                  </div>
                  <button 
                    onClick={() => setIsCartOpen(false)}
                    className="p-1 hover:bg-slate-200 rounded-lg transition-colors text-slate-400 hover:text-slate-600"
                  >
                    <XCircle size={20} />
                  </button>
                </div>

                <div className="flex-1 overflow-y-auto p-4 space-y-3">
                  {cart.length === 0 ? (
                    <div className="h-full flex flex-col items-center justify-center text-slate-400 space-y-4">
                      <div className="w-20 h-20 bg-slate-50 rounded-full flex items-center justify-center">
                        <ShoppingCart size={40} className="text-slate-200" strokeWidth={1.5} />
                      </div>
                      <p className="font-bold text-sm">Your bag is empty</p>
                      <button 
                        onClick={() => setIsCartOpen(false)}
                        className="bg-primary/5 text-primary px-6 py-2.5 rounded-xl text-[10px] font-black uppercase tracking-widest"
                      >
                        Browse Uniforms
                      </button>
                    </div>
                  ) : (
                    cart.map((item, idx) => (
                      <div key={idx} className="bg-white rounded-[20px] p-4 border border-slate-100 flex gap-4 group transition-all shadow-subtle">
                        <div className="w-16 h-16 bg-slate-50 rounded-xl flex items-center justify-center shrink-0 border border-slate-50 overflow-hidden">
                           <Shirt size={24} className="text-slate-200" />
                        </div>
                        <div className="flex-1 min-w-0">
                          <div className="flex justify-between items-start">
                             <h4 className="font-black text-slate-800 text-sm tracking-tight truncate">{item.productName}</h4>
                             <button 
                               onClick={() => removeFromCart(idx)}
                               className="p-1 text-slate-300 hover:text-red-500 transition-colors"
                             >
                               <X size={16} />
                             </button>
                          </div>
                          <div className="flex items-center gap-2 mt-1">
                            <span className="text-[9px] font-black uppercase tracking-wider text-primary bg-primary/5 px-2 py-0.5 rounded-lg border border-primary/10">Size {item.size}</span>
                            <span className="text-[9px] font-bold text-slate-400 uppercase tracking-widest">{item.category}</span>
                          </div>
                          <div className="mt-3 flex items-center justify-between">
                            <div className="text-sm font-black text-slate-900">
                               ₱{item.price}
                            </div>
                            
                            <div className="flex items-center bg-slate-50 rounded-xl p-0.5 border border-slate-100">
                              <button 
                                onClick={() => updateCartQuantity(idx, -1)}
                                className="w-8 h-8 rounded-lg flex items-center justify-center text-slate-400 hover:text-primary transition-all active:scale-90"
                              >
                                <Minus size={14} strokeWidth={3} />
                              </button>
                              <span className="w-8 text-center text-xs font-black text-slate-700">{item.quantity}</span>
                              <button 
                                onClick={() => updateCartQuantity(idx, 1)}
                                className="w-8 h-8 rounded-lg flex items-center justify-center text-slate-400 hover:text-primary transition-all active:scale-90"
                              >
                                <Plus size={14} strokeWidth={3} />
                              </button>
                            </div>
                          </div>
                        </div>
                      </div>
                    ))
                  )}
                </div>

                <div className="p-6 border-t border-slate-200 bg-slate-50/50 space-y-4">
                  <div className="flex justify-between items-center px-1">
                    <span className="text-slate-400 font-black uppercase tracking-widest text-[9px]">Summary</span>
                    <span className="text-[10px] font-bold text-slate-400">{cart.length} items</span>
                  </div>
                  <div className="flex justify-between items-center">
                    <span className="text-slate-500 font-bold uppercase tracking-label text-xs">Total</span>
                    <span className="text-2xl font-semibold text-slate-900 tracking-tighter">₱{cart.reduce((sum, i) => sum + (i.price * i.quantity), 0)}</span>
                  </div>
                  <motion.button 
                    onClick={handlePlaceOrder}
                    disabled={cart.length === 0}
                    whileTap={{ scale: 0.98 }}
                    transition={{ duration: 0.15 }}
                    className={cn(
                      "w-full py-4 rounded-xl font-black text-sm transition-all shadow-subtle flex items-center justify-center gap-3",
                      cart.length === 0 ? "bg-slate-200 text-slate-400 cursor-not-allowed" : "bg-primary hover:bg-primary-hover text-white"
                    )}
                  >
                    Place Order Request
                  </motion.button>
                </div>
              </motion.div>
            </>
          )}
        </AnimatePresence>
        <AnimatePresence>
          {successOverlay && (
            <SuccessOverlay 
              message={successOverlay.message} 
              onClose={() => setSuccessOverlay(null)} 
            />
          )}
        </AnimatePresence>

        <AnimatePresence>
          {toast && (
            <motion.div 
              initial={{ opacity: 0, y: 20, scale: 0.9 }}
              animate={{ opacity: 1, y: 0, scale: 1 }}
              exit={{ opacity: 0, y: 20, scale: 0.9 }}
              className={cn(
                "fixed bottom-8 left-1/2 -translate-x-1/2 z-[600] px-6 py-4 rounded-lg flex items-center gap-3 shadow-modal border",
                toast.isError 
                  ? "bg-white border-red-200 text-red-600 shadow-subtle" 
                  : "bg-white border-emerald-200 text-emerald-600 shadow-subtle"
              )}
            >
              {toast.isError ? <XCircle size={20} /> : <CheckCircle2 size={20} />}
              <span className="font-bold text-sm tracking-tight">{toast.message}</span>
            </motion.div>
          )}
        </AnimatePresence>

        <ConfirmationModal 
          isOpen={!!confirmModal}
          title={confirmModal?.title || ""}
          message={confirmModal?.message || ""}
          onConfirm={confirmModal?.onConfirm || (() => {})}
          onCancel={() => setConfirmModal(null)}
        />

        <PromptModal
          isOpen={!!promptModal}
          title={promptModal?.title || ""}
          message={promptModal?.message || ""}
          defaultValue={promptModal?.defaultValue || ""}
          onConfirm={promptModal?.onConfirm || (() => {})}
          onCancel={() => setPromptModal(null)}
        />

        {activeTab === 'inventory' && (
          <div className="space-y-5 pb-24 md:pb-8">
            {!isDataLoaded ? (
              <InventorySkeleton />
            ) : (user.role === 'superadmin' || user.role === 'admin') ? (
              <AdminInventoryTable 
                inventory={inventory}
                onEdit={(category, name, product) => setEditingProduct({ category, name, product })}
                onDelete={handleDeleteProduct}
                onToggleVisibility={async (category, name, hidden) => {
                  const productId = `${category}_${name.replace(/\s+/g, '_').toLowerCase()}`;
                  await setDoc(doc(db, 'inventory', productId), { hidden: !hidden }, { merge: true });
                }}
              />
            ) : Object.keys(inventory[activeCategory]).length === 0 ? (
              <EmptyState 
                icon={Package} 
                title="No Products Found" 
                description={`There are currently no uniform items available in the ${activeCategory} category.`} 
              />
            ) : (
              <InventorySection 
                title={`${activeCategory.charAt(0).toUpperCase() + activeCategory.slice(1)} Uniforms`} 
                icon={<Shirt className="text-blue-500" size={32} />} 
                products={inventory[activeCategory]} 
                category={activeCategory}
                isAdmin={false}
                onUpdateImage={handleUpdateImage}
                onDeleteProduct={handleDeleteProduct}
                onShowToast={showToast}
                onAddToCart={addToCart}
              />
            )}
            
            {/* Footer Status */}
            <div className="mt-8 pt-6 border-t border-slate-100 flex justify-center items-center gap-4">
              <div className="flex items-center gap-1.5 grayscale opacity-40">
                <Shield size={12} />
                <span className="text-[9px] font-black uppercase tracking-widest">Secure Cloud</span>
              </div>
              <div className="w-1 h-1 bg-slate-200 rounded-full" />
              <div className="flex items-center gap-1.5 opacity-40">
                <Clock size={12} />
                <span className="text-[9px] font-black uppercase tracking-widest">Updated {getTimeAgo(lastUpdated)}</span>
              </div>
            </div>
          </div>
        )}

        {editingProduct && (
          <EditProductModal 
            category={editingProduct.category}
            product={editingProduct.product}
            onClose={() => setEditingProduct(null)}
            onSave={(updatedProduct) => handleUpdateProduct(editingProduct.category, editingProduct.name, updatedProduct)}
          />
        )}

        {activeTab === 'dashboard' && (
          <div className="space-y-5">
            {/* Sales Figures for Superadmin - Compact Office Design */}
            {user.role === 'superadmin' && (
              <div className="bg-white p-4 md:p-6 rounded-xl shadow-sm border border-slate-200">
                <div className="flex flex-col sm:flex-row justify-between items-start sm:items-center gap-4 mb-6">
                  <div>
                    <h3 className="text-base md:text-lg font-black text-slate-900 tracking-tightest flex items-center gap-2">
                       Sales Report
                    </h3>
                    <p className="text-[9px] md:text-[10px] font-bold text-slate-400 uppercase tracking-label mt-0.5">Performance metrics from completed transactions</p>
                  </div>
                  <div className="flex bg-slate-100 p-1 rounded-xl w-full sm:w-auto">
                    {(['daily', 'weekly', 'monthly'] as const).map((p) => (
                      <button
                        key={p}
                        onClick={() => setSalesPeriod(p)}
                        className={cn(
                          "flex-1 sm:flex-none px-3 md:px-4 py-1.5 rounded-lg text-[9px] md:text-[10px] font-black uppercase tracking-widest transition-all",
                          salesPeriod === p ? "bg-white text-primary shadow-subtle" : "text-slate-500 hover:text-slate-700"
                        )}
                      >
                        {p}
                      </button>
                    ))}
                  </div>
                </div>
                
                <div className="grid grid-cols-1 sm:grid-cols-2 md:grid-cols-3 gap-4">
                   <div className="bg-slate-50/50 p-4 md:p-5 rounded-xl border border-slate-200 group transition-all hover:bg-white hover:border-primary/20 hover:shadow-subtle">
                      <div className="text-[9px] md:text-[10px] font-black text-slate-400 uppercase tracking-widest mb-1.5 md:mb-2 flex items-center gap-1.5">
                        <div className="w-1.5 h-1.5 rounded-full bg-primary" />
                        {salesPeriod === 'daily' ? "Today's" : salesPeriod === 'weekly' ? "Weekly" : "Monthly"} Revenue
                      </div>
                      <div className="flex items-end gap-2">
                        <span className="text-xl md:text-2xl font-semibold text-slate-900 leading-none tracking-tighter">₱{salesData.currentPeriodTotal.toLocaleString()}</span>
                        <span className="text-[9px] md:text-[10px] font-medium text-emerald-500 mb-0.5 tracking-label uppercase">Realized</span>
                      </div>
                   </div>
                   <div className="bg-slate-50/50 p-4 md:p-5 rounded-xl border border-slate-200 group transition-all hover:bg-white hover:border-accent/20 hover:shadow-subtle">
                      <div className="text-[9px] md:text-[10px] font-black text-slate-400 uppercase tracking-widest mb-1.5 md:mb-2 flex items-center gap-1.5">
                         <div className="w-1.5 h-1.5 rounded-full bg-accent" />
                        Pending Revenue
                      </div>
                      <div className="flex items-end gap-2">
                        <span className="text-xl md:text-2xl font-semibold text-slate-900 leading-none tracking-tighter">₱{salesData.projected.toLocaleString()}</span>
                        <span className="text-[9px] md:text-[10px] font-medium text-slate-400 mb-0.5 tracking-label uppercase">Unpaid</span>
                      </div>
                   </div>
                   <div className="bg-slate-50/50 p-4 md:p-5 rounded-xl border border-slate-200 group transition-all hover:bg-white hover:border-emerald-500/20 hover:shadow-subtle">
                      <div className="text-[9px] md:text-[10px] font-black text-slate-400 uppercase tracking-widest mb-1.5 md:mb-2 flex items-center gap-1.5">
                         <div className="w-1.5 h-1.5 rounded-full bg-emerald-500" />
                        Daily Average
                      </div>
                      <div className="flex items-end gap-2">
                        <span className="text-xl md:text-2xl font-semibold text-slate-900 leading-none tracking-tighter">₱{Math.round(salesData.monthly / 30).toLocaleString()}</span>
                        <span className="text-[9px] md:text-[10px] font-medium text-slate-400 mb-0.5 tracking-label uppercase">Last 30 Days</span>
                      </div>
                   </div>
                </div>
              </div>
            )}

            <div className="grid grid-cols-2 sm:grid-cols-2 md:grid-cols-2 lg:grid-cols-4 gap-3 md:gap-4">
              <StatCard 
                icon={<Boxes size={18} />} 
                value={calculateTotalVariants(inventory)} 
                label="Catalog" 
              />
              <StatCard 
                icon={<CheckCircle2 size={18} />} 
                value={calculateTotalInStock(inventory)} 
                label="Stock" 
              />
              <StatCard 
                icon={<Tag size={18} />} 
                value={Object.keys(inventory.college).length + Object.keys(inventory.highschool).length + Object.keys(inventory.accessories).length} 
                label="Lines" 
              />
              <StatCard 
                icon={<TrendingUp size={18} />} 
                value={calculateLowStock(inventory)} 
                label="Alerts" 
              />
            </div>

            <div className="bg-white p-6 rounded-xl shadow-sm border border-slate-200">
              <div className="flex justify-between items-center mb-8">
                <div>
                    <h3 className="text-lg font-black text-slate-900 tracking-tightest">Performance Analytics</h3>
                    <p className="text-[10px] font-bold text-slate-400 uppercase tracking-label mt-0.5">Top performing inventory items</p>
                </div>
              </div>
              <div className="h-[280px] w-full">
                <ResponsiveContainer width="100%" height="100%">
                  <BarChart data={productPurchaseData} layout="vertical" margin={{ left: 10, right: 30 }}>
                    <CartesianGrid strokeDasharray="3 3" horizontal={false} stroke="#f1f5f9" />
                    <XAxis type="number" hide />
                    <YAxis 
                      dataKey="name" 
                      type="category" 
                      width={100} 
                      tick={{ fontSize: 10, fontWeight: 700, fill: '#64748b' }}
                      axisLine={false}
                      tickLine={false}
                    />
                    <Tooltip 
                      cursor={{ fill: '#f8fafc' }}
                      contentStyle={{ borderRadius: '12px', border: 'none', boxShadow: '0 10px 15px -3px rgb(0 0 0 / 0.1)', padding: '10px' }}
                    />
                    <Bar dataKey="value" radius={[0, 4, 4, 0]} barSize={20}>
                      {productPurchaseData.map((entry, index) => (
                        <Cell key={`cell-${index}`} fill={['#2563eb', '#4f46e5', '#7c3aed', '#c026d3', '#db2777', '#dc2626', '#ea580c', '#d97706'][index % 8]} />
                      ))}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>
          </div>
        )}

        {activeTab === 'orders' && (
          <div className="space-y-4 pb-24 md:pb-0">
            {user.role === 'student' && orders.some(o => o.studentEmail.toLowerCase() === user.email.toLowerCase() && o.status === 'ready') && (
              <motion.div 
                initial={{ opacity: 0, y: -10 }}
                animate={{ opacity: 1, y: 0 }}
                className="bg-accent/10 border border-accent/20 p-4 rounded-xl flex items-center gap-4 text-primary"
              >
                <div className="w-10 h-10 bg-accent rounded-full flex items-center justify-center shrink-0">
                  <Package className="text-primary" size={20} />
                </div>
                <div className="flex-1">
                  <h4 className="text-xs font-black uppercase tracking-widest">Order Ready for Pickup!</h4>
                  <p className="text-[11px] font-medium opacity-80">One or more of your uniform orders are ready. Please visit the supply office.</p>
                </div>
                <div className="hidden sm:block">
                  <button 
                    onClick={() => setOrderFilter('ready')}
                    className="px-4 py-2 bg-primary text-white rounded-lg text-[10px] font-black uppercase tracking-widest hover:bg-primary-hover shadow-sm"
                  >
                    View Ready
                  </button>
                </div>
              </motion.div>
            )}

            {!isDataLoaded ? (
              <div className="space-y-4">
                {[1, 2, 3].map(i => <Skeleton key={i} className="w-full h-24 rounded-xl" />)}
              </div>
            ) : orders.filter(o => 
                  (user.role !== 'student' || (o.studentEmail.toLowerCase() === user.email.toLowerCase() && !o.hiddenForStudent))
                ).length === 0 ? (
              <EmptyState 
                icon={ShoppingCart} 
                title="No Orders Found" 
                description="Activity related to uniform purchases will appear here." 
              />
            ) : (
              <div className="space-y-4">
                {/* Filters Bar */}
                <div className="flex items-center gap-2 overflow-x-auto no-scrollbar pb-2">
                  <div className="flex bg-white p-1 rounded-xl border border-slate-200">
                    {(['all', 'pending', 'approved', 'ready', 'completed', 'cancelled'] as const).map((f) => {
                      const count = orders.filter(o => 
                        (user.role !== 'student' || (o.studentEmail.toLowerCase() === user.email.toLowerCase() && !o.hiddenForStudent)) && 
                        (f === 'all' || o.status === f)
                      ).length;
                      
                      return (
                        <button
                          key={f}
                          onClick={() => setOrderFilter(f)}
                          className={cn(
                            "px-4 py-1.5 rounded-lg text-[9px] font-black uppercase tracking-widest transition-all whitespace-nowrap flex items-center gap-2",
                            orderFilter === f 
                              ? "bg-primary text-white shadow-md shadow-primary/20" 
                              : "text-slate-500 hover:text-slate-700 hover:bg-slate-50"
                          )}
                        >
                          <span>
                            {f === 'all' ? 'All Orders' : 
                             f === 'pending' ? 'New' : 
                             f === 'ready' ? 'Ready' : 
                             f === 'completed' ? 'Done' : f}
                          </span>
                          {count > 0 && (
                            <span className={cn(
                              "w-4 h-4 rounded-full flex items-center justify-center text-[8px]",
                              orderFilter === f ? "bg-white/20 text-white" : "bg-slate-100 text-slate-500"
                            )}>
                              {count}
                            </span>
                          )}
                        </button>
                      );
                    })}
                  </div>
                </div>
                          {orders.filter(o => 
                  (user.role !== 'student' || (o.studentEmail.toLowerCase() === user.email.toLowerCase() && !o.hiddenForStudent)) && 
                  (orderFilter === 'all' || o.status === orderFilter)
                ).length === 0 ? (
                  <div className="bg-white rounded-2xl border border-slate-200 py-20 flex flex-col items-center justify-center text-center">
                    <div className="w-16 h-16 bg-slate-50 rounded-full flex items-center justify-center mb-4">
                      <ShoppingBag className="text-slate-200" size={32} />
                    </div>
                    <h3 className="text-lg font-black text-slate-800 uppercase tracking-tight">No {orderFilter !== 'all' ? orderFilter : ''} Orders Found</h3>
                    <p className="text-slate-400 text-sm max-w-xs mt-2 font-medium">
                      {orderFilter === 'all' 
                        ? "You haven't placed any orders yet. Visit the shop to browse uniforms."
                        : `No orders are currently marked as "${orderFilter}".`}
                    </p>
                    {orderFilter !== 'all' && (
                      <button 
                        onClick={() => setOrderFilter('all')}
                        className="mt-6 px-6 py-2 bg-slate-900 text-white rounded-xl text-[10px] font-black uppercase tracking-widest hover:bg-slate-800 transition-all"
                      >
                        Show All Orders
                      </button>
                    )}
                  </div>
                ) : (
                  <>
                    {/* Desktop View Table */}
                    <div className="hidden md:block bg-white rounded-xl border border-slate-200 overflow-hidden shadow-sm">
                      <div className="px-6 py-4 border-b border-slate-100 flex justify-between items-center bg-slate-50/50">
                        <div className="flex items-center gap-2">
                           <FileText size={14} className="text-primary" />
                           <h3 className="text-[11px] font-black text-slate-800 uppercase tracking-widest">Order Records</h3>
                        </div>
                    <div className="text-[10px] font-black text-slate-400 uppercase tracking-widest">
                      {orders.filter(o => 
                        (user.role !== 'student' || (o.studentEmail.toLowerCase() === user.email.toLowerCase() && !o.hiddenForStudent)) && 
                        (orderFilter === 'all' || o.status === orderFilter)
                      ).length} Records
                    </div>
                  </div>
                  <div className="overflow-x-auto no-scrollbar">
                    <table className="w-full text-left">
                      <thead>
                        <tr className="bg-slate-50/20 border-b border-slate-100">
                          <th className="px-6 py-4 text-[10px] font-black text-slate-400 uppercase tracking-widest">Student Info</th>
                          <th className="px-6 py-4 text-[10px] font-black text-slate-400 uppercase tracking-widest">Date</th>
                          <th className="px-6 py-4 text-[10px] font-black text-slate-400 uppercase tracking-widest">Items</th>
                          <th className="px-6 py-4 text-[10px] font-black text-slate-400 uppercase tracking-widest text-right">Operation</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-50">
                        {orders
                          .filter(o => 
                            (user.role !== 'student' || (o.studentEmail.toLowerCase() === user.email.toLowerCase() && !o.hiddenForStudent)) && 
                            (orderFilter === 'all' || o.status === orderFilter)
                          )
                          .map((order) => (
                          <tr key={order.id} className="hover:bg-slate-50/80 transition-colors">
                            <td className="px-6 py-4">
                              <div className="flex items-center gap-3">
                                <div className="w-10 h-10 rounded-xl bg-slate-50 flex items-center justify-center text-slate-600 font-black text-xs border border-slate-100">
                                    {order.studentName.charAt(0)}
                                </div>
                                <div>
                                  <p className="text-sm font-black text-slate-900 leading-tight tracking-tight">{order.studentName}</p>
                                  <div className="flex items-center gap-2 mt-1">
                                    <span className={cn(
                                      "text-[9px] font-black uppercase tracking-widest px-2 py-0.5 rounded",
                                      order.status === 'pending' ? "bg-amber-50 text-amber-600" :
                                      order.status === 'approved' ? "bg-blue-50 text-blue-600" :
                                      order.status === 'ready' ? "bg-indigo-50 text-indigo-600" :
                                      order.status === 'completed' ? "bg-emerald-50 text-emerald-600" : "bg-slate-100 text-slate-500"
                                    )}>{order.status}</span>
                                    {order.status === 'ready' && user.role === 'student' && (
                                      <motion.span 
                                        animate={{ opacity: [1, 0.5, 1] }}
                                        transition={{ repeat: Infinity, duration: 2 }}
                                        className="text-[9px] font-black text-indigo-600 uppercase tracking-widest bg-indigo-50 px-2 py-0.5 rounded flex items-center gap-1"
                                      >
                                        <Package size={10} /> Ready for Pickup
                                      </motion.span>
                                    )}
                                    <span className="text-[9px] font-bold text-slate-300">ID: {order.id.slice(-6)}</span>
                                    {order.status === 'cancelled' && order.cancellationReason && (
                                      <span className="text-[9px] font-bold text-red-400 bg-red-50/50 px-2 py-0.5 rounded italic truncate max-w-[150px]" title={order.cancellationReason}>
                                        Reason: {order.cancellationReason}
                                      </span>
                                    )}
                                  </div>
                                </div>
                              </div>
                            </td>
                            <td className="px-6 py-4">
                                <div className="space-y-0.5">
                                  <p className="text-[11px] font-black text-slate-700">{new Date(order.createdAt).toLocaleDateString()}</p>
                                  <p className="text-[9px] font-bold text-slate-400 uppercase tracking-widest">{new Date(order.createdAt).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })}</p>
                                </div>
                            </td>
                            <td className="px-6 py-4">
                              <div className="flex flex-col gap-0.5">
                                  {(expandedOrderId === order.id ? order.items : order.items.slice(0, 2)).map((item, idx) => (
                                    <p key={idx} className="text-[11px] text-slate-600 font-medium truncate max-w-[200px]">
                                      {item.quantity}x {item.productName} ({item.size})
                                    </p>
                                  ))}
                                  {order.items.length > 2 && (
                                    <button 
                                      onClick={() => setExpandedOrderId(expandedOrderId === order.id ? null : order.id)}
                                      className="text-[10px] font-black text-primary uppercase tracking-widest hover:underline text-left mt-0.5"
                                    >
                                      {expandedOrderId === order.id ? 'Show less' : `+${order.items.length - 2} more`}
                                    </button>
                                  )}
                              </div>
                            </td>
                            <td className="px-6 py-4 text-right">
                              <div className="flex items-center justify-end gap-2">
                                  {(user.role === 'admin' || user.role === 'superadmin') && order.status === 'pending' && (
                                    <>
                                      <button onClick={() => handleUpdateOrderStatus(order, 'approved')} className="px-3 py-1.5 bg-blue-600 text-white rounded-lg text-[9px] font-black uppercase tracking-widest hover:bg-blue-700 shadow-sm transition-all whitespace-nowrap">Approve</button>
                                      <button onClick={() => handleUpdateOrderStatus(order, 'cancelled')} className="px-3 py-1.5 bg-red-50 text-red-600 rounded-lg text-[9px] font-black uppercase tracking-widest hover:bg-red-100 transition-all whitespace-nowrap">Cancel</button>
                                    </>
                                  )}
                                  {(user.role === 'admin' || user.role === 'superadmin') && order.status === 'approved' && (
                                    <button onClick={() => handleUpdateOrderStatus(order, 'ready')} className="px-3 py-1.5 bg-indigo-600 text-white rounded-lg text-[9px] font-black uppercase tracking-widest hover:bg-indigo-700 shadow-sm transition-all whitespace-nowrap">Ready for Pickup</button>
                                  )}
                                  {(user.role === 'admin' || user.role === 'superadmin') && order.status === 'ready' && (
                                    <button onClick={() => handleUpdateOrderStatus(order, 'completed')} className="px-3 py-1.5 bg-emerald-600 text-white rounded-lg text-[9px] font-black uppercase tracking-widest hover:bg-emerald-700 shadow-sm transition-all whitespace-nowrap">Mark as Done</button>
                                  )}
                                  
                                  <div className="relative group">
                                     <button className="p-2 text-slate-400 hover:text-slate-600 hover:bg-slate-100 rounded-lg transition-all">
                                       <MoreVertical size={16} />
                                     </button>
                                     <div className="absolute right-0 top-full mt-1 w-48 bg-white rounded-xl shadow-xl border border-slate-100 py-1.5 z-[100] opacity-0 invisible group-hover:opacity-100 group-hover:visible transition-all">
                                         <button 
                                           onClick={() => {
                                             const csvData = order.items.map(i => `${i.quantity}x ${i.productName} (${i.size})`).join(', ');
                                             navigator.clipboard.writeText(`Order ID: ${order.id}\nStudent: ${order.studentName}\nItems: ${csvData}`);
                                             showToast("Order details copied");
                                           }}
                                           className="w-full text-left px-4 py-2 text-[11px] font-bold text-slate-600 hover:bg-slate-50 flex items-center gap-2"
                                         >
                                           <Copy size={14} /> Copy Details
                                         </button>
                                         {user.role === 'student' && order.status === 'pending' && (
                                           <button 
                                             onClick={() => setCancelModal({ isOpen: true, order })}
                                             className="w-full text-left px-4 py-2 text-[11px] font-bold text-red-500 hover:bg-red-50 flex items-center gap-2"
                                           >
                                             <XCircle size={14} /> Cancel Order
                                           </button>
                                         )}
                                         {user.role === 'student' && (
                                           <button 
                                             onClick={() => handleHideOrderForStudent(order.id)}
                                             className="w-full text-left px-4 py-2 text-[11px] font-bold text-slate-600 hover:bg-slate-50 flex items-center gap-2"
                                           >
                                             <Trash2 size={14} /> Erase from View
                                           </button>
                                         )}
                                         {(user.role === 'admin' || user.role === 'superadmin') && (
                                         <button 
                                           onClick={() => handleUpdateOrderStatus(order, 'cancelled')}
                                           className="w-full text-left px-4 py-2 text-[11px] font-bold text-red-500 hover:bg-red-50 flex items-center gap-2"
                                         >
                                           <XCircle size={14} /> Cancel Order
                                         </button>
                                       )}
                                       {user.role === 'student' && (order.status === 'completed' || order.status === 'cancelled') && (
                                         <button 
                                           onClick={() => handleDeleteOrder(order.id)}
                                           className="w-full text-left px-4 py-2 text-[11px] font-bold text-red-500 hover:bg-red-50 flex items-center gap-2"
                                         >
                                           <Trash2 size={14} /> Remove from History
                                         </button>
                                       )}
                                     </div>
                                  </div>
                              </div>
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>

                {/* Mobile Orders View */}
                <div className="md:hidden space-y-4">
                  {orders
                    .filter(o => 
                      (user.role !== 'student' || (o.studentEmail.toLowerCase() === user.email.toLowerCase() && !o.hiddenForStudent)) && 
                      (orderFilter === 'all' || o.status === orderFilter)
                    )
                    .map((order) => (
                    <motion.div 
                      key={order.id}
                      layout
                      className="bg-white rounded-2xl p-4 border border-slate-100 shadow-sm space-y-4"
                    >
                      <div className="flex justify-between items-start">
                        <div className="flex items-center gap-3">
                           <div className="w-10 h-10 rounded-xl bg-slate-50 flex items-center justify-center text-slate-600 font-black text-xs border border-slate-100">
                                {order.studentName.charAt(0)}
                           </div>
                           <div>
                             <p className="font-black text-slate-800 text-sm tracking-tight">{order.studentName}</p>
                             <div className="flex items-center gap-2 mt-0.5">
                                <span className="text-[10px] font-bold text-slate-400">#{order.id.slice(-6)}</span>
                                <span className="text-[10px] font-bold text-slate-400">• {new Date(order.createdAt).toLocaleDateString()}</span>
                                <span className={cn(
                                  "text-[8px] font-black uppercase tracking-widest px-1.5 rounded",
                                  order.status === 'pending' ? "bg-amber-50 text-amber-600" :
                                  order.status === 'approved' ? "bg-blue-50 text-blue-600" :
                                  order.status === 'ready' ? "bg-indigo-50 text-indigo-600 border border-indigo-200" :
                                  order.status === 'completed' ? "bg-emerald-50 text-emerald-600" : "bg-slate-100 text-slate-500"
                                )}>{order.status}</span>
                                {order.status === 'ready' && user.role === 'student' && (
                                  <div className="mt-2 p-2 bg-indigo-600 rounded-lg flex items-center gap-2 shadow-lg shadow-indigo-200 animate-pulse">
                                    <Package size={14} className="text-white" />
                                    <span className="text-[10px] font-black text-white uppercase tracking-widest">Ready for Collection</span>
                                  </div>
                                )}
                             </div>
                           </div>
                        </div>
                        <div className="text-right">
                          <p className="text-xs font-black text-primary">₱{order.totalAmount}</p>
                          <p className="text-[9px] font-bold text-slate-300 uppercase tracking-widest">{getTimeAgo(order.createdAt)}</p>
                        </div>
                      </div>

                      <div className="space-y-1.5 p-3 bg-slate-50/50 rounded-xl">
                        {order.items.map((item, idx) => (
                          <div key={idx} className="flex justify-between items-center text-[11px]">
                            <span className="text-slate-600 font-medium">{item.quantity}x {item.productName}</span>
                            <span className="text-slate-400 font-bold uppercase text-[9px]">{item.size}</span>
                          </div>
                        ))}
                      </div>

                        <div className="flex flex-col gap-2">
                           {order.status === 'pending' && (user.role === 'admin' || user.role === 'superadmin') && (
                             <div className="flex gap-2">
                               <button onClick={() => handleUpdateOrderStatus(order, 'approved')} className="flex-1 py-3 bg-blue-600 text-white rounded-xl text-[10px] font-black uppercase tracking-widest shadow-sm">Approve Request</button>
                               <button onClick={() => handleUpdateOrderStatus(order, 'cancelled')} className="px-4 py-3 bg-red-50 text-red-500 rounded-xl text-[10px] font-black uppercase tracking-widest border border-red-100">Cancel</button>
                             </div>
                           )}
                           {order.status === 'approved' && (user.role === 'admin' || user.role === 'superadmin') && (
                             <button onClick={() => handleUpdateOrderStatus(order, 'ready')} className="w-full py-3 bg-indigo-600 text-white rounded-xl text-[10px] font-black uppercase tracking-widest shadow-sm">Ready for Pickup</button>
                           )}
                           {order.status === 'ready' && (user.role === 'admin' || user.role === 'superadmin') && (
                             <button onClick={() => handleUpdateOrderStatus(order, 'completed')} className="w-full py-3 bg-emerald-600 text-white rounded-xl text-[10px] font-black uppercase tracking-widest shadow-sm">Mark as Complete</button>
                           )}
                           {user.role === 'student' && (
                             <div className="flex gap-2">
                               {order.status === 'pending' && (
                                 <button 
                                   onClick={() => setCancelModal({ isOpen: true, order })} 
                                   className="flex-1 py-3 bg-red-50 text-red-500 rounded-xl text-[10px] font-black uppercase tracking-widest border border-red-100 flex items-center justify-center gap-2"
                                 >
                                   <XCircle size={14} /> Cancel Order
                                 </button>
                               )}
                               <button 
                                 onClick={() => handleHideOrderForStudent(order.id)} 
                                 className="flex-1 py-3 bg-slate-50 text-slate-400 rounded-xl text-[10px] font-black uppercase tracking-widest border border-slate-100 flex items-center justify-center gap-2"
                               >
                                 <Trash2 size={12} /> Erase Order
                               </button>
                             </div>
                           )}
                        </div>
                    </motion.div>
                  ))}
                </div>
              </>
            )}
          </div>
        )}
      </div>
    )}
  </div>

      <div className="md:hidden fixed bottom-4 left-0 right-0 z-[100] px-4">
        <div className="max-w-md mx-auto">
          <div className="bg-primary text-white rounded-[24px] shadow-2xl shadow-primary/40 p-2.5 flex items-center justify-between border border-white/10 backdrop-blur-md bg-opacity-95">
             <button 
               onClick={() => setActiveTab('inventory')}
               className={cn("flex-1 flex flex-col items-center gap-1.5 py-2 transition-all rounded-2xl", activeTab === 'inventory' ? "bg-white/10 text-accent" : "text-white/40")}
             >
               <Boxes size={22} />
               <span className="text-[8px] font-black uppercase tracking-widest leading-none">Catalog</span>
             </button>
             
             <button 
                onClick={() => setActiveTab('orders')}
                className={cn("flex-1 flex flex-col items-center gap-1.5 py-2 transition-all rounded-2xl", activeTab === 'orders' ? "bg-white/10 text-accent" : "text-white/40")}
             >
                <div className="relative">
                  <Package size={22} />
                  {orders.filter(o => o.status === 'ready' && user.role === 'student' && o.studentEmail.toLowerCase() === user.email.toLowerCase()).length > 0 && (
                    <span className="absolute -top-1 -right-1 w-2.5 h-2.5 bg-accent rounded-full border-2 border-primary animate-ping" />
                  )}
                </div>
                <span className="text-[8px] font-black uppercase tracking-widest leading-none text-center">Status</span>
             </button>
 
             {/* Central Dynamic Context Button */}
             <div className="px-2">
                {user.role === 'student' && activeTab === 'inventory' ? (
                  <motion.button
                    whileTap={{ scale: 0.9 }}
                    onClick={() => setIsCartOpen(true)}
                    className="w-16 h-16 bg-accent text-primary rounded-[20px] shadow-xl flex flex-col items-center justify-center gap-1 border-4 border-primary relative -top-8"
                  >
                    <div className="relative">
                      <ShoppingBag size={24} strokeWidth={2.5} />
                      {cart.length > 0 && (
                        <div className="absolute -top-2 -right-3 bg-white text-primary w-6 h-6 rounded-full text-[10px] font-black flex items-center justify-center border-2 border-primary shadow-lg">
                          {cart.reduce((sum, i) => sum + i.quantity, 0)}
                        </div>
                      )}
                    </div>
                  </motion.button>
                ) : (user.role === 'admin' || user.role === 'superadmin') && activeTab === 'inventory' ? (
                  <motion.button
                    whileTap={{ scale: 0.9 }}
                    onClick={() => setEditingProduct({ 
                      category: 'college', 
                      name: 'New Product', 
                      product: { name: '', category: 'college', sizes: {}, prices: {}, imageUrl: '', hidden: false } 
                    })}
                    className="w-16 h-16 bg-accent text-primary rounded-[20px] shadow-xl flex items-center justify-center border-4 border-primary relative -top-8"
                  >
                    <Plus size={28} strokeWidth={3} />
                  </motion.button>
                ) : (
                  <div className="w-16 h-16 bg-primary-hover text-white/20 rounded-[20px] flex items-center justify-center border-4 border-primary relative -top-8">
                    <University size={28} />
                  </div>
                )}
             </div>
 
             <button 
                onClick={() => setActiveTab('settings')}
                className={cn("flex-1 flex flex-col items-center gap-1.5 py-2 transition-all rounded-2xl", activeTab === 'settings' ? "bg-white/10 text-accent" : "text-white/40")}
             >
                <UserCircle size={22} />
                <span className="text-[8px] font-black uppercase tracking-widest leading-none">Portal</span>
             </button>
 
             <button 
                onClick={handleLogout}
                className="flex-1 flex flex-col items-center gap-1.5 py-2 text-red-400/50 hover:text-red-400"
             >
                <LogOut size={22} strokeWidth={2} />
                <span className="text-[8px] font-black uppercase tracking-widest leading-none">Logout</span>
             </button>
          </div>
        </div>
        <CancellationModal 
          isOpen={!!cancelModal?.isOpen} 
          order={cancelModal?.order || null} 
          onCancel={() => {
            setCancelModal(null);
            setCancellationReasonText("");
          }}
          onConfirm={(reason) => {
            if (cancelModal?.order) {
              handleUpdateOrderStatus(cancelModal.order, 'cancelled', undefined, reason);
            }
            setCancelModal(null);
            setCancellationReasonText("");
          }}
        />
      </div>
    </main>
  </div>
);
}

function AdminInventoryTable({ inventory, onEdit, onDelete, onToggleVisibility }: {
  inventory: Inventory;
  onEdit: (category: keyof Inventory, name: string, product: Product) => void;
  onDelete: (category: keyof Inventory, name: string) => void;
  onToggleVisibility: (category: keyof Inventory, name: string, hidden: boolean) => void;
}) {
  const allProducts = [
    ...Object.entries(inventory.college).map(([name, p]) => ({ ...p, category: 'college' as keyof Inventory })),
    ...Object.entries(inventory.highschool).map(([name, p]) => ({ ...p, category: 'highschool' as keyof Inventory })),
    ...Object.entries(inventory.accessories).map(([name, p]) => ({ ...p, category: 'accessories' as keyof Inventory }))
  ];

  const [searchTerm, setSearchTerm] = useState('');
  const [filterCategory, setFilterCategory] = useState<string>('all');

  const filteredProducts = allProducts.filter(p => {
    const matchesSearch = p.name.toLowerCase().includes(searchTerm.toLowerCase());
    const matchesCategory = filterCategory === 'all' || p.category === filterCategory;
    return matchesSearch && matchesCategory;
  });

  return (
    <div className="bg-white rounded-2xl border border-slate-200 overflow-hidden shadow-sm">
      <div className="px-6 py-4 border-b border-slate-100 flex flex-col md:flex-row justify-between items-start md:items-center gap-4 bg-slate-50/30">
        <div>
          <h3 className="text-xs font-black text-slate-800 uppercase tracking-widest">Inventory Registry</h3>
          <p className="text-[9px] text-slate-400 font-bold uppercase tracking-widest mt-0.5">{filteredProducts.length} items found</p>
        </div>
        <div className="flex bg-white p-1 rounded-xl border border-slate-200 w-full md:w-auto shadow-sm">
           <div className="relative flex-1 md:flex-none">
            <Search className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" size={14} />
            <input 
              type="text"
              placeholder="Filter catalog..."
              value={searchTerm}
              onChange={(e) => setSearchTerm(e.target.value)}
              className="pl-9 pr-3 py-2 w-full md:w-48 text-[11px] focus:outline-none font-bold text-slate-700 bg-transparent"
            />
          </div>
          <div className="w-[1px] bg-slate-100 mx-1" />
          <select 
            value={filterCategory}
            onChange={(e) => setFilterCategory(e.target.value)}
            className="px-3 py-2 text-[10px] font-black uppercase tracking-widest text-slate-500 focus:outline-none bg-transparent cursor-pointer"
          >
            <option value="all">Everywhere</option>
            <option value="college">College</option>
            <option value="highschool">High School</option>
            <option value="accessories">Accessory</option>
          </select>
        </div>
      </div>

      {/* Desktop Table */}
      <div className="hidden md:block overflow-x-auto no-scrollbar">
        <table className="w-full text-left">
          <thead>
            <tr className="bg-slate-50/50 border-b border-slate-100">
              <th className="px-6 py-4 text-[10px] font-black text-slate-400 uppercase tracking-widest">Product Info</th>
              <th className="px-6 py-4 text-[10px] font-black text-slate-400 uppercase tracking-widest">Inventory State</th>
              <th className="px-6 py-4 text-[10px] font-black text-slate-400 uppercase tracking-widest text-right">Operations</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-50">
            {filteredProducts.map((product) => (
              <tr key={`${product.category}_${product.name}`} className="group hover:bg-slate-50/50 transition-colors">
                <td className="px-6 py-4">
                  <div className="flex items-center gap-4">
                    <div className="w-12 h-12 bg-slate-50 rounded-xl flex items-center justify-center overflow-hidden border border-slate-100">
                      {product.imageUrl ? (
                        <img src={product.imageUrl} alt={product.name} className="w-full h-full object-contain" referrerPolicy="no-referrer" />
                      ) : (
                        <Shirt size={20} className="text-slate-200" />
                      )}
                    </div>
                    <div>
                      <p className="font-black text-slate-800 text-[13px] tracking-tight">{product.name}</p>
                      <div className="flex items-center gap-2 mt-0.5">
                        <span className="text-[9px] font-black text-slate-400 uppercase tracking-widest">{product.category}</span>
                        {product.hidden && <span className="px-1.5 py-0.5 bg-amber-50 text-amber-600 rounded text-[8px] font-black uppercase">Hidden</span>}
                      </div>
                    </div>
                  </div>
                </td>
                <td className="px-6 py-4">
                  <div className="flex flex-wrap gap-2">
                    {Object.entries(product.sizes).map(([size, qty]) => (
                      <div key={size} className={cn(
                        "flex flex-col px-3 py-1.5 rounded-lg border text-[10px] min-w-[60px]",
                        qty === 0 ? "bg-red-50/30 border-red-100 text-red-500" : "bg-white border-slate-100 text-slate-500 group-hover:border-primary/10 transition-colors"
                      )}>
                        <div className="flex justify-between items-center mb-1">
                           <span className="font-black uppercase opacity-60">{size}</span>
                           <span className="font-bold">₱{product.prices[size]}</span>
                        </div>
                        <div className="font-black text-slate-800 flex items-center gap-1.5">
                          {qty > 0 ? (
                            <>
                              <div className={cn("w-1.5 h-1.5 rounded-full", qty <= 5 ? "bg-amber-500 animate-pulse" : "bg-emerald-500")} />
                              {qty} in stock
                            </>
                          ) : "Sold Out"}
                        </div>
                      </div>
                    ))}
                  </div>
                </td>
                <td className="px-6 py-4 text-right">
                  <div className="flex justify-end gap-2">
                    <button 
                      onClick={() => onToggleVisibility(product.category, product.name, !!product.hidden)}
                      className={cn("p-2.5 rounded-xl transition-all", product.hidden ? "bg-amber-50 text-amber-500" : "text-slate-300 hover:text-slate-500 hover:bg-slate-50")}
                      title="Toggle Visibility"
                    >
                      {product.hidden ? <EyeOff size={16} /> : <Eye size={16} />}
                    </button>
                    <button 
                      onClick={() => onEdit(product.category, product.name, product)}
                      className="p-2.5 text-slate-300 hover:text-primary hover:bg-blue-50 rounded-xl transition-all"
                    >
                      <Edit3 size={16} />
                    </button>
                    <button 
                      onClick={() => onDelete(product.category, product.name)}
                      className="p-2.5 text-slate-300 hover:text-red-500 hover:bg-red-50 rounded-xl transition-all"
                    >
                      <Trash2 size={16} />
                    </button>
                  </div>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      {/* Mobile Card Layout */}
      <div className="md:hidden divide-y divide-slate-100">
        {filteredProducts.map((product) => (
          <div key={`${product.category}_${product.name}`} className="p-5 space-y-4">
            <div className="flex justify-between items-start gap-4">
              <div className="flex items-center gap-4 min-w-0">
                <div className="w-14 h-14 bg-slate-50 rounded-xl flex items-center justify-center p-2 border border-slate-100 shrink-0">
                  {product.imageUrl ? <img src={product.imageUrl} alt="" className="w-full h-full object-contain" /> : <Shirt className="text-slate-200" size={24} />}
                </div>
                <div className="min-w-0">
                  <h4 className="font-black text-slate-800 text-[13px] tracking-tight truncate">{product.name}</h4>
                  <div className="flex items-center gap-2 mt-0.5">
                    <span className="text-[9px] font-black text-slate-400 uppercase tracking-widest">{product.category}</span>
                    {product.hidden && <span className="px-1.5 py-0.5 bg-amber-50 text-amber-600 rounded text-[8px] font-black uppercase italic tracking-widest">Hidden</span>}
                  </div>
                </div>
              </div>
              <div className="flex items-center gap-1.5">
                 <button onClick={() => onEdit(product.category, product.name, product)} className="p-2.5 bg-slate-50 text-slate-500 rounded-xl"><Edit3 size={16} /></button>
                 <button onClick={() => onDelete(product.category, product.name)} className="p-2.5 bg-red-50 text-red-500 rounded-xl"><Trash2 size={16} /></button>
              </div>
            </div>

            <div className="grid grid-cols-2 gap-2">
              {Object.entries(product.sizes).map(([size, qty]) => (
                <div key={size} className={cn(
                  "p-3 rounded-xl border flex flex-col gap-1.5 transition-all text-[10px]",
                  qty === 0 ? "bg-red-50/40 border-red-100" : "bg-slate-50/50 border-slate-100 shadow-sm"
                )}>
                  <div className="flex justify-between items-center">
                    <span className="font-black uppercase tracking-widest text-slate-400">{size}</span>
                    <span className="font-bold text-primary">₱{product.prices[size]}</span>
                  </div>
                  <div className={cn("font-black text-center py-1 rounded-lg", qty === 0 ? "text-red-400 italic" : "text-slate-600")}>
                    {qty > 0 ? (
                      <div className="flex items-center justify-between">
                         <span className="opacity-50">Stock:</span>
                         <span className={cn(qty <= 5 ? "text-amber-600" : "")}>{qty} units</span>
                      </div>
                    ) : "Sold Out"}
                  </div>
                </div>
              ))}
            </div>

            <button 
              onClick={() => onToggleVisibility(product.category, product.name, !!product.hidden)}
              className={cn(
                "w-full py-3 rounded-xl text-[10px] font-black uppercase tracking-widest flex items-center justify-center gap-2 transition-all",
                product.hidden ? "bg-amber-50 text-amber-600 border border-amber-100" : "bg-slate-50 text-slate-500 border border-slate-100"
              )}
            >
              {product.hidden ? <Eye size={14} /> : <EyeOff size={14} />}
              {product.hidden ? "Restore Product Visibility" : "Hide From Student Portal"}
            </button>
          </div>
        ))}
      </div>
    </div>
  );
}

function EditProductModal({ category, product, onClose, onSave }: { 
  category: keyof Inventory; 
  product: Product; 
  onClose: () => void; 
  onSave: (updated: Product) => void; 
}) {
  const [formData, setFormData] = useState<Product>({ ...product });
  const [newSize, setNewSize] = useState('');
  const [newQty, setNewQty] = useState(0);
  const [newPrice, setNewPrice] = useState(0);

  const handleAddSize = () => {
    if (!newSize) return;
    setFormData(prev => ({
      ...prev,
      sizes: { ...prev.sizes, [newSize]: newQty },
      prices: { ...prev.prices, [newSize]: newPrice }
    }));
    setNewSize('');
    setNewQty(0);
    setNewPrice(0);
  };

  const handleRemoveSize = (size: string) => {
    const newSizes = { ...formData.sizes };
    const newPrices = { ...formData.prices };
    delete newSizes[size];
    delete newPrices[size];
    setFormData(prev => ({ ...prev, sizes: newSizes, prices: newPrices }));
  };

  return (
    <div className="fixed inset-0 bg-slate-900/40 backdrop-blur-md z-[200] flex items-center justify-center p-4">
      <motion.div 
        initial={{ opacity: 0, scale: 0.98, y: 10 }}
        animate={{ opacity: 1, scale: 1, y: 0 }}
        className="bg-white rounded-[24px] w-full max-w-2xl max-h-[90vh] overflow-hidden flex flex-col shadow-2xl"
      >
        <div className="p-6 border-b border-slate-100 flex justify-between items-center">
          <div>
            <h3 className="text-xl font-black text-slate-900 tracking-tightest">Product Specification</h3>
            <p className="text-[10px] text-slate-400 font-bold uppercase tracking-widest mt-0.5">Manage details and availability</p>
          </div>
          <button onClick={onClose} className="p-2 hover:bg-slate-50 rounded-xl transition-all text-slate-300 hover:text-slate-900">
            <X size={20} />
          </button>
        </div>

        <div className="flex-1 overflow-y-auto p-6 space-y-8 no-scrollbar">
          {/* Identity Group */}
          <section className="space-y-4">
            <div className="flex items-center gap-2 mb-2">
              <span className="w-1.5 h-1.5 rounded-full bg-primary" />
              <h4 className="text-[10px] font-black text-slate-900 uppercase tracking-widest">Base Identity</h4>
            </div>
            <div className="grid grid-cols-1 md:grid-cols-2 gap-6 p-4 rounded-2xl border border-slate-100 bg-slate-50/30">
              <div className="space-y-1.5">
                <label className="text-[9px] font-black text-slate-400 uppercase tracking-widest ml-1">Official Name</label>
                <input 
                  type="text"
                  value={formData.name}
                  onChange={(e) => setFormData(prev => ({ ...prev, name: e.target.value }))}
                  placeholder="e.g. CAS Polo Shirt"
                  className="w-full px-4 py-3 bg-white border border-slate-100 rounded-xl text-sm focus:outline-none focus:ring-2 focus:ring-primary/5 focus:border-primary font-bold text-slate-800 transition-all shadow-sm"
                />
              </div>
              <div className="space-y-1.5">
                <label className="text-[9px] font-black text-slate-400 uppercase tracking-widest ml-1">Category Classification</label>
                <select 
                  value={formData.category}
                  onChange={(e) => setFormData(prev => ({ ...prev, category: e.target.value as keyof Inventory }))}
                  className="w-full px-4 py-3 bg-white border border-slate-100 rounded-xl text-sm focus:outline-none focus:ring-2 focus:ring-primary/5 focus:border-primary font-bold text-slate-800 transition-all shadow-sm appearance-none"
                >
                  <option value="college">College Department</option>
                  <option value="highschool">High School</option>
                  <option value="accessories">General Accessories</option>
                </select>
              </div>
            </div>
          </section>

          {/* Visual Assets Group */}
          <section className="space-y-4">
            <div className="flex items-center gap-2 mb-2">
              <span className="w-1.5 h-1.5 rounded-full bg-indigo-500" />
              <h4 className="text-[10px] font-black text-slate-900 uppercase tracking-widest">Visual Asset</h4>
            </div>
            <div className="p-4 rounded-2xl border border-slate-100 bg-slate-50/30">
              <div className="flex gap-4">
                <div className="w-20 h-20 rounded-xl bg-white border border-slate-100 flex items-center justify-center shrink-0 overflow-hidden shadow-sm">
                   {formData.imageUrl ? (
                     <img src={formData.imageUrl} alt="Preview" className="w-[80%] h-[80%] object-contain" />
                   ) : (
                     <Shirt size={24} className="text-slate-200" />
                   )}
                </div>
                <div className="flex-1 space-y-1.5">
                  <label className="text-[9px] font-black text-slate-400 uppercase tracking-widest ml-1">Resource URL</label>
                  <input 
                    type="text"
                    value={formData.imageUrl || ''}
                    onChange={(e) => setFormData(prev => ({ ...prev, imageUrl: e.target.value }))}
                    className="w-full px-4 py-3 bg-white border border-slate-100 rounded-xl text-xs focus:outline-none focus:ring-2 focus:ring-primary/5 focus:border-primary font-medium text-slate-600 transition-all shadow-sm"
                    placeholder="https://..."
                  />
                  <p className="text-[9px] text-slate-400 font-medium italic mt-1 ml-1 px-1">Ensure the image is hosted on an accessible CDN/social storage.</p>
                </div>
              </div>
            </div>
          </section>

          {/* Logistics Group */}
          <section className="space-y-4">
            <div className="flex items-center gap-2 mb-2">
              <span className="w-1.5 h-1.5 rounded-full bg-emerald-500" />
              <h4 className="text-[10px] font-black text-slate-900 uppercase tracking-widest">Pricing & Stock Ledger</h4>
            </div>
            <div className="space-y-4 p-4 rounded-2xl border border-slate-100 bg-slate-50/30">
              <div className="grid grid-cols-4 gap-3">
                <input 
                  type="text" 
                  placeholder="Size" 
                  value={newSize}
                  onChange={(e) => setNewSize(e.target.value)}
                  className="px-3 py-2.5 bg-white border border-slate-100 rounded-xl text-xs focus:outline-none focus:border-primary font-black uppercase text-center shadow-sm"
                />
                <input 
                  type="number" 
                  placeholder="Qty" 
                  value={newQty || ''}
                  onChange={(e) => setNewQty(parseInt(e.target.value) || 0)}
                  className="px-3 py-2.5 bg-white border border-slate-100 rounded-xl text-xs focus:outline-none focus:border-primary font-bold text-center shadow-sm"
                />
                <input 
                  type="number" 
                  placeholder="Price" 
                  value={newPrice || ''}
                  onChange={(e) => setNewPrice(parseFloat(e.target.value) || 0)}
                  className="px-3 py-2.5 bg-white border border-slate-100 rounded-xl text-xs focus:outline-none focus:border-primary font-bold text-center shadow-sm"
                />
                <button 
                  onClick={handleAddSize}
                  className="bg-slate-900 text-white rounded-xl font-black text-[9px] uppercase tracking-widest hover:bg-black transition-all flex items-center justify-center gap-2 shadow-subtle shadow-slate-200"
                >
                  <Plus size={14} /> Add
                </button>
              </div>

              <div className="space-y-2">
                {Object.entries(formData.sizes).length === 0 ? (
                  <div className="py-8 text-center border-2 border-dashed border-slate-200 rounded-xl">
                    <p className="text-[10px] font-bold text-slate-300 uppercase tracking-widest">No sizing ledger entries</p>
                  </div>
                ) : (
                  Object.entries(formData.sizes).map(([size, qty]) => (
                    <div key={size} className="flex items-center justify-between bg-white px-4 py-3 rounded-xl border border-slate-100 group shadow-sm hover:shadow-subtle transition-all">
                      <div className="flex items-center gap-6">
                        <div className="min-w-[40px]">
                          <span className="text-[8px] font-black text-slate-300 uppercase block mb-0.5">Size</span>
                          <span className="font-black text-slate-800 text-sm tracking-tight">{size}</span>
                        </div>
                        
                        <div className="h-6 w-px bg-slate-100" />

                        <div className="flex items-center gap-3">
                          <button 
                            onClick={() => setFormData(prev => ({ ...prev, sizes: { ...prev.sizes, [size]: Math.max(0, (qty as number) - 1) } }))}
                            className="w-8 h-8 flex items-center justify-center bg-slate-50 rounded-lg text-slate-400 hover:text-red-500 transition-colors"
                          >
                            <Minus size={14} />
                          </button>
                          <div className="min-w-[30px] text-center">
                            <span className="text-[8px] font-black text-slate-300 uppercase block mb-0.5">Stock</span>
                            <span className="font-black text-slate-800 text-sm">{qty}</span>
                          </div>
                          <button 
                            onClick={() => setFormData(prev => ({ ...prev, sizes: { ...prev.sizes, [size]: (qty as number) + 1 } }))}
                            className="w-8 h-8 flex items-center justify-center bg-slate-50 rounded-lg text-slate-400 hover:text-green-500 transition-colors"
                          >
                            <Plus size={14} />
                          </button>
                        </div>

                        <div className="h-6 w-px bg-slate-100" />

                        <div>
                           <span className="text-[8px] font-black text-slate-300 uppercase block mb-0.5">Retail Price</span>
                           <div className="flex items-center gap-1 font-black text-slate-900 text-sm">
                             <span className="text-[10px] opacity-40">₱</span>
                             <input 
                                type="number"
                                value={formData.prices[size]}
                                onChange={(e) => {
                                  const val = parseFloat(e.target.value) || 0;
                                  setFormData(prev => ({ ...prev, prices: { ...prev.prices, [size]: val } }));
                                }}
                                className="w-16 bg-transparent focus:outline-none"
                             />
                           </div>
                        </div>
                      </div>
                      <button 
                        onClick={() => handleRemoveSize(size)}
                        className="p-2 text-slate-300 hover:text-red-500 transition-colors"
                      >
                        <Trash2 size={16} />
                      </button>
                    </div>
                  ))
                )}
              </div>
            </div>
          </section>
        </div>

        <div className="p-6 border-t border-slate-100 flex justify-end gap-3 bg-slate-50/30">
          <button 
            onClick={onClose}
            className="px-6 py-3 rounded-xl font-black text-[10px] text-slate-500 hover:bg-slate-100 transition-all uppercase tracking-widest"
          >
            Cancel
          </button>
          <button 
            onClick={() => onSave(formData)}
            disabled={Object.keys(formData.sizes).length === 0 || !formData.name}
            className="px-8 py-3 bg-primary text-white rounded-xl font-black text-[10px] uppercase tracking-widest hover:bg-primary-hover disabled:opacity-50 disabled:cursor-not-allowed transition-all shadow-xl shadow-primary/20"
          >
            Commit To Database
          </button>
        </div>
      </motion.div>
    </div>
  );
}

function SidebarNavItem({ icon, label, active, onClick, isCollapsed }: { icon: React.ReactNode; label: string; active: boolean; onClick: () => void; isCollapsed?: boolean }) {
  return (
    <motion.div 
      onClick={onClick}
      whileTap={{ scale: 0.97 }}
      className={cn(
        "flex items-center gap-3 px-3 py-2.5 rounded-xl cursor-pointer transition-all font-bold text-[11px] tracking-widest uppercase",
        active 
          ? "bg-accent/10 text-accent" 
          : "text-slate-400 hover:text-white hover:bg-white/5",
        isCollapsed && "justify-center px-0 mx-auto w-10 h-10"
      )}
      title={isCollapsed ? label : ""}
    >
      <div className={cn("shrink-0", active ? "text-accent" : "text-current opacity-50")}>
        {React.cloneElement(icon as React.ReactElement, { size: 18 })}
      </div>
      {!isCollapsed && <span>{label}</span>}
    </motion.div>
  );
}

function StatCard({ icon, value, label }: { icon: React.ReactNode; value: number | string; label: string }) {
  return (
    <motion.div 
      whileHover={{ y: -2 }}
      className="bg-white p-5 rounded-xl border border-slate-100 flex items-center gap-4 shadow-subtle transition-all"
    >
      <div className="w-10 h-10 bg-slate-50 text-slate-400 rounded-lg flex items-center justify-center shrink-0 border border-slate-100">
        {React.cloneElement(icon as React.ReactElement, { size: 20 })}
      </div>
      <div className="min-w-0">
        <p className="text-lg font-black text-slate-900 tracking-tight leading-none mb-1 truncate">{value}</p>
        <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest leading-none truncate">{label}</p>
      </div>
    </motion.div>
  );
}

function InventorySection({ title, icon, products, category, isAdmin, onUpdateImage, onDeleteProduct, onShowToast, onAddToCart }: { 
  title: string; 
  icon: React.ReactNode; 
  products: { [name: string]: Product }; 
  category: keyof Inventory;
  isAdmin: boolean;
  onUpdateImage: (category: keyof Inventory, name: string) => void;
  onDeleteProduct: (category: keyof Inventory, name: string) => void;
  onShowToast: (message: string, isError?: boolean) => void;
  onAddToCart: (item: CartItem) => void;
}) {
  return (
    <div>
      <div className="flex items-center gap-3 mb-6 mt-2">
        <h3 className="text-sm font-black text-slate-900 uppercase tracking-tightest">{title}</h3>
      </div>
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-4 gap-6">
        {Object.entries(products).map(([name, info]) => {
          if (info.hidden && !isAdmin) return null;
          return (
            <ProductCard 
              key={name} 
              name={name} 
              info={info} 
              category={category}
              isAdmin={isAdmin}
              onUpdateImage={onUpdateImage}
              onDeleteProduct={onDeleteProduct}
              onShowToast={onShowToast}
              onAddToCart={onAddToCart}
            />
          );
        })}
      </div>
    </div>
  );
}

interface ProductCardProps {
  key?: string;
  name: string;
  info: Product;
  category: keyof Inventory;
  isAdmin: boolean;
  onUpdateImage: (category: keyof Inventory, name: string) => void;
  onDeleteProduct: (category: keyof Inventory, name: string) => void;
  onShowToast: (message: string, isError?: boolean) => void;
  onAddToCart: (item: CartItem) => void;
}

function ProductCard({ name, info, category, isAdmin, onUpdateImage, onDeleteProduct, onShowToast, onAddToCart }: ProductCardProps) {
  const [selectedSize, setSelectedSize] = useState<string | null>(null);
  const [isExpanded, setIsExpanded] = useState(false);
  const hasStock = Object.values(info.sizes).some(qty => qty > 0);

  const handleAddToCart = (e: React.MouseEvent) => {
    e.stopPropagation();
    if (!selectedSize) {
      setIsExpanded(true);
      onShowToast("Please select a size first");
      return;
    }
    onAddToCart({
      productName: name,
      category,
      size: selectedSize,
      price: info.prices[selectedSize],
      quantity: 1
    });
  };

  const handleToggleVisibility = async (e: React.MouseEvent) => {
    e.stopPropagation();
    const productId = `${category}_${name.replace(/\s+/g, '_').toLowerCase()}`;
    try {
      await setDoc(doc(db, 'inventory', productId), {
        hidden: !info.hidden
      }, { merge: true });
      onShowToast(`${name} is now ${!info.hidden ? 'hidden' : 'visible'}`);
    } catch (error) {
      handleFirestoreError(error, OperationType.UPDATE, `inventory/${productId}`);
    }
  };

  return (
    <motion.div 
      layout
      onClick={() => setIsExpanded(!isExpanded)}
      className={cn(
        "bg-white rounded-[24px] overflow-hidden border transition-all flex flex-col h-full cursor-pointer",
        info.hidden ? "border-amber-100 opacity-60" : "border-slate-100 hover:border-primary/20 hover:shadow-xl shadow-sm"
      )}
    >
      <div className="flex p-3 md:p-5 gap-3 md:gap-5">
        <div className="w-16 h-16 md:w-20 md:h-20 bg-slate-50 rounded-[14px] md:rounded-[18px] overflow-hidden flex items-center justify-center shrink-0 border border-slate-50 relative">
          {info.imageUrl ? (
            <img 
              src={info.imageUrl} 
              alt={name} 
              className="w-full h-full object-contain"
              referrerPolicy="no-referrer"
            />
          ) : (
            <Shirt size={28} className="text-slate-200" />
          )}
          {!hasStock && (
            <div className="absolute inset-0 bg-slate-900/40 backdrop-blur-[1px] flex items-center justify-center">
               <span className="text-[8px] font-black text-white uppercase tracking-widest rotate-[-12deg] bg-red-500 px-2 rounded">Sold Out</span>
            </div>
          )}
        </div>
        
        <div className="flex-1 min-w-0 flex flex-col justify-center">
          <div className="flex justify-between items-start mb-1 gap-1 md:gap-2">
            <h4 className="font-extrabold text-slate-800 text-sm md:text-base tracking-tight leading-tight truncate">{name}</h4>
            <ChevronRight size={16} className={cn("text-slate-300 transition-transform shrink-0 md:hidden", isExpanded && "rotate-90")} />
            <ChevronRight size={16} className={cn("text-slate-300 transition-transform shrink-0 hidden md:block", isExpanded && "rotate-90")} />
          </div>
          
          <div className="text-[9px] md:text-[10px] font-black text-slate-400 uppercase tracking-widest flex items-center gap-1 md:gap-2 flex-wrap mt-0.5">
            <span className="text-primary bg-primary/5 px-1.5 md:px-2 py-0.5 rounded-lg border border-primary/10">{category}</span>
            <div className="flex items-center gap-1">
              <span className="w-1 h-1 bg-slate-200 rounded-full" />
              <span>{Object.keys(info.sizes).length} Sizes</span>
            </div>
          </div>
          
          <div className="flex justify-between items-end mt-2 md:mt-3">
            <div className="flex flex-col">
              <span className="text-[7px] md:text-[8px] font-black text-slate-400 uppercase tracking-widest leading-none">Starting at</span>
              <span className="text-sm md:text-lg font-black text-primary leading-tight">₱{Math.min(...Object.values(info.prices)).toLocaleString()}</span>
            </div>
            
            <div className={cn(
              "px-2 py-1 rounded-full text-[8px] font-black uppercase tracking-widest border",
              hasStock ? "bg-emerald-50 text-emerald-600 border-emerald-100" : "bg-red-50 text-red-500 border-red-100"
            )}>
              {hasStock ? 'Stock' : 'Sold'}
            </div>
          </div>
        </div>
      </div>

      <AnimatePresence mode="wait">
        {isExpanded && (
          <motion.div 
            initial={{ height: 0, opacity: 0 }}
            animate={{ height: 'auto', opacity: 1 }}
            exit={{ height: 0, opacity: 0 }}
            className="overflow-hidden border-t border-slate-50"
          >
            <div className="p-5 space-y-5">
              <div className="space-y-2.5">
                <div className="flex justify-between items-center px-1">
                  <span className="text-[10px] font-black text-slate-400 uppercase tracking-widest">Select Size</span>
                  {selectedSize && (
                    <span className="text-[10px] font-black text-primary uppercase bg-primary/5 px-2 rounded-md tracking-widest">
                       ₱{info.prices[selectedSize]}
                    </span>
                  )}
                </div>
                <div className="grid grid-cols-4 gap-2.5">
                  {Object.entries(info.sizes).map(([size, qty]) => (
                    <motion.button
                      key={size}
                      whileTap={qty > 0 ? { scale: 0.95 } : {}}
                      disabled={qty <= 0}
                      onClick={(e) => {
                        e.stopPropagation();
                        setSelectedSize(size);
                      }}
                      className={cn(
                        "h-12 md:h-10 rounded-xl text-[11px] md:text-[10px] font-black uppercase transition-all border flex flex-col items-center justify-center gap-0.5",
                        qty <= 0 ? "bg-slate-50 text-slate-200 border-slate-100 cursor-not-allowed grayscale" :
                        selectedSize === size ? "bg-primary text-white border-primary shadow-lg shadow-primary/20" :
                        "bg-white text-slate-600 border-slate-200 hover:border-primary/30"
                      )}
                    >
                      {size}
                      <span className={cn("text-[8px] font-bold opacity-60", selectedSize === size ? "text-white" : "")}>
                        {qty > 10 ? "In Stock" : qty > 0 ? `${qty} Left` : "Out"}
                      </span>
                    </motion.button>
                  ))}
                </div>
              </div>

              <div className="flex gap-2">
                <button
                  onClick={handleAddToCart}
                  disabled={!hasStock || !selectedSize}
                  className={cn(
                    "flex-1 py-4 md:py-3.5 rounded-2xl font-black text-[11px] md:text-[10px] uppercase tracking-widest transition-all flex items-center justify-center gap-3",
                    (!hasStock || !selectedSize) ? "bg-slate-100 text-slate-300 cursor-not-allowed" : "bg-primary text-white hover:bg-primary-hover shadow-xl shadow-primary/10"
                  )}
                >
                  <ShoppingBag size={18} />
                  Add to Bag
                </button>
              </div>

              {isAdmin && (
                <div className="flex gap-2.5 pt-4 border-t border-slate-100">
                   <button 
                    onClick={handleToggleVisibility}
                    className="flex-1 h-12 bg-slate-50 text-slate-500 rounded-xl text-[10px] font-black uppercase flex items-center justify-center gap-2 hover:bg-slate-100 border border-slate-200/50"
                  >
                    {info.hidden ? <Eye size={14} /> : <EyeOff size={14} />}
                    {info.hidden ? "Unhide" : "Hide"}
                  </button>
                  <button 
                    onClick={(e) => { e.stopPropagation(); onUpdateImage(category, name); }}
                    className="flex-1 h-12 bg-slate-50 text-slate-500 rounded-xl text-[10px] font-black uppercase flex items-center justify-center gap-2 hover:bg-slate-100 border border-slate-200/50"
                  >
                    <Edit3 size={14} /> Details
                  </button>
                </div>
              )}
            </div>
          </motion.div>
        )}
      </AnimatePresence>
    </motion.div>
  );
}

function SuccessOverlay({ message, onClose }: { message: string; onClose: () => void }) {
  useEffect(() => {
    const timer = setTimeout(onClose, 3000);
    return () => clearTimeout(timer);
  }, [onClose]);

  return (
    <motion.div
      initial={{ opacity: 0, y: -20, x: 20 }}
      animate={{ opacity: 1, y: 0, x: 0 }}
      exit={{ opacity: 0, y: -20, x: 20 }}
      className="fixed top-8 right-8 z-[500] bg-white rounded-2xl p-4 shadow-modal border border-slate-200 flex items-center gap-4 min-w-[300px]"
    >
      <div className="w-10 h-10 bg-accent rounded-xl flex items-center justify-center shrink-0 shadow-lg shadow-accent/20">
        <Check size={20} className="text-white" strokeWidth={3} />
      </div>
      <div className="flex-1">
        <p className="text-sm font-bold text-slate-800 leading-tight">{message}</p>
      </div>
      <button 
        onClick={onClose}
        className="p-2 hover:bg-slate-50 rounded-lg text-slate-400 transition-colors"
      >
        <X size={16} />
      </button>
    </motion.div>
  );
}

interface ConfirmationModalProps {
  isOpen: boolean;
  title: string;
  message: string;
  onConfirm: () => void;
  onCancel: () => void;
}

function ConfirmationModal({ isOpen, title, message, onConfirm, onCancel }: ConfirmationModalProps) {
  if (!isOpen) return null;
  return (
    <AnimatePresence>
      <motion.div
        initial={{ opacity: 0 }}
        animate={{ opacity: 1 }}
        exit={{ opacity: 0 }}
        className="fixed inset-0 z-[300] flex items-center justify-center bg-slate-900/40 backdrop-blur-[2px] p-4"
      >
        <motion.div
          initial={{ scale: 0.95, opacity: 0, y: 20 }}
          animate={{ scale: 1, opacity: 1, y: 0 }}
          exit={{ scale: 0.95, opacity: 0, y: 20 }}
          className="bg-white rounded-2xl p-6 max-w-sm w-full shadow-modal border border-slate-200"
        >
          <div className="w-12 h-12 bg-amber-50 rounded-lg flex items-center justify-center text-amber-500 mb-4 mx-auto shadow-subtle">
            <AlertCircle size={32} />
          </div>
          <h3 className="text-xl font-bold text-slate-800 text-center mb-2">{title}</h3>
          <p className="text-slate-500 text-center text-sm mb-8 leading-relaxed">{message}</p>
          
          <div className="flex gap-3">
            <button
              onClick={onCancel}
              className="flex-1 py-3.5 rounded-lg font-bold text-sm text-slate-600 bg-slate-100 hover:bg-slate-200 transition-all"
            >
              Cancel
            </button>
            <button
              onClick={() => {
                onConfirm();
                onCancel();
              }}
              className="flex-1 py-3.5 rounded-lg font-bold text-[11px] uppercase tracking-label text-white bg-primary hover:bg-primary-hover shadow-subtle transition-all"
            >
              Confirm
            </button>
          </div>
        </motion.div>
      </motion.div>
    </AnimatePresence>
  );
}

function PromptModal({ isOpen, title, message, defaultValue, onConfirm, onCancel }: {
  isOpen: boolean;
  title: string;
  message: string;
  defaultValue: string;
  onConfirm: (value: string) => void;
  onCancel: () => void;
}) {
  const [value, setValue] = useState(defaultValue);

  useEffect(() => {
    if (isOpen) setValue(defaultValue);
  }, [isOpen, defaultValue]);

  if (!isOpen) return null;

  return (
    <AnimatePresence>
      <motion.div
        initial={{ opacity: 0 }}
        animate={{ opacity: 1 }}
        exit={{ opacity: 0 }}
        className="fixed inset-0 z-[300] flex items-center justify-center bg-slate-900/40 backdrop-blur-[2px] p-4"
      >
        <motion.div
          initial={{ scale: 0.95, opacity: 0, y: 20 }}
          animate={{ scale: 1, opacity: 1, y: 0 }}
          exit={{ scale: 0.95, opacity: 0, y: 20 }}
          className="bg-white rounded-2xl p-6 max-w-sm w-full shadow-modal border border-slate-200"
        >
          <div className="w-12 h-12 bg-blue-50 rounded-lg flex items-center justify-center text-primary mb-4 mx-auto shadow-subtle">
            <Edit3 size={32} />
          </div>
          <h3 className="text-xl font-bold text-slate-800 text-center mb-2">{title}</h3>
          <p className="text-slate-500 text-center text-sm mb-6 whitespace-pre-line leading-relaxed">{message}</p>
          
          <input
            type="text"
            value={value}
            onChange={(e) => setValue(e.target.value)}
            className="w-full px-1 py-3 bg-transparent border-b border-slate-200 text-slate-800 focus:outline-none focus:border-primary transition-all mb-8 font-medium"
            placeholder="Enter value..."
            autoFocus
          />

          <div className="flex gap-3">
            <button
              onClick={onCancel}
              className="flex-1 py-3.5 rounded-lg font-bold text-sm text-slate-600 bg-slate-100 hover:bg-slate-200 transition-all"
            >
              Cancel
            </button>
            <button
              onClick={() => onConfirm(value)}
              className="flex-1 py-3.5 rounded-lg font-bold text-[11px] uppercase tracking-label text-white bg-primary hover:bg-primary-hover shadow-subtle transition-all"
            >
              Update
            </button>
          </div>
        </motion.div>
      </motion.div>
    </AnimatePresence>
  );
}

function CancellationModal({ isOpen, order, onConfirm, onCancel }: { 
  isOpen: boolean; 
  order: Order | null; 
  onConfirm: (reason: string) => void; 
  onCancel: () => void; 
}) {
  const [reason, setReason] = useState("");

  useEffect(() => {
    if (isOpen) setReason("");
  }, [isOpen]);

  if (!isOpen || !order) return null;

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (reason.trim().length < 5) {
      alert("Please provide a more detailed reason (at least 5 characters)");
      return;
    }
    onConfirm(reason);
  };

  return (
    <AnimatePresence mode="wait">
      <motion.div
        initial={{ opacity: 0 }}
        animate={{ opacity: 1 }}
        exit={{ opacity: 0 }}
        className="fixed inset-0 z-[300] flex items-center justify-center bg-slate-900/60 backdrop-blur-sm p-4"
      >
        <motion.div
          initial={{ scale: 0.95, opacity: 0, y: 20 }}
          animate={{ scale: 1, opacity: 1, y: 0 }}
          exit={{ scale: 0.95, opacity: 0, y: 20 }}
          className="bg-white rounded-[32px] p-8 max-w-md w-full shadow-2xl border border-slate-100"
        >
          <div className="w-16 h-16 bg-red-50 rounded-2xl flex items-center justify-center text-red-500 mb-6 mx-auto">
            <XCircle size={32} />
          </div>
          
          <h3 className="text-2xl font-black text-slate-900 text-center mb-2 tracking-tight">Cancel Order?</h3>
          <p className="text-slate-500 text-center text-sm mb-6 font-medium">
            Order #{order.id.slice(-6)} will be cancelled. To proceed, please tell us why you no longer want this order.
          </p>
          
          <form onSubmit={handleSubmit} className="space-y-6">
            <div className="space-y-2">
              <label className="text-[10px] font-black uppercase tracking-widest text-slate-400 ml-1">Reason for Cancellation</label>
              <textarea
                value={reason}
                onChange={(e) => setReason(e.target.value)}
                autoFocus
                placeholder="Ex. I ordered the wrong size..."
                className="w-full px-4 py-4 bg-slate-50 border border-slate-100 rounded-2xl text-slate-800 focus:outline-none focus:ring-2 focus:ring-primary/20 focus:bg-white transition-all min-h-[120px] font-medium resize-none shadow-inner"
              />
            </div>
            
            <div className="flex gap-3">
              <button
                type="button"
                onClick={onCancel}
                className="flex-1 py-4 rounded-xl font-black text-[11px] uppercase tracking-widest text-slate-500 bg-slate-100 hover:bg-slate-200 transition-all"
              >
                Go Back
              </button>
              <button
                type="submit"
                disabled={reason.trim().length < 5}
                className="flex-1 py-4 rounded-xl font-black text-[11px] uppercase tracking-widest text-white bg-red-500 hover:bg-red-600 shadow-lg shadow-red-200 transition-all disabled:opacity-50 disabled:grayscale"
              >
                Cancel Order
              </button>
            </div>
          </form>
        </motion.div>
      </motion.div>
    </AnimatePresence>
  );
}

function calculateTotalInStock(inventory: Inventory) {
  let count = 0;
  [inventory.college, inventory.highschool, inventory.accessories].forEach(section => {
    Object.values(section).forEach(product => {
      Object.values(product.sizes).forEach(qty => {
        if (qty > 0) count++;
      });
    });
  });
  return count;
}

function calculateTotalVariants(inventory: Inventory) {
  let count = 0;
  [inventory.college, inventory.highschool, inventory.accessories].forEach(section => {
    Object.values(section).forEach(product => {
      count += Object.keys(product.sizes).length;
    });
  });
  return count;
}

function calculateLowStock(inventory: Inventory) {
  let count = 0;
  [inventory.college, inventory.highschool, inventory.accessories].forEach(section => {
    Object.values(section).forEach(product => {
      Object.values(product.sizes).forEach(qty => {
        if (qty > 0 && qty < 10) count++;
      });
    });
  });
  return count;
}

export default function AppWithErrorBoundary() {
  return (
    <ErrorBoundary>
      <App />
    </ErrorBoundary>
  );
}
