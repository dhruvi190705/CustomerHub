import { useEffect, useState } from "react";
import * as XLSX from "xlsx";
import {
  BarChart,
  Bar,
  LineChart,
  Line,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
  Legend,
  ResponsiveContainer,
} from "recharts";
import "./App.css";

const today = new Date().toISOString().slice(0, 10);

const makeId = (prefix) =>
  `${prefix}-${Date.now()}-${Math.floor(Math.random() * 9999)}`;

const money = (value) =>
  `₹${Number(value || 0).toLocaleString("en-IN", {
    maximumFractionDigits: 0,
  })}`;

const emptyProduct = {
  name: "",
  category: "",
  brand: "",
  sku: "",
  size: "",
  color: "",
  purchasePrice: "",
  sellingPrice: "",
  stock: "",
  lowStock: 5,
};

const emptyCustomer = {
  name: "",
  mobile: "",
  email: "",
  address: "",
};

function App() {
  const [page, setPage] = useState("dashboard");
  const [search, setSearch] = useState("");
  const [lastInvoice, setLastInvoice] = useState(null);

  const [products, setProducts] = useState(
    () => JSON.parse(localStorage.getItem("shop_products") || "[]")
  );

  const [customers, setCustomers] = useState(
    () => JSON.parse(localStorage.getItem("shop_customers") || "[]")
  );

  const [sales, setSales] = useState(
    () => JSON.parse(localStorage.getItem("shop_sales") || "[]")
  );

  const [purchases, setPurchases] = useState(
    () => JSON.parse(localStorage.getItem("shop_purchases") || "[]")
  );

  const [expenses, setExpenses] = useState(
    () => JSON.parse(localStorage.getItem("shop_expenses") || "[]")
  );

  const [payments, setPayments] = useState(
    () => JSON.parse(localStorage.getItem("shop_payments") || "[]")
  );

  const [returns, setReturns] = useState(
    () => JSON.parse(localStorage.getItem("shop_returns") || "[]")
  );

  const [productForm, setProductForm] = useState(emptyProduct);
  const [customerForm, setCustomerForm] = useState(emptyCustomer);

  const [editingProduct, setEditingProduct] = useState(null);
  const [editingCustomer, setEditingCustomer] = useState(null);

  const [saleForm, setSaleForm] = useState({
    customerId: "",
    productId: "",
    quantity: 1,
    price: "",
    discount: 0,
    payment: "Cash",
    date: today,
    paid: "",
  });

  const [cart, setCart] = useState([]);
  const [productSearch, setProductSearch] = useState("");
  const [saleDiscount, setSaleDiscount] = useState(0);

  const [purchaseForm, setPurchaseForm] = useState({
    supplier: "",
    productId: "",
    quantity: "",
    price: "",
    date: today,
  });

  const [returnForm, setReturnForm] = useState({
    saleId: "",
    quantity: 1,
    reason: "",
    date: today,
  });

  const [expenseForm, setExpenseForm] = useState({
    title: "",
    amount: "",
    date: today,
  });

  const [paymentForm, setPaymentForm] = useState({
    customerId: "",
    amount: "",
    mode: "Cash",
    note: "",
    date: today,
  });

  /* ================= SAVE ================= */

  useEffect(() => {
    localStorage.setItem("shop_products", JSON.stringify(products));
  }, [products]);

  useEffect(() => {
    localStorage.setItem("shop_customers", JSON.stringify(customers));
  }, [customers]);

  useEffect(() => {
    localStorage.setItem("shop_sales", JSON.stringify(sales));
  }, [sales]);

  useEffect(() => {
    localStorage.setItem("shop_purchases", JSON.stringify(purchases));
  }, [purchases]);

  useEffect(() => {
    localStorage.setItem("shop_expenses", JSON.stringify(expenses));
  }, [expenses]);

  useEffect(() => {
    localStorage.setItem("shop_payments", JSON.stringify(payments));
  }, [payments]);

  useEffect(() => {
    localStorage.setItem("shop_returns", JSON.stringify(returns));
  }, [returns]);

  /* ================= INVOICE ================= */

  const printInvoice = (sale) => {
    if (!sale) return;
    const invoiceNo = sale.invoiceNo || sale.id;
    const invoiceSales = sale.items?.length
      ? sale.items
      : sales.filter((s) => (s.invoiceNo || s.id) === invoiceNo);
    const first = invoiceSales[0] || sale;
    const customer = customers.find((c) => c.id === first.customerId);
    const subtotal = invoiceSales.reduce((sum, s) => sum + Number(s.quantity || 0) * Number(s.price || 0), 0);
    const total = sale.invoiceTotal ?? invoiceSales.reduce((sum, s) => sum + Number(s.total || 0), 0);
    const paid = sale.invoicePaid ?? invoiceSales.reduce((sum, s) => sum + Number(s.paid || 0), 0);
    const due = sale.invoiceDue ?? invoiceSales.reduce((sum, s) => sum + Number(s.due || 0), 0);
    const discount = sale.invoiceDiscount ?? Math.max(0, subtotal - total);
    const win = window.open("", "_blank", "width=900,height=750");
    if (!win) { alert("Popup blocked. Browser ma popup allow karo."); return; }
    win.document.write(`
      <!doctype html><html><head><title>Invoice ${invoiceNo}</title>
      <style>body{font-family:Arial,sans-serif;padding:30px;color:#111} .top{display:flex;justify-content:space-between;border-bottom:2px solid #222;padding-bottom:15px;margin-bottom:20px}.muted{color:#666}.box{border:1px solid #ddd;padding:12px;border-radius:8px;margin-bottom:18px}table{width:100%;border-collapse:collapse;margin-top:20px}th,td{padding:10px;border-bottom:1px solid #ddd;text-align:left}.row{display:flex;justify-content:space-between;margin:8px 0}.total{font-size:22px;font-weight:bold;border-top:2px solid #222;padding-top:12px}@media print{body{padding:10px}}</style>
      </head><body>
      <div class="top"><div><h1 style="margin:0">ShopFlow</h1><div class="muted">Business Management</div></div><div><b>INVOICE</b><br/>${invoiceNo}<br/>${first.date}</div></div>
      <div class="box"><b>Customer</b><br/>${customer?.name || first.customerName || "Walk-in Customer"}${customer?.mobile ? `<br/>${customer.mobile}` : ""}${customer?.address ? `<br/>${customer.address}` : ""}</div>
      <table><thead><tr><th>Product</th><th>SKU</th><th>Qty</th><th>Price</th><th>Total</th></tr></thead><tbody>
      ${invoiceSales.map((s) => `<tr><td>${s.productName}</td><td>${s.sku || "-"}</td><td>${s.quantity}</td><td>${money(s.price)}</td><td>${money(s.total)}</td></tr>`).join("")}
      </tbody></table>
      <div class="row"><span>Subtotal</span><b>${money(subtotal)}</b></div><div class="row"><span>Discount</span><b>${money(discount)}</b></div><div class="row"><span>Payment</span><b>${first.payment || "Cash"}</b></div><div class="row"><span>Paid</span><b>${money(paid)}</b></div><div class="row"><span>Due</span><b>${money(due)}</b></div><div class="row total"><span>Grand Total</span><span>${money(total)}</span></div>
      <p style="margin-top:35px;text-align:center">Thank you for shopping with us.</p><script>window.onload=()=>window.print()</script></body></html>`);
    win.document.close();
  };

  /* ================= PRODUCTS ================= */

  const saveProduct = (e) => {
    e.preventDefault();

    if (
      !productForm.name ||
      !productForm.sellingPrice
    ) {
      alert(
        "Product Name અને Selling Price જરૂરી છે."
      );
      return;
    }

    const data = {
      ...productForm,

      purchasePrice: Number(
        productForm.purchasePrice || 0
      ),

      sellingPrice: Number(
        productForm.sellingPrice || 0
      ),

      stock: Number(productForm.stock || 0),

      lowStock: Number(
        productForm.lowStock || 5
      ),
    };

    if (editingProduct) {
      setProducts(
        products.map((p) =>
          p.id === editingProduct
            ? { ...p, ...data }
            : p
        )
      );

      setEditingProduct(null);
    } else {
      setProducts([
        ...products,
        {
          id: makeId("P"),
          ...data,
        },
      ]);
    }

    setProductForm(emptyProduct);
  };

  const editProduct = (p) => {
    setEditingProduct(p.id);

    setProductForm({
      name: p.name,
      category: p.category || "",
      brand: p.brand || "",
      sku: p.sku || "",
      size: p.size || "",
      color: p.color || "",
      purchasePrice: p.purchasePrice,
      sellingPrice: p.sellingPrice,
      stock: p.stock,
      lowStock: p.lowStock ?? 5,
    });

    setPage("products");
  };

  const deleteProduct = (productId) => {
    if (
      window.confirm(
        "આ product delete કરવો છે?"
      )
    ) {
      setProducts(
        products.filter(
          (p) => p.id !== productId
        )
      );
    }
  };

  /* ================= CUSTOMERS ================= */

  const saveCustomer = (e) => {
    e.preventDefault();

    if (!customerForm.name) {
      alert("Customer Name જરૂરી છે.");
      return;
    }

    if (editingCustomer) {
      setCustomers(
        customers.map((c) =>
          c.id === editingCustomer
            ? {
                ...c,
                ...customerForm,
              }
            : c
        )
      );

      setEditingCustomer(null);
    } else {
      setCustomers([
        ...customers,
        {
          id: makeId("C"),
          ...customerForm,
        },
      ]);
    }

    setCustomerForm(emptyCustomer);
  };

  const editCustomer = (customer) => {
    setEditingCustomer(customer.id);

    setCustomerForm({
      name: customer.name,
      mobile: customer.mobile || "",
      email: customer.email || "",
      address: customer.address || "",
    });

    setPage("customers");
  };

  const deleteCustomer = (customerId) => {
    if (
      window.confirm(
        "Customer delete કરવો છે?\nજૂની sales history delete નહીં થાય."
      )
    ) {
      setCustomers(
        customers.filter(
          (c) => c.id !== customerId
        )
      );
    }
  };

  /* ================= SALE ================= */

  /* ================= SALE / POS CART ================= */

  const addToCart = () => {
    const product = products.find((p) => p.id === saleForm.productId);
    const qty = Number(saleForm.quantity || 0);
    const price = Number(saleForm.price || product?.sellingPrice || 0);

    if (!product) {
      alert("Product select કરો.");
      return;
    }
    if (qty <= 0 || price <= 0) {
      alert("Quantity અને Price સાચી નાખો.");
      return;
    }

    const existingQty = cart
      .filter((x) => x.productId === product.id)
      .reduce((sum, x) => sum + Number(x.quantity || 0), 0);

    if (existingQty + qty > Number(product.stock || 0)) {
      alert(`આ productનો available stock ${product.stock} છે.`);
      return;
    }

    setCart((prev) => {
      const existing = prev.find((x) => x.productId === product.id);
      if (existing) {
        return prev.map((x) =>
          x.productId === product.id
            ? { ...x, quantity: Number(x.quantity) + qty, price }
            : x
        );
      }
      return [
        ...prev,
        {
          id: makeId("CART"),
          productId: product.id,
          productName: product.name,
          sku: product.sku || "",
          quantity: qty,
          price,
          purchasePrice: Number(product.purchasePrice || 0),
        },
      ];
    });

    setSaleForm((prev) => ({ ...prev, productId: "", quantity: 1, price: "" }));
    setProductSearch("");
  };

  const updateCartQty = (id, nextQty) => {
    const item = cart.find((x) => x.id === id);
    if (!item) return;
    const product = products.find((p) => p.id === item.productId);
    const qty = Math.max(1, Number(nextQty || 1));
    const otherQty = cart
      .filter((x) => x.productId === item.productId && x.id !== id)
      .reduce((sum, x) => sum + Number(x.quantity || 0), 0);
    if (product && otherQty + qty > Number(product.stock || 0)) {
      alert(`આ productનો stock માત્ર ${product.stock} છે.`);
      return;
    }
    setCart((prev) => prev.map((x) => x.id === id ? { ...x, quantity: qty } : x));
  };

  const removeFromCart = (id) => {
    setCart((prev) => prev.filter((x) => x.id !== id));
  };

  const clearCart = () => {
    if (!cart.length) return;
    if (window.confirm("Current bill clear કરવો છે?")) {
      setCart([]);
      setSaleDiscount(0);
      setSaleForm((prev) => ({ ...prev, paid: "" }));
    }
  };

  const saveSale = (e) => {
    e.preventDefault();

    if (!cart.length) {
      alert("પહેલા product bill માં add કરો.");
      return;
    }

    const customer = customers.find((c) => c.id === saleForm.customerId);
    const subtotal = cart.reduce((sum, item) => sum + Number(item.quantity) * Number(item.price), 0);
    const discount = Math.max(0, Math.min(subtotal, Number(saleDiscount || 0)));
    const total = Math.max(0, subtotal - discount);
    const paid = saleForm.customerId? Math.min(
      total,
      saleForm.paid === "" ? total : Math.max(0, Number(saleForm.paid))
    ): total;
    const due = Math.max(0, total - paid);
    const invoiceNo = `INV-${Date.now().toString().slice(-8)}`;
    const saleIds = [];

    const newSales = cart.map((item) => {
      const lineSubtotal = Number(item.quantity) * Number(item.price);
      const lineDiscount = subtotal > 0 ? (discount * lineSubtotal) / subtotal : 0;
      const lineTotal = Math.max(0, lineSubtotal - lineDiscount);
      const linePaid = total > 0 ? (paid * lineTotal) / total : 0;
      const lineDue = Math.max(0, lineTotal - linePaid);
      const id = makeId("S");
      saleIds.push(id);
      return {
        id, invoiceNo, customerId: saleForm.customerId,
        customerName: customer?.name || "Walk-in Customer",
        productId: item.productId, productName: item.productName,
        quantity: Number(item.quantity), price: Number(item.price),
        discount: lineDiscount, total: lineTotal,
        payment: saleForm.payment, paid: linePaid, due: lineDue,
        date: saleForm.date, purchasePrice: Number(item.purchasePrice || 0),
      };
    });

    setSales((prev) => [...prev, ...newSales]);
    setProducts((prev) => prev.map((p) => {
      const sold = cart.filter((x) => x.productId === p.id).reduce((sum, x) => sum + Number(x.quantity || 0), 0);
      return sold ? { ...p, stock: Math.max(0, Number(p.stock || 0) - sold) } : p;
    }));

    const firstSale = { ...newSales[0], items: newSales, invoiceTotal: total, invoiceDiscount: discount, invoicePaid: paid, invoiceDue: due };
    setLastInvoice(firstSale);
    setCart([]);
    setSaleDiscount(0);
    setSaleForm({ customerId: "", productId: "", quantity: 1, price: "", discount: 0, payment: "Cash", date: today, paid: "" });
  };

  const deleteSale = (saleId) => {
    if (
      !window.confirm(
        "આ sale delete કરવી છે?"
      )
    )
      return;

    const sale = sales.find(
      (s) => s.id === saleId
    );

    if (sale) {
      setProducts(
        products.map((p) =>
          p.id === sale.productId
            ? {
                ...p,
                stock:
                  Number(p.stock) +
                  Number(
                    sale.quantity
                  ),
              }
            : p
        )
      );
    }

    setSales(
      sales.filter(
        (s) => s.id !== saleId
      )
    );
  };

  /* ================= PURCHASE ================= */

  const savePurchase = (e) => {
    e.preventDefault();

    const product = products.find(
      (p) =>
        p.id === purchaseForm.productId
    );

    if (
      !purchaseForm.supplier ||
      !product ||
      !purchaseForm.quantity ||
      !purchaseForm.price
    ) {
      alert(
        "બધી details નાખો."
      );
      return;
    }

    const qty = Number(
      purchaseForm.quantity
    );

    const price = Number(
      purchaseForm.price
    );

    setPurchases([
      ...purchases,
      {
        id: makeId("PUR"),

        supplier:
          purchaseForm.supplier,

        productId:
          product.id,

        productName:
          product.name,

        quantity: qty,

        price,

        total: qty * price,

        date:
          purchaseForm.date,
      },
    ]);

    setProducts(
      products.map((p) =>
        p.id === product.id
          ? {
              ...p,
              stock:
                Number(p.stock) + qty,
            }
          : p
      )
    );

    setPurchaseForm({
      supplier: "",
      productId: "",
      quantity: "",
      price: "",
      date: today,
    });
  };

  const deletePurchase = (
    purchaseId
  ) => {
    if (
      !window.confirm(
        "આ purchase delete કરવી છે?"
      )
    )
      return;

    const purchase =
      purchases.find(
        (p) =>
          p.id === purchaseId
      );

    if (purchase) {
      setProducts(
        products.map((p) =>
          p.id ===
          purchase.productId
            ? {
                ...p,
                stock: Math.max(
                  0,
                  Number(p.stock) -
                    Number(
                      purchase.quantity
                    )
                ),
              }
            : p
        )
      );
    }

    setPurchases(
      purchases.filter(
        (p) =>
          p.id !== purchaseId
      )
    );
  };

  /* ================= EXPENSE ================= */

  const saveExpense = (e) => {
    e.preventDefault();

    if (
      !expenseForm.title ||
      !expenseForm.amount
    ) {
      alert(
        "Expense details નાખો."
      );
      return;
    }

    setExpenses([
      ...expenses,
      {
        id: makeId("EXP"),
        title:
          expenseForm.title,
        amount:
          Number(
            expenseForm.amount
          ),
        date:
          expenseForm.date,
      },
    ]);

    setExpenseForm({
      title: "",
      amount: "",
      date: today,
    });
  };

  const deleteExpense = (
    expenseId
  ) => {
    if (
      window.confirm(
        "આ expense delete કરવો છે?"
      )
    ) {
      setExpenses(
        expenses.filter(
          (e) =>
            e.id !== expenseId
        )
      );
    }
  };

  /* ================= KHATA / PAYMENT ================= */

  const customerSales = (customerId) =>
    sales
      .filter(
        (s) =>
          s.customerId === customerId
      )
      .reduce(
        (sum, s) =>
          sum + Number(s.total || 0),
        0
      );

  const customerPaidFromSales = (
    customerId
  ) =>
    sales
      .filter(
        (s) =>
          s.customerId === customerId
      )
      .reduce(
        (sum, s) =>
          sum + Number(s.paid || 0),
        0
      );

  const customerPayments = (
    customerId
  ) =>
    payments
      .filter(
        (p) =>
          p.customerId === customerId
      )
      .reduce(
        (sum, p) =>
          sum + Number(p.amount || 0),
        0
      );

  const customerDue = (
    customerId
  ) => {
    const total =
      customerSales(customerId);

    const paid =
      customerPaidFromSales(
        customerId
      ) +
      customerPayments(
        customerId
      );

    return Math.max(
      0,
      total - paid
    );
  };

  const totalCustomerDue =
    customers.reduce(
      (sum, c) =>
        sum +
        customerDue(c.id),
      0
    );

  const savePayment = (e) => {
    e.preventDefault();

    if (
      !paymentForm.customerId ||
      !paymentForm.amount
    ) {
      alert(
        "Customer અને amount નાખો."
      );
      return;
    }

    const amount = Number(
      paymentForm.amount
    );

    const due = customerDue(
      paymentForm.customerId
    );

    if (amount <= 0) {
      alert(
        "Amount સાચી નાખો."
      );
      return;
    }

    if (amount > due) {
      alert(
        `Customer due માત્ર ${money(
          due
        )} છે.`
      );
      return;
    }

    setPayments([
      ...payments,
      {
        id: makeId("PAY"),

        customerId:
          paymentForm.customerId,

        amount,

        mode:
          paymentForm.mode,

        note:
          paymentForm.note,

        date:
          paymentForm.date,
      },
    ]);

    setPaymentForm({
      customerId: "",
      amount: "",
      mode: "Cash",
      note: "",
      date: today,
    });

    alert(
      "Payment successfully added."
    );
  };

  /* ================= SALES RETURN ================= */

  const saveReturn = (e) => {
    e.preventDefault();
    const sale = sales.find((s) => s.id === returnForm.saleId);
    if (!sale) {
      alert("Sale select karo.");
      return;
    }

    const alreadyReturned = returns
      .filter((r) => r.saleId === sale.id)
      .reduce((sum, r) => sum + Number(r.quantity || 0), 0);

    const qty = Number(returnForm.quantity || 0);
    const remaining = Number(sale.quantity || 0) - alreadyReturned;

    if (qty <= 0 || qty > remaining) {
      alert(`Maximum return quantity ${remaining} che.`);
      return;
    }

    const refund = (Number(sale.total || 0) / Number(sale.quantity || 1)) * qty;
    const newReturn = {
      id: makeId("RET"),
      saleId: sale.id,
      invoiceNo: sale.invoiceNo || sale.id,
      customerName: sale.customerName,
      productId: sale.productId,
      productName: sale.productName,
      quantity: qty,
      refund,
      reason: returnForm.reason || "Customer Return",
      date: returnForm.date,
    };

    setReturns([...returns, newReturn]);
    setProducts(products.map((p) =>
      p.id === sale.productId
        ? { ...p, stock: Number(p.stock || 0) + qty }
        : p
    ));

    setReturnForm({ saleId: "", quantity: 1, reason: "", date: today });
    alert(`Return saved. Refund ${money(refund)}.`);
  };

  const deleteReturn = (returnId) => {
    if (!window.confirm("Aa return delete karvi che?")) return;
    const ret = returns.find((r) => r.id === returnId);
    if (ret) {
      setProducts(products.map((p) =>
        p.id === ret.productId
          ? { ...p, stock: Math.max(0, Number(p.stock || 0) - Number(ret.quantity || 0)) }
          : p
      ));
    }
    setReturns(returns.filter((r) => r.id !== returnId));
  };

  /* ================= CALCULATIONS ================= */

  const grossSales =
    sales.reduce((sum, s) => sum + Number(s.total || 0), 0);

  const totalReturns =
    returns.reduce((sum, r) => sum + Number(r.refund || 0), 0);

  const totalSales = Math.max(0, grossSales - totalReturns);

  const totalPurchases =
    purchases.reduce(
      (sum, p) =>
        sum + Number(p.total || 0),
      0
    );

  const totalExpenses =
    expenses.reduce(
      (sum, e) =>
        sum + Number(e.amount || 0),
      0
    );

  const totalPaid =
    sales.reduce(
      (sum, s) =>
        sum + Number(s.paid || 0),
      0
    ) +
    payments.reduce(
      (sum, p) =>
        sum + Number(p.amount || 0),
      0
    );

  const totalDue = Math.max(
    0,
    totalSales - totalPaid
  );

  const costMap = {};

  purchases.forEach((p) => {
    if (!costMap[p.productId]) {
      costMap[p.productId] = {
        qty: 0,
        total: 0,
      };
    }

    costMap[p.productId].qty +=
      Number(p.quantity);

    costMap[p.productId].total +=
      Number(p.total);
  });

  const totalCOGS =
    sales.reduce(
      (sum, s) => {
        const product =
          products.find(
            (p) =>
              p.id === s.productId
          );

        const data =
          costMap[s.productId];

        const cost =
          data && data.qty
            ? data.total /
              data.qty
            : Number(
                product?.purchasePrice ||
                  0
              );

        return (
          sum +
          Number(s.quantity) *
            cost
        );
      },
      0
    );

  const profit =
    totalSales -
    totalCOGS -
    totalExpenses;

  const todaySales =
    sales
      .filter(
        (s) =>
          s.date === today
      )
      .reduce(
        (sum, s) =>
          sum +
          Number(s.total || 0),
        0
      );

  const lowStockProducts =
    products.filter(
      (p) =>
        Number(p.stock) <=
        Number(
          p.lowStock ?? 5
        )
    );

  const stockUnits =
    products.reduce(
      (sum, p) =>
        sum +
        Number(p.stock || 0),
      0
    );

  /* ================= REPORT ================= */

  const months = [
    "Jan",
    "Feb",
    "Mar",
    "Apr",
    "May",
    "Jun",
    "Jul",
    "Aug",
    "Sep",
    "Oct",
    "Nov",
    "Dec",
  ];

  const monthlyData =
    months.map(
      (month, index) => {
        const m =
          String(index + 1)
            .padStart(2, "0");

        const monthSales =
          sales
            .filter(
              (s) =>
                s.date?.slice(
                  5,
                  7
                ) === m
            )
            .reduce(
              (sum, s) =>
                sum +
                Number(
                  s.total || 0
                ),
              0
            );

        const monthExpenses =
          expenses
            .filter(
              (e) =>
                e.date?.slice(
                  5,
                  7
                ) === m
            )
            .reduce(
              (sum, e) =>
                sum +
                Number(
                  e.amount || 0
                ),
              0
            );

        const monthCost =
          sales
            .filter(
              (s) =>
                s.date?.slice(
                  5,
                  7
                ) === m
            )
            .reduce(
              (sum, s) => {
                const product =
                  products.find(
                    (p) =>
                      p.id ===
                      s.productId
                  );

                const data =
                  costMap[
                    s.productId
                  ];

                const cost =
                  data &&
                  data.qty
                    ? data.total /
                      data.qty
                    : Number(
                        product?.purchasePrice ||
                          0
                      );

                return (
                  sum +
                  Number(
                    s.quantity
                  ) *
                    cost
                );
              },
              0
            );

        return {
          month,
          sales:
            monthSales,
          profit:
            monthSales -
            monthCost -
            monthExpenses,
        };
      }
    );

  const productReport =
    products.map((p) => {
      const sold =
        sales
          .filter(
            (s) =>
              s.productId === p.id
          )
          .reduce(
            (sum, s) =>
              sum +
              Number(
                s.quantity || 0
              ),
            0
          );

      const saleAmount =
        sales
          .filter(
            (s) =>
              s.productId === p.id
          )
          .reduce(
            (sum, s) =>
              sum +
              Number(
                s.total || 0
              ),
            0
          );

      const data =
        costMap[p.id];

      const cost =
        data && data.qty
          ? data.total /
            data.qty
          : Number(
              p.purchasePrice ||
                0
            );

      return {
        name: p.name,
        sold,
        sales:
          saleAmount,
        profit:
          saleAmount -
          sold * cost,
        stock: p.stock,
      };
    });

  const topProducts =
    [...productReport]
      .sort(
        (a, b) =>
          b.sales - a.sales
      )
      .slice(0, 8);

  const topCustomers =
    customers
      .map((c) => ({
        name: c.name,
        sales:
          customerSales(
            c.id
          ),
      }))
      .filter(
        (c) =>
          c.sales > 0
      )
      .sort(
        (a, b) =>
          b.sales - a.sales
      )
      .slice(0, 8);

  /* ================= SEARCH ================= */

  const filteredProducts =
    products.filter((p) =>
      `${p.name} ${p.category} ${p.brand} ${p.sku}`
        .toLowerCase()
        .includes(
          search.toLowerCase()
        )
    );

  const filteredCustomers =
    customers.filter((c) =>
      `${c.name} ${c.mobile} ${c.email}`
        .toLowerCase()
        .includes(
          search.toLowerCase()
        )
    );

  const cartSubtotal = cart.reduce((sum, item) => sum + Number(item.quantity || 0) * Number(item.price || 0), 0);
  const saleTotal = Math.max(0, cartSubtotal - Math.min(cartSubtotal, Number(saleDiscount || 0)));
  const calculatedPaid = saleForm.customerId ? Math.min(saleTotal, Number(saleForm.paid || 0)) : saleTotal;
  const calculatedDue = Math.max(0, saleTotal - calculatedPaid);

  /* ================= EXCEL IMPORT ================= */

  const importExcel = (e) => {
    const file =
      e.target.files[0];

    if (!file) return;

    const reader =
      new FileReader();

    reader.onload = (
      event
    ) => {
      try {
        const workbook =
          XLSX.read(
            event.target.result,
            {
              type: "array",
            }
          );

        workbook.SheetNames.forEach(
          (sheetName) => {
            const rows =
              XLSX.utils.sheet_to_json(
                workbook.Sheets[
                  sheetName
                ]
              );

            const sheet =
              sheetName.toLowerCase();

            if (
              sheet.includes(
                "product"
              )
            ) {
              const newProducts =
                rows.map((r) => ({
                  id:
                    r.ID ||
                    r.id ||
                    makeId("P"),

                  name:
                    r["Product Name"] ||
                    r.Product ||
                    r.Name ||
                    "",

                  category:
                    r.Category ||
                    "",

                  brand:
                    r.Brand ||
                    "",

                  sku:
                    r.SKU ||
                    "",

                  size:
                    r.Size ||
                    "",

                  color:
                    r.Color ||
                    "",

                  purchasePrice:
                    Number(
                      r[
                        "Purchase Price"
                      ] ||
                        r.Purchase ||
                        0
                    ),

                  sellingPrice:
                    Number(
                      r[
                        "Selling Price"
                      ] ||
                        r.Selling ||
                        r.Price ||
                        0
                    ),

                  stock:
                    Number(
                      r.Stock ||
                        0
                    ),

                  lowStock:
                    Number(
                      r[
                        "Low Stock"
                      ] || 5
                    ),
                }));

              setProducts(
                (prev) => [
                  ...prev,
                  ...newProducts,
                ]
              );
            }

            if (
              sheet.includes(
                "customer"
              )
            ) {
              const newCustomers =
                rows.map((r) => ({
                  id:
                    r.ID ||
                    r.id ||
                    makeId("C"),

                  name:
                    r[
                      "Customer Name"
                    ] ||
                    r.Name ||
                    "",

                  mobile:
                    r.Mobile ||
                    r.Phone ||
                    "",

                  email:
                    r.Email ||
                    "",

                  address:
                    r.Address ||
                    "",
                }));

              setCustomers(
                (prev) => [
                  ...prev,
                  ...newCustomers,
                ]
              );
            }

            if (
              sheet === "sales"
            ) {
              const newSales =
                rows.map((r) => ({
                  id:
                    r.ID ||
                    r.id ||
                    makeId("S"),

                  invoiceNo:
                    r.InvoiceNo ||
                    `INV-${Date.now()}`,

                  customerId:
                    r.CustomerID ||
                    "",

                  customerName:
                    r[
                      "Customer Name"
                    ] ||
                    "Walk-in Customer",

                  productId:
                    r.ProductID ||
                    "",

                  productName:
                    r[
                      "Product Name"
                    ] ||
                    r.Product ||
                    "",

                  quantity:
                    Number(
                      r.Quantity ||
                        1
                    ),

                  price:
                    Number(
                      r[
                        "Selling Price"
                      ] ||
                        r.Price ||
                        0
                    ),

                  discount:
                    Number(
                      r.Discount ||
                        0
                    ),

                  total:
                    Number(
                      r.Total ||
                        r.Amount ||
                        0
                    ),

                  payment:
                    r.Payment ||
                    r[
                      "Payment Mode"
                    ] ||
                    "Cash",

                  paid:
                    Number(
                      r.Paid ||
                        r.Total ||
                        0
                    ),

                  due:
                    Number(
                      r.Due ||
                        0
                    ),

                  date:
                    r.Date ||
                    today,
                }));

              setSales(
                (prev) => [
                  ...prev,
                  ...newSales,
                ]
              );
            }

            if (
              sheet.includes(
                "purchase"
              ) ||
              sheet.includes(
                "supplier"
              )
            ) {
              const newPurchases =
                rows.map((r) => ({
                  id:
                    r.ID ||
                    r.id ||
                    makeId("PUR"),

                  supplier:
                    r.Supplier ||
                    r[
                      "Supplier Name"
                    ] ||
                    "",

                  productId:
                    r.ProductID ||
                    "",

                  productName:
                    r[
                      "Product Name"
                    ] ||
                    r.Product ||
                    "",

                  quantity:
                    Number(
                      r.Quantity ||
                        0
                    ),

                  price:
                    Number(
                      r[
                        "Purchase Price"
                      ] ||
                        r.Price ||
                        0
                    ),

                  total:
                    Number(
                      r.Total ||
                        r.Amount ||
                        0
                    ),

                  date:
                    r.Date ||
                    today,
                }));

              setPurchases(
                (prev) => [
                  ...prev,
                  ...newPurchases,
                ]
              );
            }

            if (
              sheet.includes(
                "expense"
              )
            ) {
              const newExpenses =
                rows.map((r) => ({
                  id:
                    r.ID ||
                    r.id ||
                    makeId("EXP"),

                  title:
                    r.Title ||
                    r.Expense ||
                    r.Name ||
                    "",

                  amount:
                    Number(
                      r.Amount ||
                        r.Price ||
                        0
                    ),

                  date:
                    r.Date ||
                    today,
                }));

              setExpenses(
                (prev) => [
                  ...prev,
                  ...newExpenses,
                ]
              );
            }
            if (sheet.includes("return")) {
              const newReturns = rows.map((r) => ({
                id: r.ID || r.id || makeId("RET"),
                saleId: r.SaleID || r.saleId || "",
                invoiceNo: r.InvoiceNo || "",
                customerName: r["Customer Name"] || r.Customer || "Walk-in Customer",
                productId: r.ProductID || "",
                productName: r["Product Name"] || r.Product || "",
                quantity: Number(r.Quantity || 0),
                refund: Number(r.Refund || r.Amount || 0),
                reason: r.Reason || "Customer Return",
                date: r.Date || today,
              }));
              setReturns((prev) => [...prev, ...newReturns]);
            }
          }
        );

        alert(
          "Excel Import Successfully Complete!"
        );
      } catch (error) {
        console.error(error);
        alert(
          "Excel file read કરવામાં problem આવી."
        );
      }
    };

    reader.readAsArrayBuffer(
      file
    );

    e.target.value = "";
  };

  /* ================= EXPORT ================= */

  const exportExcel = () => {
    const workbook =
      XLSX.utils.book_new();

    XLSX.utils.book_append_sheet(
      workbook,
      XLSX.utils.json_to_sheet(
        products
      ),
      "Products"
    );

    XLSX.utils.book_append_sheet(
      workbook,
      XLSX.utils.json_to_sheet(
        customers
      ),
      "Customers"
    );

    XLSX.utils.book_append_sheet(
      workbook,
      XLSX.utils.json_to_sheet(
        sales
      ),
      "Sales"
    );

    XLSX.utils.book_append_sheet(
      workbook,
      XLSX.utils.json_to_sheet(
        purchases
      ),
      "Purchases"
    );

    XLSX.utils.book_append_sheet(
      workbook,
      XLSX.utils.json_to_sheet(
        expenses
      ),
      "Expenses"
    );

    XLSX.utils.book_append_sheet(
      workbook,
      XLSX.utils.json_to_sheet(
        payments
      ),
      "Payments"
    );

    XLSX.utils.book_append_sheet(
      workbook,
      XLSX.utils.json_to_sheet(
        returns
      ),
      "Returns"
    );

    XLSX.writeFile(
      workbook,
      "ShopFlow_Backup.xlsx"
    );
  };

  /* ================= MENU ================= */

  const menu = [
    ["dashboard", "▦", "Dashboard"],
    ["billing", "＋", "New Sale"],
    ["products", "□", "Products"],
    ["customers", "♙", "Customers"],
    ["khata", "₹", "Customer Khata"],
    ["sales", "↗", "Sales"],
    ["returns", "↩", "Sales Returns"],
    ["purchases", "↓", "Purchases"],
    ["expenses", "₹", "Expenses"],
    ["reports", "◉", "Reports"],
  ];


  return (
    <div className="app">

      {/* ================= SIDEBAR ================= */}

      <aside className="sidebar">

        <div className="brand">

          <div className="brandIcon">
            S
          </div>

          <div>
            <h2>ShopFlow</h2>
            <small>
              Business Manager
            </small>
          </div>

        </div>

        <div className="navTitle">
          MAIN MENU
        </div>

        {menu.map(
          ([
            key,
            icon,
            label,
          ]) => (
            <button
              key={key}
              className={
                page === key
                  ? "navBtn active"
                  : "navBtn"
              }
              onClick={() => {
                setPage(key);
                setSearch("");
              }}
            >
              <span>
                {icon}
              </span>

              {label}
            </button>
          )
        )}

        <div className="sidebarBottom">

          <label className="importBtn">
            📥 Import Excel

            <input
              type="file"
              accept=".xlsx,.xls,.csv"
              onChange={
                importExcel
              }
              hidden
            />

          </label>

          <button
            className="exportBtn"
            onClick={
              exportExcel
            }
          >
            📤 Export Backup
          </button>

        </div>

      </aside>

      {/* ================= MAIN ================= */}

      <main className="main">

        <header className="topbar">

          <div>

            <h1>
              {
                menu.find(
                  (m) =>
                    m[0] === page
                )?.[2]
              }
            </h1>

            <p>
              Simple tools for
              your everyday shop
            </p>

          </div>

          <div className="topActions">

            <div className="today">
              📅 {today}
            </div>

            <button
              className="quickTop"
              onClick={() =>
                setPage("billing")
              }
            >
              + New Sale
            </button>

          </div>

        </header>

        {/* ================= DASHBOARD ================= */}

        {page ===
          "dashboard" && (
          <>

            <div className="welcome">

              <div>

                <h2>
                  Good day 👋
                </h2>

                <p>
                  Here's what's
                  happening in
                  your shop today.
                </p>

              </div>

              <button
                onClick={() =>
                  setPage(
                    "billing"
                  )
                }
                className="primary"
              >
                + Create Sale
              </button>

            </div>

            <div className="cards">

              <div className="stat">

                <div className="statIcon blue">
                  ₹
                </div>

                <div>
                  <span>
                    Today's Sales
                  </span>

                  <strong>
                    {money(
                      todaySales
                    )}
                  </strong>
                </div>

              </div>

              <div className="stat">

                <div className="statIcon green">
                  ↗
                </div>

                <div>
                  <span>
                    Total Sales
                  </span>

                  <strong>
                    {money(
                      totalSales
                    )}
                  </strong>
                </div>

              </div>

              <div className="stat">

                <div className="statIcon purple">
                  ◉
                </div>

                <div>
                  <span>
                    Net Profit
                  </span>

                  <strong
                    className={
                      profit >= 0
                        ? "greenText"
                        : "redText"
                    }
                  >
                    {money(
                      profit
                    )}
                  </strong>
                </div>

              </div>

              <div className="stat">

                <div className="statIcon orange">
                  □
                </div>

                <div>
                  <span>
                    Total Products
                  </span>

                  <strong>
                    {products.length}
                  </strong>
                </div>

              </div>

            </div>

            <div className="cards">

              <div className="stat">

                <div className="statIcon blue">
                  ₹
                </div>

                <div>
                  <span>
                    Customer Due
                  </span>

                  <strong className="redText">
                    {money(
                      totalCustomerDue
                    )}
                  </strong>
                </div>

              </div>

              <div className="stat">

                <div className="statIcon green">
                  ✓
                </div>

                <div>
                  <span>
                    Total Paid
                  </span>

                  <strong>
                    {money(
                      totalPaid
                    )}
                  </strong>
                </div>

              </div>

              <div className="stat">

                <div className="statIcon orange">
                  □
                </div>

                <div>
                  <span>
                    Stock Units
                  </span>

                  <strong>
                    {stockUnits}
                  </strong>
                </div>

              </div>

              <div className="stat">

                <div className="statIcon purple">
                  !
                </div>

                <div>
                  <span>
                    Low Stock
                  </span>

                  <strong>
                    {
                      lowStockProducts.length
                    }
                  </strong>
                </div>

              </div>

            </div>

            <div className="dashboardGrid">

              <div className="panel large">

                <div className="panelHead">

                  <div>
                    <h2>
                      Sales Overview
                    </h2>

                    <span>
                      Monthly performance
                    </span>
                  </div>

                </div>

                <ResponsiveContainer
                  width="100%"
                  height={310}
                >

                  <LineChart
                    data={
                      monthlyData
                    }
                  >

                    <CartesianGrid
                      strokeDasharray="3 3"
                    />

                    <XAxis
                      dataKey="month"
                    />

                    <YAxis />

                    <Tooltip />

                    <Legend />

                    <Line
                      type="monotone"
                      dataKey="sales"
                      name="Sales"
                      stroke="#2563eb"
                      strokeWidth={3}
                    />

                    <Line
                      type="monotone"
                      dataKey="profit"
                      name="Profit"
                      stroke="#16a34a"
                      strokeWidth={3}
                    />

                  </LineChart>

                </ResponsiveContainer>

              </div>

              <div className="panel">

                <div className="panelHead">

                  <div>
                    <h2>
                      Stock Alerts
                    </h2>

                    <span>
                      {
                        lowStockProducts.length
                      }{" "}
                      items need
                      attention
                    </span>
                  </div>

                </div>

                {lowStockProducts.length ===
                0 ? (
                  <div className="successBox">
                    ✓ All stock
                    levels are
                    healthy
                  </div>
                ) : (
                  <div className="alertList">

                    {lowStockProducts
                      .slice(0, 6)
                      .map(
                        (p) => (
                          <div
                            className="alertItem"
                            key={p.id}
                          >

                            <div>
                              <strong>
                                {p.name}
                              </strong>

                              <small>
                                {
                                  p.category ||
                                  "Product"
                                }
                              </small>
                            </div>

                            <b>
                              {
                                p.stock
                              }{" "}
                              left
                            </b>

                          </div>
                        )
                      )}

                  </div>
                )}

              </div>

            </div>

            <div className="dashboardGrid">

              <div className="panel">

                <div className="panelHead">

                  <div>
                    <h2>
                      Top Products
                    </h2>

                    <span>
                      Best selling
                      products
                    </span>
                  </div>

                </div>

                {topProducts.map(
                  (p, index) => (
                    <div
                      className="rankRow"
                      key={p.name}
                    >

                      <div className="rank">
                        {index + 1}
                      </div>

                      <div className="rankInfo">

                        <strong>
                          {p.name}
                        </strong>

                        <small>
                          {p.sold}{" "}
                          units sold
                        </small>

                      </div>

                      <b>
                        {money(
                          p.sales
                        )}
                      </b>

                    </div>
                  )
                )}

                {topProducts.length ===
                  0 && (
                  <div className="empty">
                    No sales yet.
                  </div>
                )}

              </div>

              <div className="panel">

                <div className="panelHead">

                  <div>
                    <h2>
                      Customer Due
                    </h2>

                    <span>
                      Customers with
                      pending amount
                    </span>
                  </div>

                </div>

                {customers
                  .map((c) => ({
                    ...c,
                    due:
                      customerDue(
                        c.id
                      ),
                  }))
                  .filter(
                    (c) =>
                      c.due > 0
                  )
                  .sort(
                    (a, b) =>
                      b.due -
                      a.due
                  )
                  .slice(0, 6)
                  .map((c) => (
                    <div
                      className="rankRow"
                      key={c.id}
                    >

                      <div className="rank">
                        ₹
                      </div>

                      <div className="rankInfo">
                        <strong>
                          {c.name}
                        </strong>

                        <small>
                          {c.mobile}
                        </small>
                      </div>

                      <b className="redText">
                        {money(
                          c.due
                        )}
                      </b>

                    </div>
                  ))}

                {totalCustomerDue ===
                  0 && (
                  <div className="successBox">
                    ✓ No customer
                    due
                  </div>
                )}

              </div>

            </div>

          </>
        )}

        {/* ================= BILLING ================= */}

        {page === "billing" && (
          <div className="billingPage">
            <div className="pageHero billingHero">
              <div><span className="eyebrow">POINT OF SALE</span><h2>New Sale</h2><p>Fast billing • Multiple products • Instant invoice</p></div>
              <div className="invoiceBadge">🧾 <span>New Invoice</span></div>
            </div>

            <form onSubmit={saveSale}>
              <div className="billingLayout">
                <div className="panel billingMain">
                  <div className="billingSearchRow">
                    <div className="field searchField">
                      <label>🔍 Search / Select Product</label>
                      <input list="billing-products" value={productSearch} placeholder="Search product name or SKU..." onChange={(e) => {
                        const value = e.target.value; setProductSearch(value);
                        const product = products.find((p) => `${p.name} ${p.sku || ""}`.toLowerCase() === value.toLowerCase());
                        if (product) setSaleForm((prev) => ({ ...prev, productId: product.id, price: product.sellingPrice }));
                      }} />
                      <datalist id="billing-products">
                        {products.map((p) => <option key={p.id} value={`${p.name}${p.sku ? ` • ${p.sku}` : ""}`}>Stock {p.stock}</option>)}
                      </datalist>
                    </div>
                    <button type="button" className="addCartBtn" onClick={addToCart}>＋ Add to Bill</button>
                  </div>

                  <div className="billingProductInputs">
                    <div className="field"><label>Product</label><select value={saleForm.productId} onChange={(e) => { const p=products.find(x=>x.id===e.target.value); setSaleForm({...saleForm,productId:e.target.value,price:p?.sellingPrice||""}); setProductSearch(p ? `${p.name}${p.sku ? ` • ${p.sku}` : ""}` : ""); }}><option value="">Select Product</option>{products.map(p=><option key={p.id} value={p.id}>{p.name}{p.sku ? ` • ${p.sku}` : ""} — Stock {p.stock}</option>)}</select></div>
                    <div className="field"><label>Quantity</label><input type="number" min="1" value={saleForm.quantity} onChange={(e)=>setSaleForm({...saleForm,quantity:e.target.value})}/></div>
                    <div className="field"><label>Selling Price</label><input type="number" min="0" value={saleForm.price} onChange={(e)=>setSaleForm({...saleForm,price:e.target.value})}/></div>
                  </div>

                  <div className="cartHeader"><h3>🛒 Current Bill <span>{cart.length} item{cart.length!==1?'s':''}</span></h3><button type="button" className="clearCartBtn" onClick={clearCart}>Clear Bill</button></div>
                  <div className="cartTableWrap">
                    {cart.length ? <table className="cartTable"><thead><tr><th>Product</th><th>Price</th><th>Qty</th><th>Amount</th><th></th></tr></thead><tbody>{cart.map(item=><tr key={item.id}><td><strong>{item.productName}</strong><small>{item.sku || "No SKU"}</small></td><td>{money(item.price)}</td><td><div className="qtyControl"><button type="button" onClick={()=>updateCartQty(item.id,Number(item.quantity)-1)}>−</button><b>{item.quantity}</b><button type="button" onClick={()=>updateCartQty(item.id,Number(item.quantity)+1)}>＋</button></div></td><td><strong>{money(Number(item.quantity)*Number(item.price))}</strong></td><td><button type="button" className="removeCartBtn" onClick={()=>removeFromCart(item.id)}>×</button></td></tr>)}</tbody></table> : <div className="emptyCart"><div>🛒</div><h3>Your bill is empty</h3><p>Select a product above and click <b>Add to Bill</b></p></div>}
                  </div>
                </div>

                <div className="panel billPanel">
                  <div className="billPanelTitle"><div><span className="eyebrow">CHECKOUT</span><h3>Bill Summary</h3></div><span className="liveDot">● LIVE</span></div>
                  <div className="field"><label>Customer</label><select value={saleForm.customerId} onChange={(e)=>setSaleForm({...saleForm,customerId:e.target.value,paid:""})}><option value="">Walk-in Customer</option>{customers.map(c=><option key={c.id} value={c.id}>{c.name}{c.mobile ? ` • ${c.mobile}` : ""}</option>)}</select></div>
                  <div className="field"><label>Bill Date</label><input type="date" value={saleForm.date} onChange={(e)=>setSaleForm({...saleForm,date:e.target.value})}/></div>
                  <div className="field"><label>Discount</label><input type="number" min="0" value={saleDiscount} onChange={(e)=>setSaleDiscount(e.target.value)} placeholder="₹ 0"/></div>
                  <div className="paymentSection"><label>Payment Mode</label><div className="paymentButtons">{["Cash","UPI","Card"].map(mode=><button type="button" key={mode} className={`payment ${saleForm.payment===mode?'active':''}`} onClick={()=>setSaleForm({...saleForm,payment:mode})}>{mode}</button>)}</div></div>
                  <div className="field"><label>Paid Amount</label><input type="number" min="0" value={saleForm.paid} onChange={(e)=>setSaleForm({...saleForm,paid:e.target.value})} placeholder={saleForm.customerId ? `Total ${money(saleTotal)}` : "Full payment"}/></div>
                  <div className="billSummaryBox"><div><span>Subtotal</span><b>{money(cartSubtotal)}</b></div><div><span>Discount</span><b className="redText">− {money(saleDiscount)}</b></div><div className="grand"><span>Grand Total</span><strong>{money(saleTotal)}</strong></div><div><span>Paid</span><b className="greenText">{money(calculatedPaid)}</b></div><div><span>Due</span><b className="redText">{money(calculatedDue)}</b></div></div>
                  <button className="checkout" type="submit">✓ Complete Sale</button>
                  <button type="button" className="secondaryBtn fullBtn" onClick={clearCart}>Cancel / Clear</button>
                </div>
              </div>
            </form>
          </div>
        )}

        {/* ================= PRODUCTS ================= */}

        {page ===
          "products" && (
          <>

            <div className="panel">

              <div className="panelHead">

                <div>
                  <h2>
                    {editingProduct
                      ? "Edit Product"
                      : "Add Product"}
                  </h2>

                  <span>
                    Manage inventory
                    and stock
                  </span>
                </div>

              </div>

              <form
                onSubmit={
                  saveProduct
                }
              >

                <div className="formGrid">

                  <div className="field">
                    <label>
                      Product Name *
                    </label>

                    <input
                      value={
                        productForm.name
                      }
                      onChange={(e) =>
                        setProductForm({
                          ...productForm,
                          name:
                            e.target.value,
                        })
                      }
                      placeholder="e.g. Product A"
                    />
                  </div>

                  <div className="field">
                    <label>
                      Category
                    </label>

                    <input
                      value={
                        productForm.category
                      }
                      onChange={(e) =>
                        setProductForm({
                          ...productForm,
                          category:
                            e.target.value,
                        })
                      }
                      placeholder="Category"
                    />
                  </div>

                  <div className="field">
                    <label>
                      Brand
                    </label>

                    <input
                      value={
                        productForm.brand
                      }
                      onChange={(e) =>
                        setProductForm({
                          ...productForm,
                          brand:
                            e.target.value,
                        })
                      }
                    />
                  </div>

                  <div className="field">
                    <label>
                      SKU / Barcode
                    </label>

                    <input
                      value={
                        productForm.sku
                      }
                      onChange={(e) =>
                        setProductForm({
                          ...productForm,
                          sku:
                            e.target.value,
                        })
                      }
                    />
                  </div>

                  <div className="field">
                    <label>
                      Size
                    </label>

                    <input
                      value={
                        productForm.size
                      }
                      onChange={(e) =>
                        setProductForm({
                          ...productForm,
                          size:
                            e.target.value,
                        })
                      }
                    />
                  </div>

                  <div className="field">
                    <label>
                      Color
                    </label>

                    <input
                      value={
                        productForm.color
                      }
                      onChange={(e) =>
                        setProductForm({
                          ...productForm,
                          color:
                            e.target.value,
                        })
                      }
                    />
                  </div>

                  <div className="field">
                    <label>
                      Purchase Price
                    </label>

                    <input
                      type="number"
                      value={
                        productForm.purchasePrice
                      }
                      onChange={(e) =>
                        setProductForm({
                          ...productForm,
                          purchasePrice:
                            e.target.value,
                        })
                      }
                    />
                  </div>

                  <div className="field">
                    <label>
                      Selling Price *
                    </label>

                    <input
                      type="number"
                      value={
                        productForm.sellingPrice
                      }
                      onChange={(e) =>
                        setProductForm({
                          ...productForm,
                          sellingPrice:
                            e.target.value,
                        })
                      }
                    />
                  </div>

                  <div className="field">
                    <label>
                      Stock
                    </label>

                    <input
                      type="number"
                      value={
                        productForm.stock
                      }
                      onChange={(e) =>
                        setProductForm({
                          ...productForm,
                          stock:
                            e.target.value,
                        })
                      }
                    />
                  </div>

                  <div className="field">
                    <label>
                      Low Stock Alert
                    </label>

                    <input
                      type="number"
                      value={
                        productForm.lowStock
                      }
                      onChange={(e) =>
                        setProductForm({
                          ...productForm,
                          lowStock:
                            e.target.value,
                        })
                      }
                    />
                  </div>

                </div>

                <button
                  className="primary"
                  type="submit"
                >
                  {editingProduct
                    ? "Update Product"
                    : "+ Add Product"}
                </button>

              </form>

            </div>

            <div className="panel">

              <div className="panelHead">

                <div>
                  <h2>
                    Products
                  </h2>

                  <span>
                    {products.length}{" "}
                    products
                  </span>
                </div>

                <input
                  className="searchInput"
                  placeholder="Search product, SKU, brand..."
                  value={search}
                  onChange={(e) =>
                    setSearch(
                      e.target.value
                    )
                  }
                />

              </div>

              <div className="tableWrap">

                <table>

                  <thead>
                    <tr>
                      <th>
                        Product
                      </th>
                      <th>
                        SKU
                      </th>
                      <th>
                        Category
                      </th>
                      <th>
                        Buy
                      </th>
                      <th>
                        Sell
                      </th>
                      <th>
                        Stock
                      </th>
                      <th>
                        Action
                      </th>
                    </tr>
                  </thead>

                  <tbody>

                    {filteredProducts.map(
                      (p) => (
                        <tr
                          key={p.id}
                        >

                          <td>
                            <b>
                              {p.name}
                            </b>
                          </td>

                          <td>
                            {p.sku ||
                              "-"}
                          </td>

                          <td>
                            {p.category ||
                              "-"}
                          </td>

                          <td>
                            {money(
                              p.purchasePrice
                            )}
                          </td>

                          <td>
                            {money(
                              p.sellingPrice
                            )}
                          </td>

                          <td>
                            <span
                              className={
                                Number(
                                  p.stock
                                ) <=
                                Number(
                                  p.lowStock
                                )
                                  ? "redText"
                                  : "greenText"
                              }
                            >
                              {p.stock}
                            </span>
                          </td>

                          <td>

                            <button
                              className="smallBtn"
                              onClick={() =>
                                editProduct(
                                  p
                                )
                              }
                            >
                              Edit
                            </button>

                            <button
                              className="dangerBtn"
                              onClick={() =>
                                deleteProduct(
                                  p.id
                                )
                              }
                            >
                              Delete
                            </button>

                          </td>

                        </tr>
                      )
                    )}

                  </tbody>

                </table>

              </div>

            </div>

          </>
        )}

        {/* ================= CUSTOMERS ================= */}

        {page ===
          "customers" && (
          <>

            <div className="panel">

              <div className="panelHead">

                <div>
                  <h2>
                    {editingCustomer
                      ? "Edit Customer"
                      : "Add Customer"}
                  </h2>
                </div>

              </div>

              <form
                onSubmit={
                  saveCustomer
                }
              >

                <div className="formGrid">

                  <div className="field">
                    <label>
                      Name *
                    </label>

                    <input
                      value={
                        customerForm.name
                      }
                      onChange={(e) =>
                        setCustomerForm({
                          ...customerForm,
                          name:
                            e.target.value,
                        })
                      }
                    />
                  </div>

                  <div className="field">
                    <label>
                      Mobile
                    </label>

                    <input
                      value={
                        customerForm.mobile
                      }
                      onChange={(e) =>
                        setCustomerForm({
                          ...customerForm,
                          mobile:
                            e.target.value,
                        })
                      }
                    />
                  </div>

                  <div className="field">
                    <label>
                      Email
                    </label>

                    <input
                      value={
                        customerForm.email
                      }
                      onChange={(e) =>
                        setCustomerForm({
                          ...customerForm,
                          email:
                            e.target.value,
                        })
                      }
                    />
                  </div>

                  <div className="field">
                    <label>
                      Address
                    </label>

                    <input
                      value={
                        customerForm.address
                      }
                      onChange={(e) =>
                        setCustomerForm({
                          ...customerForm,
                          address:
                            e.target.value,
                        })
                      }
                    />
                  </div>

                </div>

                <button
                  className="primary"
                  type="submit"
                >
                  {editingCustomer
                    ? "Update Customer"
                    : "+ Add Customer"}
                </button>

              </form>

            </div>

            <div className="panel">

              <div className="panelHead">

                <div>
                  <h2>
                    Customers
                  </h2>
                </div>

                <input
                  className="searchInput"
                  placeholder="Search customer..."
                  value={search}
                  onChange={(e) =>
                    setSearch(
                      e.target.value
                    )
                  }
                />

              </div>

              <div className="tableWrap">

                <table>

                  <thead>

                    <tr>
                      <th>Name</th>
                      <th>Mobile</th>
                      <th>Total Purchase</th>
                      <th>Due</th>
                      <th>Action</th>
                    </tr>

                  </thead>

                  <tbody>

                    {filteredCustomers.map(
                      (c) => (
                        <tr
                          key={c.id}
                        >

                          <td>
                            <b>
                              {c.name}
                            </b>
                          </td>

                          <td>
                            {c.mobile ||
                              "-"}
                          </td>

                          <td>
                            {money(
                              customerSales(
                                c.id
                              )
                            )}
                          </td>

                          <td>
                            <b className={
                              customerDue(
                                c.id
                              ) > 0
                                ? "redText"
                                : "greenText"
                            }>
                              {money(
                                customerDue(
                                  c.id
                                )
                              )}
                            </b>
                          </td>

                          <td>

                            <button
                              className="smallBtn"
                              onClick={() =>
                                editCustomer(
                                  c
                                )
                              }
                            >
                              Edit
                            </button>

                            <button
                              className="dangerBtn"
                              onClick={() =>
                                deleteCustomer(
                                  c.id
                                )
                              }
                            >
                              Delete
                            </button>

                          </td>

                        </tr>
                      )
                    )}

                  </tbody>

                </table>

              </div>

            </div>

          </>
        )}

        {/* ================= KHATA ================= */}

        {page ===
          "khata" && (
          <>

            <div className="cards">

              <div className="stat">

                <div className="statIcon red">
                  ₹
                </div>

                <div>
                  <span>
                    Total Customer Due
                  </span>

                  <strong className="redText">
                    {money(
                      totalCustomerDue
                    )}
                  </strong>
                </div>

              </div>

              <div className="stat">

                <div className="statIcon green">
                  ✓
                </div>

                <div>
                  <span>
                    Payments Collected
                  </span>

                  <strong>
                    {money(
                      totalPaid
                    )}
                  </strong>
                </div>

              </div>

            </div>

            <div className="panel">

              <div className="panelHead">

                <div>
                  <h2>
                    Collect Payment
                  </h2>

                  <span>
                    Customer પાસેથી
                    pending amount
                    collect કરો
                  </span>
                </div>

              </div>

              <form
                onSubmit={
                  savePayment
                }
              >

                <div className="formGrid">

                  <div className="field">

                    <label>
                      Customer
                    </label>

                    <select
                      value={
                        paymentForm.customerId
                      }
                      onChange={(e) =>
                        setPaymentForm({
                          ...paymentForm,
                          customerId:
                            e.target.value,
                        })
                      }
                    >

                      <option value="">
                        Select Customer
                      </option>

                      {customers.map(
                        (c) => (
                          <option
                            key={c.id}
                            value={c.id}
                          >
                            {c.name}{" "}
                            — Due:{" "}
                            {money(
                              customerDue(
                                c.id
                              )
                            )}
                          </option>
                        )
                      )}

                    </select>

                  </div>

                  <div className="field">

                    <label>
                      Amount
                    </label>

                    <input
                      type="number"
                      min="0"
                      value={
                        paymentForm.amount
                      }
                      onChange={(e) =>
                        setPaymentForm({
                          ...paymentForm,
                          amount:
                            e.target.value,
                        })
                      }
                    />

                  </div>

                  <div className="field">

                    <label>
                      Payment Mode
                    </label>

                    <select
                      value={
                        paymentForm.mode
                      }
                      onChange={(e) =>
                        setPaymentForm({
                          ...paymentForm,
                          mode:
                            e.target.value,
                        })
                      }
                    >
                      <option>
                        Cash
                      </option>
                      <option>
                        UPI
                      </option>
                      <option>
                        Card
                      </option>
                    </select>

                  </div>

                  <div className="field">

                    <label>
                      Date
                    </label>

                    <input
                      type="date"
                      value={
                        paymentForm.date
                      }
                      onChange={(e) =>
                        setPaymentForm({
                          ...paymentForm,
                          date:
                            e.target.value,
                        })
                      }
                    />

                  </div>

                  <div className="field full">

                    <label>
                      Note
                    </label>

                    <input
                      value={
                        paymentForm.note
                      }
                      onChange={(e) =>
                        setPaymentForm({
                          ...paymentForm,
                          note:
                            e.target.value,
                        })
                      }
                      placeholder="Optional note"
                    />

                  </div>

                </div>

                <button
                  className="primary"
                  type="submit"
                >
                  ✓ Collect Payment
                </button>

              </form>

            </div>

            <div className="panel">

              <div className="panelHead">

                <div>
                  <h2>
                    Customer Khata
                  </h2>

                  <span>
                    Pending amount
                    અને payment
                    status
                  </span>
                </div>

              </div>

              <div className="tableWrap">

                <table>

                  <thead>

                    <tr>
                      <th>
                        Customer
                      </th>

                      <th>
                        Mobile
                      </th>

                      <th>
                        Total Sales
                      </th>

                      <th>
                        Paid
                      </th>

                      <th>
                        Due
                      </th>

                      <th>
                        Status
                      </th>
                    </tr>

                  </thead>

                  <tbody>

                    {customers.map(
                      (c) => {

                        const salesAmount =
                          customerSales(
                            c.id
                          );

                        const paid =
                          customerPaidFromSales(
                            c.id
                          ) +
                          customerPayments(
                            c.id
                          );

                        const due =
                          customerDue(
                            c.id
                          );

                        return (
                          <tr
                            key={c.id}
                          >

                            <td>
                              <b>
                                {c.name}
                              </b>
                            </td>

                            <td>
                              {c.mobile ||
                                "-"}
                            </td>

                            <td>
                              {money(
                                salesAmount
                              )}
                            </td>

                            <td className="greenText">
                              {money(
                                paid
                              )}
                            </td>

                            <td className="redText">
                              <b>
                                {money(
                                  due
                                )}
                              </b>
                            </td>

                            <td>

                              {due > 0 ? (
                                <span className="badge danger">
                                  Pending
                                </span>
                              ) : (
                                <span className="badge success">
                                  Paid
                                </span>
                              )}

                            </td>

                          </tr>
                        );
                      }
                    )}

                  </tbody>

                </table>

              </div>

            </div>

            <div className="panel">

              <div className="panelHead">

                <div>
                  <h2>
                    Payment History
                  </h2>
                </div>

              </div>

              <div className="tableWrap">

                <table>

                  <thead>

                    <tr>
                      <th>
                        Date
                      </th>

                      <th>
                        Customer
                      </th>

                      <th>
                        Amount
                      </th>

                      <th>
                        Mode
                      </th>

                      <th>
                        Note
                      </th>
                    </tr>

                  </thead>

                  <tbody>

                    {payments
                      .slice()
                      .reverse()
                      .map(
                        (p) => {

                          const c =
                            customers.find(
                              (x) =>
                                x.id ===
                                p.customerId
                            );

                          return (
                            <tr
                              key={p.id}
                            >

                              <td>
                                {p.date}
                              </td>

                              <td>
                                <b>
                                  {c?.name ||
                                    "Unknown"}
                                </b>
                              </td>

                              <td className="greenText">
                                <b>
                                  {money(
                                    p.amount
                                  )}
                                </b>
                              </td>

                              <td>
                                {p.mode}
                              </td>

                              <td>
                                {p.note ||
                                  "-"}
                              </td>

                            </tr>
                          );
                        }
                      )}

                  </tbody>

                </table>

              </div>

            </div>

          </>
        )}

        {/* ================= SALES ================= */}

        {page ===
          "sales" && (
          <div className="panel">

            <div className="panelHead">

              <div>
                <h2>
                  Sales History
                </h2>

                <span>
                  {sales.length} sales
                </span>
              </div>

            </div>

            <div className="tableWrap">

              <table>

                <thead>

                  <tr>
                    <th>
                      Invoice
                    </th>

                    <th>
                      Date
                    </th>

                    <th>
                      Customer
                    </th>

                    <th>
                      Product
                    </th>

                    <th>
                      Qty
                    </th>

                    <th>
                      Total
                    </th>

                    <th>
                      Payment
                    </th>

                    <th>
                      Due
                    </th>

                    <th>
                      Action
                    </th>
                  </tr>

                </thead>

                <tbody>

                  {sales
                    .slice()
                    .reverse()
                    .map(
                      (s) => (
                        <tr
                          key={s.id}
                        >

                          <td>
                            <b>
                              {s.invoiceNo ||
                                s.id}
                            </b>
                          </td>

                          <td>
                            {s.date}
                          </td>

                          <td>
                            {s.customerName}
                          </td>

                          <td>
                            {s.productName}
                          </td>

                          <td>
                            {s.quantity}
                          </td>

                          <td>
                            <b>
                              {money(
                                s.total
                              )}
                            </b>
                          </td>

                          <td>
                            {s.payment}
                          </td>

                          <td className="redText">
                            {money(
                              s.due
                            )}
                          </td>

                          <td>

                            <button
                              className="smallBtn"
                              onClick={() =>
                                printInvoice(
                                  s
                                )
                              }
                            >
                              Print
                            </button>

                            <button
                              className="dangerBtn"
                              onClick={() =>
                                deleteSale(
                                  s.id
                                )
                              }
                            >
                              Delete
                            </button>

                          </td>

                        </tr>
                      )
                    )}

                </tbody>

              </table>

            </div>

          </div>
        )}

        {/* ================= SALES RETURNS ================= */}
        {page === "returns" && (
          <>
            <div className="panel">
              <div className="panelHead">
                <div>
                  <h2>Sales Return / Refund</h2>
                  <span>Returned product ne stock ma automatically add karo</span>
                </div>
              </div>
              <form onSubmit={saveReturn}>
                <div className="formGrid">
                  <div className="field full">
                    <label>Original Sale / Invoice</label>
                    <select
                      value={returnForm.saleId}
                      onChange={(e) => setReturnForm({ ...returnForm, saleId: e.target.value })}
                    >
                      <option value="">Select Sale</option>
                      {sales.slice().reverse().map((s) => (
                        <option key={s.id} value={s.id}>
                          {s.invoiceNo || s.id} — {s.productName} — Qty {s.quantity} — {money(s.total)}
                        </option>
                      ))}
                    </select>
                  </div>
                  <div className="field">
                    <label>Return Quantity</label>
                    <input type="number" min="1" value={returnForm.quantity} onChange={(e) => setReturnForm({ ...returnForm, quantity: e.target.value })} />
                  </div>
                  <div className="field">
                    <label>Reason</label>
                    <input value={returnForm.reason} onChange={(e) => setReturnForm({ ...returnForm, reason: e.target.value })} placeholder="Damaged, wrong size, customer change..." />
                  </div>
                  <div className="field">
                    <label>Date</label>
                    <input type="date" value={returnForm.date} onChange={(e) => setReturnForm({ ...returnForm, date: e.target.value })} />
                  </div>
                </div>
                <button className="primary" type="submit">↩ Save Return & Refund</button>
              </form>
            </div>

            <div className="cards">
              <div className="stat">
                <div className="statIcon red">↩</div>
                <div><span>Total Returns</span><strong>{returns.length}</strong></div>
              </div>
              <div className="stat">
                <div className="statIcon orange">₹</div>
                <div><span>Total Refund</span><strong className="redText">{money(totalReturns)}</strong></div>
              </div>
            </div>

            <div className="panel">
              <div className="panelHead"><div><h2>Return History</h2><span>{returns.length} return(s)</span></div></div>
              <div className="tableWrap">
                <table>
                  <thead><tr><th>Date</th><th>Invoice</th><th>Customer</th><th>Product</th><th>Qty</th><th>Refund</th><th>Reason</th><th>Action</th></tr></thead>
                  <tbody>
                    {returns.slice().reverse().map((r) => (
                      <tr key={r.id}>
                        <td>{r.date}</td><td>{r.invoiceNo}</td><td>{r.customerName}</td><td>{r.productName}</td><td>{r.quantity}</td><td className="redText"><b>{money(r.refund)}</b></td><td>{r.reason}</td>
                        <td><button className="dangerBtn" onClick={() => deleteReturn(r.id)}>Delete</button></td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
              {returns.length === 0 && <div className="empty">No returns yet.</div>}
            </div>
          </>
        )}

        {/* ================= PURCHASES ================= */}

        {page ===
          "purchases" && (
          <>

            <div className="panel">

              <div className="panelHead">

                <div>
                  <h2>
                    Add Purchase
                  </h2>

                  <span>
                    Supplier/company
                    purchase
                  </span>
                </div>

              </div>

              <form
                onSubmit={
                  savePurchase
                }
              >

                <div className="formGrid">

                  <div className="field">
                    <label>
                      Supplier
                    </label>

                    <input
                      value={
                        purchaseForm.supplier
                      }
                      onChange={(e) =>
                        setPurchaseForm({
                          ...purchaseForm,
                          supplier:
                            e.target.value,
                        })
                      }
                    />
                  </div>

                  <div className="field">
                    <label>
                      Product
                    </label>

                    <select
                      value={
                        purchaseForm.productId
                      }
                      onChange={(e) =>
                        setPurchaseForm({
                          ...purchaseForm,
                          productId:
                            e.target.value,
                        })
                      }
                    >

                      <option value="">
                        Select Product
                      </option>

                      {products.map(
                        (p) => (
                          <option
                            key={p.id}
                            value={p.id}
                          >
                            {p.name}
                          </option>
                        )
                      )}

                    </select>
                  </div>

                  <div className="field">
                    <label>
                      Quantity
                    </label>

                    <input
                      type="number"
                      min="1"
                      value={
                        purchaseForm.quantity
                      }
                      onChange={(e) =>
                        setPurchaseForm({
                          ...purchaseForm,
                          quantity:
                            e.target.value,
                        })
                      }
                    />
                  </div>

                  <div className="field">
                    <label>
                      Purchase Price
                    </label>

                    <input
                      type="number"
                      min="0"
                      value={
                        purchaseForm.price
                      }
                      onChange={(e) =>
                        setPurchaseForm({
                          ...purchaseForm,
                          price:
                            e.target.value,
                        })
                      }
                    />
                  </div>

                  <div className="field">
                    <label>
                      Date
                    </label>

                    <input
                      type="date"
                      value={
                        purchaseForm.date
                      }
                      onChange={(e) =>
                        setPurchaseForm({
                          ...purchaseForm,
                          date:
                            e.target.value,
                        })
                      }
                    />
                  </div>

                </div>

                <button
                  className="primary"
                  type="submit"
                >
                  + Add Purchase
                </button>

              </form>

            </div>

            <div className="panel">

              <div className="panelHead">

                <div>
                  <h2>
                    Purchase History
                  </h2>
                </div>

              </div>

              <div className="tableWrap">

                <table>

                  <thead>

                    <tr>
                      <th>
                        Date
                      </th>

                      <th>
                        Supplier
                      </th>

                      <th>
                        Product
                      </th>

                      <th>
                        Qty
                      </th>

                      <th>
                        Price
                      </th>

                      <th>
                        Total
                      </th>

                      <th>
                        Action
                      </th>
                    </tr>

                  </thead>

                  <tbody>

                    {purchases
                      .slice()
                      .reverse()
                      .map(
                        (p) => (
                          <tr
                            key={p.id}
                          >

                            <td>
                              {p.date}
                            </td>

                            <td>
                              {p.supplier}
                            </td>

                            <td>
                              {p.productName}
                            </td>

                            <td>
                              {p.quantity}
                            </td>

                            <td>
                              {money(
                                p.price
                              )}
                            </td>

                            <td>
                              <b>
                                {money(
                                  p.total
                                )}
                              </b>
                            </td>

                            <td>

                              <button
                                className="dangerBtn"
                                onClick={() =>
                                  deletePurchase(
                                    p.id
                                  )
                                }
                              >
                                Delete
                              </button>

                            </td>

                          </tr>
                        )
                      )}

                  </tbody>

                </table>

              </div>

            </div>

          </>
        )}

        {/* ================= EXPENSE ================= */}

        {page ===
          "expenses" && (
          <>

            <div className="panel">

              <div className="panelHead">

                <div>
                  <h2>
                    Add Expense
                  </h2>

                  <span>
                    Shop/business
                    expenses
                  </span>
                </div>

              </div>

              <form
                onSubmit={
                  saveExpense
                }
              >

                <div className="formGrid">

                  <div className="field">
                    <label>
                      Expense Title
                    </label>

                    <input
                      value={
                        expenseForm.title
                      }
                      onChange={(e) =>
                        setExpenseForm({
                          ...expenseForm,
                          title:
                            e.target.value,
                        })
                      }
                      placeholder="Rent, Electricity, Transport..."
                    />
                  </div>

                  <div className="field">
                    <label>
                      Amount
                    </label>

                    <input
                      type="number"
                      min="0"
                      value={
                        expenseForm.amount
                      }
                      onChange={(e) =>
                        setExpenseForm({
                          ...expenseForm,
                          amount:
                            e.target.value,
                        })
                      }
                    />
                  </div>

                  <div className="field">
                    <label>
                      Date
                    </label>

                    <input
                      type="date"
                      value={
                        expenseForm.date
                      }
                      onChange={(e) =>
                        setExpenseForm({
                          ...expenseForm,
                          date:
                            e.target.value,
                        })
                      }
                    />
                  </div>

                </div>

                <button
                  className="primary"
                  type="submit"
                >
                  + Add Expense
                </button>

              </form>

            </div>

            <div className="panel">

              <div className="panelHead">

                <div>
                  <h2>
                    Expense History
                  </h2>

                  <span>
                    Total:{" "}
                    {money(
                      totalExpenses
                    )}
                  </span>
                </div>

              </div>

              <div className="tableWrap">

                <table>

                  <thead>

                    <tr>
                      <th>
                        Date
                      </th>

                      <th>
                        Expense
                      </th>

                      <th>
                        Amount
                      </th>

                      <th>
                        Action
                      </th>
                    </tr>

                  </thead>

                  <tbody>

                    {expenses
                      .slice()
                      .reverse()
                      .map(
                        (e) => (
                          <tr
                            key={e.id}
                          >

                            <td>
                              {e.date}
                            </td>

                            <td>
                              {e.title}
                            </td>

                            <td>
                              <b>
                                {money(
                                  e.amount
                                )}
                              </b>
                            </td>

                            <td>

                              <button
                                className="dangerBtn"
                                onClick={() =>
                                  deleteExpense(
                                    e.id
                                  )
                                }
                              >
                                Delete
                              </button>

                            </td>

                          </tr>
                        )
                      )}

                  </tbody>

                </table>

              </div>

            </div>

          </>
        )}

        {/* ================= REPORTS ================= */}

        {page ===
          "reports" && (
          <>

            <div className="cards">

              <div className="stat">
                <div className="statIcon blue">
                  ₹
                </div>

                <div>
                  <span>
                    Total Sales
                  </span>

                  <strong>
                    {money(
                      totalSales
                    )}
                  </strong>
                </div>
              </div>

              <div className="stat">
                <div className="statIcon orange">
                  ↓
                </div>

                <div>
                  <span>
                    Product Cost
                  </span>

                  <strong>
                    {money(
                      totalCOGS
                    )}
                  </strong>
                </div>
              </div>

              <div className="stat">
                <div className="statIcon purple">
                  ₹
                </div>

                <div>
                  <span>
                    Expenses
                  </span>

                  <strong>
                    {money(
                      totalExpenses
                    )}
                  </strong>
                </div>
              </div>

              <div className="stat">
                <div className="statIcon green">
                  ↗
                </div>

                <div>
                  <span>
                    Net Profit
                  </span>

                  <strong
                    className={
                      profit >= 0
                        ? "greenText"
                        : "redText"
                    }
                  >
                    {money(
                      profit
                    )}
                  </strong>
                </div>
              </div>

            </div>

            <div className="dashboardGrid">

              <div className="panel">

                <div className="panelHead">
                  <div>
                    <h2>
                      Monthly Sales
                    </h2>
                  </div>
                </div>

                <ResponsiveContainer
                  width="100%"
                  height={320}
                >

                  <BarChart
                    data={
                      monthlyData
                    }
                  >

                    <CartesianGrid
                      strokeDasharray="3 3"
                    />

                    <XAxis
                      dataKey="month"
                    />

                    <YAxis />

                    <Tooltip />

                    <Bar
                      dataKey="sales"
                      fill="#2563eb"
                    />

                  </BarChart>

                </ResponsiveContainer>

              </div>

              <div className="panel">

                <div className="panelHead">
                  <div>
                    <h2>
                      Monthly Profit
                    </h2>
                  </div>
                </div>

                <ResponsiveContainer
                  width="100%"
                  height={320}
                >

                  <BarChart
                    data={
                      monthlyData
                    }
                  >

                    <CartesianGrid
                      strokeDasharray="3 3"
                    />

                    <XAxis
                      dataKey="month"
                    />

                    <YAxis />

                    <Tooltip />

                    <Bar
                      dataKey="profit"
                      fill="#16a34a"
                    />

                  </BarChart>

                </ResponsiveContainer>

              </div>

            </div>

            <div className="panel">

              <div className="panelHead">

                <div>
                  <h2>
                    Product Performance
                  </h2>
                </div>

              </div>

              <div className="tableWrap">

                <table>

                  <thead>

                    <tr>
                      <th>
                        Product
                      </th>

                      <th>
                        Units Sold
                      </th>

                      <th>
                        Sales
                      </th>

                      <th>
                        Profit
                      </th>

                      <th>
                        Current Stock
                      </th>
                    </tr>

                  </thead>

                  <tbody>

                    {productReport.map(
                      (p) => (
                        <tr
                          key={p.name}
                        >

                          <td>
                            <b>
                              {p.name}
                            </b>
                          </td>

                          <td>
                            {p.sold}
                          </td>

                          <td>
                            {money(
                              p.sales
                            )}
                          </td>

                          <td
                            className={
                              p.profit >=
                              0
                                ? "greenText"
                                : "redText"
                            }
                          >
                            {money(
                              p.profit
                            )}
                          </td>

                          <td>
                            {p.stock}
                          </td>

                        </tr>
                      )
                    )}

                  </tbody>

                </table>

              </div>

            </div>

          </>
        )}

        {/* ================= INVOICE POPUP ================= */}

        {lastInvoice && (
          <div className="invoiceOverlay">

            <div className="invoiceSuccess">

              <div className="invoiceSuccessIcon">
                ✓
              </div>

              <h2>
                Sale Completed
              </h2>

              <p>
                Invoice successfully
                created.
              </p>

              <div className="invoiceQuickInfo">

                <div>
                  <span>
                    Invoice
                  </span>

                  <b>
                    {
                      lastInvoice.invoiceNo
                    }
                  </b>
                </div>

                <div>
                  <span>
                    Total
                  </span>

                  <b>
                    {money(
                      lastInvoice.total
                    )}
                  </b>
                </div>

                <div>
                  <span>
                    Due
                  </span>

                  <b className="redText">
                    {money(
                      lastInvoice.due
                    )}
                  </b>
                </div>

              </div>

              <div className="invoiceActions">

                <button
                  className="primary"
                  onClick={() =>
                    printInvoice(
                      lastInvoice
                    )
                  }
                >
                  🖨 Print Bill
                </button>

                <button
                  className="secondaryBtn"
                  onClick={() =>
                    setLastInvoice(
                      null
                    )
                  }
                >
                  Close
                </button>

              </div>

            </div>

          </div>
        )}

      </main>

    </div>
  );
}

export default App;