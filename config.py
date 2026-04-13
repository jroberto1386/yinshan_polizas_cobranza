# config.py — Cobranza CFDI App · Yinshan SA de CV
# Puerto: 5052

RFC_EMISOR = "YIN080808FT6"

# ── Cuentas bancarias ────────────────────────────────────────────────
CTA_BANCO = "102010002"          # Banco Mercantil del Norte S.A. (Banorte)

# ── Cuentas IVA ──────────────────────────────────────────────────────
CTA_IVA_NO_COBRADO = "209010000"   # IVA trasladado no cobrado  → Cargo (D)
CTA_IVA_COBRADO    = "208010000"   # IVA trasladado cobrado     → Abono (H)

# ── Tipo de póliza ───────────────────────────────────────────────────
TIPO_POL = 1   # 1 = Ingreso

# ── Catálogo de clientes (RFC → datos contables) ─────────────────────
# Fuente: Clientes_mzo26.xls — filas C1
CATALOGO_CLIENTES = {
    "LME080530BP0": {
        "nombre":   "LEASEPLAN MEXICO S.A. DE C.V",
        "codigo":   "1",
        "cta_cxc":  "105010001",
        "cta_ing":  "401010000",
    },
    "EFM150724B12": {
        "nombre":   "ELEMENT FLEET MANAGEMENT CORPORATION MEXICO S.A. DE C.V.",
        "codigo":   "2",
        "cta_cxc":  "105010002",
        "cta_ing":  "401010000",
    },
    "AAU070531BI4": {
        "nombre":   "ALD AUTOMOTIVE SA DE CV",
        "codigo":   "3",
        "cta_cxc":  "105010003",
        "cta_ing":  "401010000",
    },
    "KIA070115M20": {
        "nombre":   "AUTOMOVILES VALLEJO GKA S DE R L DE CV",
        "codigo":   "2029",
        "cta_cxc":  "105010009",
        "cta_ing":  "401010000",
    },
    "SSE160513RZ3": {
        "nombre":   "SERVICIOS Y SOLUCIONES EMPRESARIALES TICKET EDENRED SA DE CV",
        "codigo":   "313133",
        "cta_cxc":  "105010004",
        "cta_ing":  "401010000",
    },
    "ASE930924SS7": {
        "nombre":   "EDENRED MEXICO",
        "codigo":   "313403",
        "cta_cxc":  "105010007",
        "cta_ing":  "401010000",
    },
    "SOF220808SS5": {
        "nombre":   "SOFALSAM",
        "codigo":   "314022",
        "cta_cxc":  "105010008",
        "cta_ing":  "401010000",
    },
    "SER210922CX9": {
        "nombre":   "SERVCAR",
        "codigo":   "314206",
        "cta_cxc":  "105010010",
        "cta_ing":  "401010000",
    },
}

# Cliente por defecto si el RFC no está en catálogo
CTA_CXC_DEFAULT = "105010099"
CTA_ING_DEFAULT = "401010000"

# ── Tolerancia validación banco ──────────────────────────────────────
TOLERANCIA_BANCO = 0.10   # diferencia máxima permitida en MXN

# ── Diario (IdDiario) ────────────────────────────────────────────────
ID_DIARIO = "0"
