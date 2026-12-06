from db import db
from datetime import datetime

class User(db.Model):
    __tablename__ = 'users'
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(100), unique=True, nullable=False)
    password = db.Column(db.String(255), nullable=False)
    role = db.Column(db.String(50), default='driver')
    name = db.Column(db.String(100))
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    def to_dict(self):
        return {
            'Username': self.username,
            'Password': self.password,
            'Role': self.role,
            'Name': self.name or self.username
        }

class Customer(db.Model):
    __tablename__ = 'customers'
    id = db.Column(db.Integer, primary_key=True)
    customer_id = db.Column(db.String(20), unique=True)
    name = db.Column(db.String(255), nullable=False)
    email = db.Column(db.String(255))
    phone = db.Column(db.String(50))
    address = db.Column(db.Text)
    gst_number = db.Column(db.String(100))
    cold_call_done = db.Column(db.Boolean, default=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    def to_dict(self):
        return {
            'Customer ID': self.customer_id,
            'Name': self.name,
            'Email': self.email or '',
            'Phone': self.phone or '',
            'Address': self.address or '',
            'GST Number': self.gst_number or '',
            'Cold Call Done': self.cold_call_done
        }

class Cylinder(db.Model):
    __tablename__ = 'cylinders'
    id = db.Column(db.Integer, primary_key=True)
    uid = db.Column(db.String(100), unique=True, nullable=False)
    gas_type = db.Column(db.String(50), index=True)
    cylinder_type = db.Column(db.String(50))
    owner = db.Column(db.String(100), default='Depot')
    status = db.Column(db.String(20), default='Active', index=True)
    location = db.Column(db.String(255), default='Depot', index=True)
    last_activity_date = db.Column(db.String(50), index=True) # Keep as string to match sheet format 'dd-mm-yyyy'
    id_history = db.Column(db.Text, default='') # Comma-separated list or notes of former engraved IDs
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    def to_dict(self):
        return {
            'uid': self.uid,
            'gas_type': self.gas_type or '',
            'cylinder_type': self.cylinder_type or '',
            'owner': self.owner or '',
            'status': self.status or 'Active',
            'location': self.location or 'Depot',
            'last_activity': self.last_activity_date or ''
        }

class CylinderMaintenance(db.Model):
    __tablename__ = 'cylinder_maintenance'
    id = db.Column(db.Integer, primary_key=True)
    cylinder_uid = db.Column(db.String(100), unique=True, nullable=False)
    water_capacity = db.Column(db.String(50))
    fill_pressure = db.Column(db.String(50))
    gas_capacity = db.Column(db.String(50))
    unit = db.Column(db.String(20))
    is_mixture = db.Column(db.String(20), default='No')
    mix_ratio = db.Column(db.String(100))
    manufacture_date = db.Column(db.String(50))
    last_hydro_date = db.Column(db.String(50))
    next_hydro_due = db.Column(db.String(50))
    hydro_test_status = db.Column(db.String(50))
    cert_no = db.Column(db.String(100))
    is_uhp = db.Column(db.String(20), default='No')

    def to_dict(self):
        return {
            'uid': self.cylinder_uid,
            'water_capacity': self.water_capacity or '',
            'fill_pressure': self.fill_pressure or '',
            'gas_capacity': self.gas_capacity or '',
            'unit': self.unit or '',
            'is_mixture': self.is_mixture or 'No',
            'mix_ratio': self.mix_ratio or '',
            'manufacture_date': self.manufacture_date or '',
            'last_hydro_date': self.last_hydro_date or '',
            'next_hydro_due': self.next_hydro_due or '',
            'hydro_test_status': self.hydro_test_status or '',
            'cert_no': self.cert_no or '',
            'is_uhp': self.is_uhp or 'No'
        }

class Scan(db.Model):
    __tablename__ = 'scans'
    id = db.Column(db.Integer, primary_key=True)
    scan_date = db.Column(db.String(50), nullable=False, index=True)
    scan_time = db.Column(db.String(50))
    driver = db.Column(db.String(100), index=True)
    action = db.Column(db.String(50), nullable=False, index=True)
    cylinder_uid = db.Column(db.String(100), nullable=False, index=True)
    customer = db.Column(db.String(255), index=True)
    gas_type = db.Column(db.String(50))
    cylinder_type = db.Column(db.String(50), default='Standard')
    entry_source = db.Column(db.String(50), default='qr')
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    def to_dict(self):
        return {
            'date': self.scan_date,
            'time': self.scan_time or '',
            'driver': self.driver or '',
            'action': self.action,
            'uid': self.cylinder_uid,
            'customer': self.customer or '',
            'gas_type': self.gas_type or '',
            'cylinder_type': self.cylinder_type or 'Standard'
        }

class CustomerMap(db.Model):
    __tablename__ = 'customer_map'
    id = db.Column(db.Integer, primary_key=True)
    scan_date = db.Column(db.String(50), index=True)
    scan_time = db.Column(db.String(50))
    driver = db.Column(db.String(100))
    action = db.Column(db.String(50))
    count = db.Column(db.Integer, default=0)
    uids = db.Column(db.Text)
    customer = db.Column(db.String(255), index=True)
    send_receipt = db.Column(db.Boolean, default=False)
    receipt_status = db.Column(db.String(100), index=True)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    def to_dict(self):
        return {
            'date': self.scan_date,
            'time': self.scan_time or '',
            'driver': self.driver or '',
            'action': self.action or '',
            'count': self.count or 0,
            'uids': self.uids or '',
            'customer': self.customer or '',
            'send_receipt': self.send_receipt,
            'receipt_status': self.receipt_status or ''
        }

class BulkTank(db.Model):
    __tablename__ = 'bulk_tanks'
    id = db.Column(db.Integer, primary_key=True)
    date = db.Column(db.String(50), nullable=False)
    gas = db.Column(db.String(50), nullable=False)
    opening = db.Column(db.Float, default=0.0)
    dead_volume = db.Column(db.Float, default=0.0)
    capacity = db.Column(db.Float, default=0.0)
    unit = db.Column(db.String(20))
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    def to_dict(self):
        return {
            'date': self.date,
            'gas': self.gas,
            'opening': self.opening,
            'dead_volume': self.dead_volume,
            'capacity': self.capacity,
            'unit': self.unit or ''
        }

class Product(db.Model):
    __tablename__ = 'products'
    id = db.Column(db.Integer, primary_key=True)
    product_id = db.Column(db.String(50), unique=True, nullable=False)
    name = db.Column(db.String(100))
    gas_type = db.Column(db.String(50))
    entry_source = db.Column(db.String(50), default='qr')
    cylinder_type = db.Column(db.String(50))
    gas_per_cyl = db.Column(db.Float, default=0.0)
    unit = db.Column(db.String(20))
    is_virtual = db.Column(db.Boolean, default=False)

    def to_dict(self):
        return {
            'id': self.product_id,
            'name': self.name or '',
            'gas_type': self.gas_type or '',
            'cylinder_type': self.cylinder_type or '',
            'gas_per_cyl': self.gas_per_cyl,
            'unit': self.unit or '',
            'is_virtual': self.is_virtual
        }

class DuraGasHistory(db.Model):
    __tablename__ = 'dura_gas_history'
    id                  = db.Column(db.Integer, primary_key=True)
    cylinder_uid        = db.Column(db.String(100), nullable=False)
    gas_filled          = db.Column(db.String(50), nullable=False)
    previous_gas        = db.Column(db.String(50))
    purge_required      = db.Column(db.Boolean, default=False)
    purge_acknowledged  = db.Column(db.Boolean, default=False)
    operator            = db.Column(db.String(100))
    fill_date           = db.Column(db.String(50))
    fill_time           = db.Column(db.String(50))
    created_at          = db.Column(db.DateTime, default=datetime.utcnow)

    def to_dict(self):
        return {
            'id': self.id,
            'cylinder_uid': self.cylinder_uid,
            'gas_filled': self.gas_filled,
            'previous_gas': self.previous_gas,
            'purge_required': self.purge_required,
            'purge_acknowledged': self.purge_acknowledged,
            'operator': self.operator,
            'fill_date': self.fill_date,
            'fill_time': self.fill_time
        }

class SystemSetting(db.Model):
    __tablename__ = 'system_settings'
    key = db.Column(db.String(100), primary_key=True)
    value = db.Column(db.String(255), nullable=False)

class AdminScanLog(db.Model):
    __tablename__ = 'admin_scan_logs'
    id = db.Column(db.Integer, primary_key=True)
    scan_date = db.Column(db.String(50), nullable=False, index=True)
    scan_time = db.Column(db.String(50))
    cylinder_uid = db.Column(db.String(100), nullable=False, index=True)
    gas_type = db.Column(db.String(50))
    cylinder_type = db.Column(db.String(50), default='Standard')
    entry_source = db.Column(db.String(50), default='qr')
    customer = db.Column(db.String(255), index=True)
    action = db.Column(db.String(50), nullable=False)
    admin_name = db.Column(db.String(100))
    last_known_customer = db.Column(db.String(255))
    last_activity_date = db.Column(db.String(50))
    days_outstanding = db.Column(db.Integer)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    def to_dict(self):
        return {
            'id': self.id,
            'date': self.scan_date,
            'time': self.scan_time or '',
            'uid': self.cylinder_uid,
            'gas_type': self.gas_type or '',
            'cylinder_type': self.cylinder_type or 'Standard',
            'customer': self.customer or '',
            'action': self.action,
            'admin_name': self.admin_name or '',
            'last_known_customer': self.last_known_customer or '',
            'last_activity_date': self.last_activity_date or '',
            'days_outstanding': self.days_outstanding
        }

class AccountsBatch(db.Model):
    __tablename__ = 'accounts_batches'
    id          = db.Column(db.Integer, primary_key=True)
    batch_ref   = db.Column(db.String(30), unique=True)
    batch_date  = db.Column(db.String(50), nullable=False, index=True)
    batch_time  = db.Column(db.String(50))
    customer    = db.Column(db.String(255), index=True)
    admin_name  = db.Column(db.String(100))
    status      = db.Column(db.String(20), default='Pending', index=True)
    billed_at   = db.Column(db.DateTime)
    billed_by   = db.Column(db.String(100))
    notes       = db.Column(db.Text)
    created_at  = db.Column(db.DateTime, default=datetime.utcnow)
    items       = db.relationship('AccountsBatchItem', backref='batch', lazy=True, cascade='all, delete-orphan')

    @property
    def is_party_refill(self):
        """Returns True if this batch is for Party Refill."""
        return bool((self.notes and 'Party' in self.notes) or (self.customer and 'Party' in self.customer))

    def gas_summary(self):
        """Returns dict of gas_type -> count for all items in batch."""
        summary = {}
        for item in self.items:
            g = item.gas_type or 'Unknown'
            summary[g] = summary.get(g, 0) + 1
        return summary

    def to_dict(self):
        return {
            'id': self.id,
            'batch_ref': self.batch_ref or '',
            'batch_date': self.batch_date,
            'batch_time': self.batch_time or '',
            'customer': self.customer or '',
            'admin_name': self.admin_name or '',
            'status': self.status or 'Pending',
            'billed_at': self.billed_at.strftime('%d-%m-%Y %H:%M') if self.billed_at else '',
            'billed_by': self.billed_by or '',
            'notes': self.notes or '',
            'is_party_refill': self.is_party_refill,
            'gas_summary': self.gas_summary(),
            'total_cylinders': len(self.items)
        }

class AccountsBatchItem(db.Model):
    __tablename__ = 'accounts_batch_items'
    id           = db.Column(db.Integer, primary_key=True)
    batch_id     = db.Column(db.Integer, db.ForeignKey('accounts_batches.id'), nullable=False, index=True)
    cylinder_uid = db.Column(db.String(100), index=True)
    gas_type     = db.Column(db.String(50))
    cylinder_type = db.Column(db.String(50), default='Standard')
    status       = db.Column(db.String(50), default='Registered')

    def to_dict(self):
        return {
            'id': self.id,
            'batch_id': self.batch_id,
            'cylinder_uid': self.cylinder_uid or '',
            'gas_type': self.gas_type or '',
            'cylinder_type': self.cylinder_type or 'Standard',
            'status': self.status or 'Registered'
        }

class DriverJob(db.Model):
    __tablename__ = 'driver_jobs'
    id             = db.Column(db.Integer, primary_key=True)
    job_ref        = db.Column(db.String(30), unique=True)
    driver_username= db.Column(db.String(100), nullable=False, index=True)
    customer       = db.Column(db.String(255), nullable=False)  # never exposed to driver
    action         = db.Column(db.String(20), nullable=False)   # Delivery / Collection
    status         = db.Column(db.String(20), default='Pending', index=True) # Pending / Completed / Cancelled
    queue_position = db.Column(db.Integer, default=0, index=True)
    assigned_by    = db.Column(db.String(100))
    assigned_at    = db.Column(db.DateTime, default=datetime.utcnow)
    completed_at   = db.Column(db.DateTime)
    notes          = db.Column(db.String(255))

    def to_dict(self):
        return {
            'id': self.id,
            'job_ref': self.job_ref or '',
            'driver_username': self.driver_username,
            'action': self.action,
            'status': self.status,
            'queue_position': self.queue_position,
            'assigned_by': self.assigned_by or '',
            'assigned_at': self.assigned_at.strftime('%d-%m-%Y %H:%M') if self.assigned_at else '',
            'completed_at': self.completed_at.strftime('%d-%m-%Y %H:%M') if self.completed_at else '',
            'notes': self.notes or ''
            # NOTE: customer is intentionally excluded â€” never sent to driver
        }

class CommercialOffer(db.Model):
    __tablename__ = 'commercial_offers'
    id = db.Column(db.Integer, primary_key=True)
    offer_ref = db.Column(db.String(50), unique=True)
    date = db.Column(db.String(50))
    customer_name = db.Column(db.String(255))
    total_amount = db.Column(db.String(50))
    generated_by = db.Column(db.String(100))
    form_data = db.Column(db.Text) # JSON string of all form params
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    def to_dict(self):
        return {
            'id': self.id,
            'offer_ref': self.offer_ref or '',
            'date': self.date or '',
            'customer_name': self.customer_name or '',
            'total_amount': self.total_amount or '',
            'generated_by': self.generated_by or '',
            'created_at': self.created_at.strftime('%d-%m-%Y %H:%M') if self.created_at else ''
        }


# â”€â”€ Spare Parts Inventory â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

class SpareItem(db.Model):
    __tablename__ = 'spare_items'
    id            = db.Column(db.Integer, primary_key=True)
    item_code     = db.Column(db.String(50), unique=True, nullable=False, index=True)
    name          = db.Column(db.String(200), nullable=False)
    category      = db.Column(db.String(100), index=True)   # Valve / Cap / Regulator / Other
    unit          = db.Column(db.String(20), default='pcs') # pcs / set / roll
    current_stock = db.Column(db.Integer, default=0)
    min_stock     = db.Column(db.Integer, default=0)        # alert threshold
    created_at    = db.Column(db.DateTime, default=datetime.utcnow)
    transactions  = db.relationship('SpareTransaction', backref='item', lazy=True, cascade='all, delete-orphan')

    def to_dict(self):
        return {
            'id': self.id,
            'item_code': self.item_code,
            'name': self.name,
            'category': self.category or '',
            'unit': self.unit or 'pcs',
            'current_stock': self.current_stock or 0,
            'min_stock': self.min_stock or 0,
            'low_stock': self.current_stock <= self.min_stock,
        }


class SpareTransaction(db.Model):
    __tablename__ = 'spare_transactions'
    id            = db.Column(db.Integer, primary_key=True)
    item_id       = db.Column(db.Integer, db.ForeignKey('spare_items.id'), nullable=False, index=True)
    txn_type      = db.Column(db.String(20), nullable=False, index=True)  # Purchase / Usage / Adjustment
    quantity      = db.Column(db.Integer, nullable=False)                  # positive = in, negative = out
    reference     = db.Column(db.String(255))                             # supplier or job ref
    cost_per_unit = db.Column(db.Float, default=0.0)
    notes         = db.Column(db.String(500))
    recorded_by   = db.Column(db.String(100))
    created_at    = db.Column(db.DateTime, default=datetime.utcnow, index=True)

    def to_dict(self):
        return {
            'id': self.id,
            'item_id': self.item_id,
            'txn_type': self.txn_type,
            'quantity': self.quantity,
            'reference': self.reference or '',
            'cost_per_unit': self.cost_per_unit or 0.0,
            'notes': self.notes or '',
            'recorded_by': self.recorded_by or '',
            'created_at': self.created_at.strftime('%d-%m-%Y %H:%M') if self.created_at else '',
        }


# â”€â”€ Vehicle Fuel Tracking â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

class Vehicle(db.Model):
    __tablename__ = 'vehicles'
    id                   = db.Column(db.Integer, primary_key=True)
    vehicle_number       = db.Column(db.String(50), unique=True, nullable=False)
    registration_number  = db.Column(db.String(50))
    vehicle_type         = db.Column(db.String(50))   # Truck / Van / Car / Bike / Other
    fuel_type            = db.Column(db.String(20))   # Petrol / Diesel / CNG / Electric
    status               = db.Column(db.String(20), default='active', index=True)  # active / inactive
    notes                = db.Column(db.Text)
    created_at           = db.Column(db.DateTime, default=datetime.utcnow)
    updated_at           = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)
    refuellings          = db.relationship('VehicleRefuelling', backref='vehicle', lazy=True,
                                           cascade='all, delete-orphan',
                                           order_by='VehicleRefuelling.id')

    def to_dict(self):
        return {
            'id': self.id,
            'vehicle_number': self.vehicle_number,
            'registration_number': self.registration_number or '',
            'vehicle_type': self.vehicle_type or '',
            'fuel_type': self.fuel_type or '',
            'status': self.status or 'active',
            'notes': self.notes or '',
        }


class VehicleRefuelling(db.Model):
    __tablename__ = 'vehicle_refuellings'
    id                   = db.Column(db.Integer, primary_key=True)
    vehicle_id           = db.Column(db.Integer, db.ForeignKey('vehicles.id', ondelete='CASCADE'),
                                     nullable=False, index=True)
    fuel_date            = db.Column(db.String(50), nullable=False, index=True)  # dd-mm-yyyy
    fuel_quantity_litres = db.Column(db.Numeric(10, 3), nullable=False)
    fuel_price_total     = db.Column(db.Numeric(12, 2), nullable=False)
    fuel_rate_per_litre  = db.Column(db.Numeric(10, 2))
    starting_odometer_km = db.Column(db.Numeric(12, 2), nullable=False, index=True)
    ending_odometer_km   = db.Column(db.Numeric(12, 2), nullable=False, index=True)
    distance_km          = db.Column(db.Numeric(10, 2), nullable=False)   # server-calculated
    mileage_km_per_litre = db.Column(db.Numeric(8, 3), nullable=False)   # server-calculated
    driver_name          = db.Column(db.String(100))   # free text
    fuel_pump            = db.Column(db.String(150), index=True)  # fuel dealer / petrol pump name
    receipt_number       = db.Column(db.String(100))
    payment_status       = db.Column(db.String(20), default='unpaid', index=True) # 'unpaid' or 'paid'
    paid_date            = db.Column(db.String(50))   # dd-mm-yyyy or yyyy-mm-dd
    payment_ref          = db.Column(db.String(100))  # UTR, Cheque No, Transaction ID, Payment Mode
    notes                = db.Column(db.Text)
    created_at           = db.Column(db.DateTime, default=datetime.utcnow)

    def to_dict(self):
        return {
            'id': self.id,
            'vehicle_id': self.vehicle_id,
            'fuel_date': self.fuel_date,
            'fuel_quantity_litres': float(self.fuel_quantity_litres),
            'fuel_rate_per_litre': float(self.fuel_rate_per_litre) if self.fuel_rate_per_litre else 0.0,
            'fuel_price_total': float(self.fuel_price_total),
            'starting_odometer_km': float(self.starting_odometer_km),
            'ending_odometer_km': float(self.ending_odometer_km),
            'distance_km': float(self.distance_km),
            'mileage_km_per_litre': float(self.mileage_km_per_litre),
            'driver_name': self.driver_name or '',
            'fuel_pump': self.fuel_pump or '',
            'receipt_number': self.receipt_number or '',
            'payment_status': self.payment_status or 'unpaid',
            'paid_date': self.paid_date or '',
            'payment_ref': self.payment_ref or '',
            'notes': self.notes or '',
            'created_at': self.created_at.strftime('%d-%m-%Y %H:%M') if self.created_at else '',
        }

class CylinderAlias(db.Model):
    __tablename__ = 'cylinder_aliases'
    id = db.Column(db.Integer, primary_key=True)
    cylinder_id = db.Column(db.Integer, db.ForeignKey('cylinders.id'), nullable=False)
    alias_name = db.Column(db.String(100), unique=True, nullable=False, index=True)
    created_by = db.Column(db.String(50))
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

class GasTypeHistory(db.Model):
    __tablename__ = 'gas_type_history'
    id = db.Column(db.Integer, primary_key=True)
    cylinder_id = db.Column(db.Integer, db.ForeignKey('cylinders.id'), nullable=False)
    old_gas_type = db.Column(db.String(50))
    entry_source = db.Column(db.String(50), default='qr')
    new_gas_type = db.Column(db.String(50))
    entry_source = db.Column(db.String(50), default='qr')
    changed_by = db.Column(db.String(50))
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

class PendingCylinderReview(db.Model):
    __tablename__ = 'pending_cylinder_reviews'
    id = db.Column(db.Integer, primary_key=True)
    entered_id = db.Column(db.String(100), nullable=False, index=True)
    scan_date = db.Column(db.String(50), nullable=False)
    scan_time = db.Column(db.String(50))
    staff_member = db.Column(db.String(100))
    customer = db.Column(db.String(255))
    action = db.Column(db.String(50))
    gas_type = db.Column(db.String(50))
    status = db.Column(db.String(20), default='pending', index=True) # pending, mapped, registered, rejected
    resolved_by = db.Column(db.String(100))
    resolved_at = db.Column(db.DateTime)
    mapped_to_uid = db.Column(db.String(100))
    notes = db.Column(db.Text)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    def to_dict(self):
        return {
            'id': self.id,
            'entered_id': self.entered_id,
            'scan_date': self.scan_date,
            'scan_time': self.scan_time or '',
            'staff_member': self.staff_member or '',
            'customer': self.customer or '',
            'action': self.action or '',
            'gas_type': self.gas_type or '',
            'status': self.status or 'pending',
            'resolved_by': self.resolved_by or '',
            'resolved_at': self.resolved_at.strftime('%d-%m-%Y %H:%M') if self.resolved_at else '',
            'mapped_to_uid': self.mapped_to_uid or '',
            'notes': self.notes or '',
            'created_at': self.created_at.strftime('%d-%m-%Y %H:%M') if self.created_at else '',
        }


# ─── New Daily Tank Reading System Models (Isolated MetaData) ──────────────────
# Completely isolated from db.metadata so db.create_all() never creates them.
# Schema creation is strictly managed by migrations/007_tank_levels.sql.

from sqlalchemy.orm import declarative_base

tank_level_meta = db.MetaData()
TankLevelBase = declarative_base(metadata=tank_level_meta)


class TankLevelModel(TankLevelBase):
    __tablename__ = 'tank_level_models'
    id          = db.Column(db.Integer, primary_key=True)
    model_name  = db.Column(db.String(100), unique=True, nullable=False)
    description = db.Column(db.Text)
    created_at  = db.Column(db.DateTime, default=datetime.utcnow)

    def to_dict(self):
        return {
            'id': self.id,
            'model_name': self.model_name,
            'description': self.description or '',
            'created_at': self.created_at.strftime('%Y-%m-%d %H:%M') if self.created_at else '',
        }


class TankLevelChartRow(TankLevelBase):
    __tablename__ = 'tank_level_chart_rows'
    id         = db.Column(db.Integer, primary_key=True)
    model_id   = db.Column(db.Integer, db.ForeignKey('tank_level_models.id', ondelete='CASCADE'), nullable=False)
    gas        = db.Column(db.String(50), nullable=False)
    mmwc       = db.Column(db.Numeric(10, 2), nullable=False)
    litres     = db.Column(db.Numeric(12, 2), nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)


class TankLevelFactor(TankLevelBase):
    __tablename__ = 'tank_level_factors'
    id           = db.Column(db.Integer, primary_key=True)
    gas          = db.Column(db.String(50), unique=True, nullable=False)
    kg_per_litre = db.Column(db.Numeric(10, 4), nullable=False)
    sm3_per_kg   = db.Column(db.Numeric(10, 4), nullable=False)
    updated_at   = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

    def to_dict(self):
        return {
            'id': self.id,
            'gas': self.gas,
            'kg_per_litre': float(self.kg_per_litre),
            'sm3_per_kg': float(self.sm3_per_kg),
            'updated_at': self.updated_at.strftime('%Y-%m-%d %H:%M') if self.updated_at else '',
        }


class TankLevelTank(TankLevelBase):
    __tablename__ = 'tank_level_tanks'
    id                    = db.Column(db.Integer, primary_key=True)
    name                  = db.Column(db.String(100), unique=True, nullable=False)
    gas                   = db.Column(db.String(50), nullable=False)
    gauge_type            = db.Column(db.String(50), nullable=False, default='mmwc_plate')
    chart_model           = db.Column(db.String(100))
    full_level_litres     = db.Column(db.Numeric(12, 2))
    default_pressure_unit = db.Column(db.String(20), nullable=False, default='kg/cm2')
    location_notes        = db.Column(db.Text)
    display_order         = db.Column(db.Integer, nullable=False, default=0)
    is_active             = db.Column(db.Boolean, nullable=False, default=True)
    created_at            = db.Column(db.DateTime, default=datetime.utcnow)
    updated_at            = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

    def to_dict(self):
        return {
            'id': self.id,
            'name': self.name,
            'gas': self.gas,
            'gauge_type': self.gauge_type or 'mmwc_plate',
            'chart_model': self.chart_model or '',
            'default_pressure_unit': self.default_pressure_unit or 'kg/cm2',
            'location_notes': self.location_notes or '',
            'display_order': self.display_order or 0,
            'is_active': bool(self.is_active),
        }


class TankLevelReading(TankLevelBase):
    __tablename__ = 'tank_level_readings'
    id                = db.Column(db.Integer, primary_key=True)
    tank_id           = db.Column(db.Integer, db.ForeignKey('tank_level_tanks.id'), nullable=False)
    reading_date      = db.Column(db.Date, nullable=False)
    reading_time      = db.Column(db.Time)
    gauge_reading     = db.Column(db.Numeric(12, 3), nullable=False)
    gauge_unit        = db.Column(db.String(20), nullable=False)
    pressure_value    = db.Column(db.Numeric(10, 2))
    pressure_unit     = db.Column(db.String(20), nullable=False, default='kg/cm2')
    kg                = db.Column(db.Numeric(14, 4))
    sm3               = db.Column(db.Numeric(14, 4))
    chart_model_used  = db.Column(db.String(100))
    gauge_type_used   = db.Column(db.String(50), nullable=False)
    kg_per_litre_used = db.Column(db.Numeric(10, 4), nullable=False)
    sm3_per_kg_used   = db.Column(db.Numeric(10, 4), nullable=False)
    status            = db.Column(db.String(50), nullable=False, default='ok')
    is_test           = db.Column(db.Boolean, nullable=False, default=False)
    recorded_by       = db.Column(db.String(100))
    notes             = db.Column(db.Text)
    created_at        = db.Column(db.DateTime, default=datetime.utcnow)
    updated_at        = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

    def to_public_dict(self):
        """Public representation including computed litres, kg, and SM3."""
        litres_val = (
            round(float(self.kg) / float(self.kg_per_litre_used), 1)
            if (self.kg is not None and self.kg_per_litre_used and float(self.kg_per_litre_used) > 0)
            else None
        )
        return {
            'id': self.id,
            'tank_id': self.tank_id,
            'reading_date': self.reading_date.strftime('%Y-%m-%d') if self.reading_date else '',
            'reading_time': self.reading_time.strftime('%H:%M') if self.reading_time else '',
            'gauge_reading': float(self.gauge_reading) if self.gauge_reading is not None else None,
            'gauge_unit': self.gauge_unit,
            'pressure_value': float(self.pressure_value) if self.pressure_value is not None else None,
            'pressure_unit': self.pressure_unit or 'kg/cm2',
            'litres': litres_val,
            'kg': round(float(self.kg), 1) if self.kg is not None else None,
            'kg_raw': float(self.kg) if self.kg is not None else None,
            'sm3': round(float(self.sm3), 1) if self.sm3 is not None else None,
            'sm3_raw': float(self.sm3) if self.sm3 is not None else None,
            'chart_model_used': self.chart_model_used or '',
            'gauge_type_used': self.gauge_type_used,
            'kg_per_litre_used': float(self.kg_per_litre_used),
            'sm3_per_kg_used': float(self.sm3_per_kg_used),
            'status': self.status,
            'is_test': bool(self.is_test),
            'recorded_by': self.recorded_by or '',
            'notes': self.notes or '',
        }


TankLevelModel.query = db.session.query_property()
TankLevelChartRow.query = db.session.query_property()
TankLevelFactor.query = db.session.query_property()
TankLevelTank.query = db.session.query_property()
TankLevelReading.query = db.session.query_property()
