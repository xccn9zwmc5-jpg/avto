import os
from flask import Flask, jsonify, render_template, request
import pyodbc
from datetime import datetime

app = Flask(__name__)


def get_db_connection():
    base_dir = os.path.abspath(os.path.dirname(__file__))
    db_path = os.path.join(base_dir, "avtomoyka.accdb")
    conn_str = (
        r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
        f"DBQ={db_path};"
    )
    return pyodbc.connect(conn_str)


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/manager")
def manager_panel():
    return render_template("manager.html")


@app.route("/api/services", methods=["GET"])
def get_services():
    try:
        selected_cat = request.args.get("category", "").strip()

        conn = get_db_connection()
        cursor = conn.cursor()

        cursor.execute("SELECT * FROM Usluga")
        u_cols = [c[0] for c in cursor.description]

        cursor.execute("SELECT * FROM kategorii_usl")
        k_cols = [c[0] for c in cursor.description]

        cursor.execute("SELECT * FROM Avtohimia")
        a_cols = [c[0] for c in cursor.description]

        query = f"""
            SELECT 
                U.[{u_cols[0]}], 
                U.[{u_cols[1]}], 
                K.[{k_cols[1]}], 
                K.[{k_cols[2]}],
                A.[{a_cols[1]}], 
                U.[{u_cols[3]}],
                U.[{u_cols[2]}]
            FROM ((Usluga AS U
            LEFT JOIN kategorii_usl AS K ON U.[{u_cols[4]}] = K.[{k_cols[0]}])
            LEFT JOIN Avtohimia AS A ON U.[{u_cols[5]}] = A.[{a_cols[0]}])
        """

        params = []
        if selected_cat and selected_cat != "Все":
            query += f" WHERE K.[{k_cols[1]}] = ?"
            params.append(selected_cat)

        cursor.execute(query, params)

        services = []
        for row in cursor.fetchall():
            services.append({
                "Id_услуги": row[0],
                "Название_ус": row[1],
                "Категория": row[2] if row[2] else "Общая",
                "Описание": row[3] if row[3] else "",
                "Автохимия": row[4] if row[4] else "Стандартный состав",
                "Длительность": int(row[5]) if row[5] else 30,
                "Цена": float(row[6]) if row[6] else 0.0
            })

        cursor.close()
        conn.close()
        return jsonify(services)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/orders/create", methods=["POST"])
def create_order():
    try:
        data = request.json
        name = data.get("client_name", "").strip()
        phone = data.get("client_phone", "").strip()
        email = data.get("client_email", "").strip()
        gos_nomer = data.get("gos_nomer", "").strip()
        marka = data.get("marka", "").strip()
        items = data.get("items", [])
        total_price = float(data.get("total_price", 0))

        conn = get_db_connection()
        cursor = conn.cursor()

        cursor.execute("SELECT * FROM Client")
        c_cols = [c[0] for c in cursor.description]
        client_id = None
        for row in cursor.fetchall():
            if str(row[1]).strip().lower() == name.lower() and str(row[2]).strip() == phone:
                client_id = row[0]
                break

        if not client_id:
            cursor.execute(
                f"INSERT INTO Client ([{c_cols[1]}], [{c_cols[2]}], [{c_cols[3]}]) VALUES (?, ?, ?)",
                (name, phone, email)
            )
            cursor.execute("SELECT @@IDENTITY")
            client_id = cursor.fetchone()[0]

        cursor.execute("SELECT * FROM Avto")
        av_cols = [c[0] for c in cursor.description]
        avto_id = None
        for row in cursor.fetchall():
            if str(row[1]).strip().lower() == gos_nomer.lower():
                avto_id = row[0]
                break

        if not avto_id:
            cursor.execute(
                f"INSERT INTO Avto ([{av_cols[1]}], [{av_cols[2]}], [{av_cols[3]}]) VALUES (?, ?, ?)",
                (gos_nomer, marka, client_id)
            )
            cursor.execute("SELECT @@IDENTITY")
            avto_id = cursor.fetchone()[0]

        cursor.execute("SELECT * FROM Sotrudnik")
        sotr_row = cursor.fetchone()
        sotr_id = sotr_row[0] if sotr_row else None

        cursor.execute("SELECT * FROM Zakaz")
        z_cols = [c[0] for c in cursor.description]
        current_date = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        cursor.execute(
            f"INSERT INTO Zakaz ([{z_cols[1]}], [{z_cols[2]}], [{z_cols[3]}], [{z_cols[4]}], [{z_cols[5]}]) VALUES (?, ?, ?, ?, ?)",
            (current_date, "В очереди", total_price, avto_id, sotr_id)
        )
        cursor.execute("SELECT @@IDENTITY")
        zakaz_id = cursor.fetchone()[0]

        cursor.execute("SELECT * FROM Poz_zakaza")
        pz_cols = [c[0] for c in cursor.description]
        for item in items:
            cursor.execute(
                f"INSERT INTO Poz_zakaza ([{pz_cols[1]}], [{pz_cols[2]}], [{pz_cols[3]}], [{pz_cols[4]}]) VALUES (?, ?, ?, ?)",
                (int(item["qty"]), float(item["price"]), zakaz_id, int(item["id"]))
            )

        conn.commit()
        cursor.close()
        conn.close()
        return jsonify({"success": True, "zakaz_id": zakaz_id})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/manager/orders", methods=["GET"])
def get_orders():
    try:
        conn = get_db_connection()
        cursor = conn.cursor()

        cursor.execute("SELECT * FROM Zakaz")
        z_cols = [c[0] for c in cursor.description]

        cursor.execute("SELECT * FROM Avto")
        av_cols = [c[0] for c in cursor.description]

        cursor.execute("SELECT * FROM Client")
        c_cols = [c[0] for c in cursor.description]

        cursor.execute("SELECT * FROM Sotrudnik")
        s_cols = [c[0] for c in cursor.description]

        query = f"""
            SELECT 
                Z.[{z_cols[0]}], 
                Z.[{z_cols[1]}], 
                C.[{c_cols[1]}], 
                A.[{av_cols[2]}], 
                A.[{av_cols[1]}], 
                S.[{s_cols[1]}],
                Z.[{z_cols[3]}], 
                Z.[{z_cols[2]}]
            FROM (((Zakaz AS Z
            LEFT JOIN Avto AS A ON Z.[{z_cols[4]}] = A.[{av_cols[0]}])
            LEFT JOIN Client AS C ON A.[{av_cols[3]}] = C.[{c_cols[0]}])
            LEFT JOIN Sotrudnik AS S ON Z.[{z_cols[5]}] = S.[{s_cols[0]}])
            ORDER BY Z.[{z_cols[0]}] DESC;
        """
        cursor.execute(query)

        orders = []
        for row in cursor.fetchall():
            orders.append({
                "Id_заказа": row[0],
                "Дата": str(row[1]) if row[1] else "",
                "Клиент": row[2] if row[2] else "Не указан",
                "Авто": f"{row[3]} ({row[4]})" if row[3] else "Не указано",
                "Сотрудник": row[5] if row[5] else "Не назначен",
                "Итоговая_сумма": float(row[6]) if row[6] else 0.0,
                "Статус": row[7] if row[7] else "В очереди"
            })

        cursor.close()
        conn.close()
        return jsonify(orders)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/manager/add_supply", methods=["POST"])
def add_supply():
    try:
        data = request.json
        himia_name = data.get("himia_name", "").strip()
        ed_izm = data.get("ed_izm", "л").strip()
        supplier = data.get("supplier", "").strip()
        qty = int(data.get("qty", 0))
        buy_price = float(data.get("buy_price", 0))

        conn = get_db_connection()
        cursor = conn.cursor()

        cursor.execute("SELECT * FROM Avtohimia")
        him_cols = [col[0] for col in cursor.description]
        rows = cursor.fetchall()

        him_id = None
        current_stock = 0
        for row in rows:
            if str(row[1]).strip().lower() == himia_name.lower():
                him_id = row[0]
                try:
                    current_stock = int(float(str(row[3]).replace(',', '.')))
                except Exception:
                    current_stock = 0
                break

        if him_id:
            new_stock = current_stock + qty
            cursor.execute(
                f"UPDATE Avtohimia SET [{him_cols[3]}] = ? WHERE [{him_cols[0]}] = ?",
                (new_stock, him_id)
            )
        else:
            cursor.execute(
                f"INSERT INTO Avtohimia ([{him_cols[1]}], [{him_cols[2]}], [{him_cols[3]}]) VALUES (?, ?, ?)",
                (himia_name, ed_izm, qty)
            )
            cursor.execute("SELECT @@IDENTITY")
            him_id = cursor.fetchone()[0]

        cursor.execute("SELECT * FROM postavki")
        post_cols = [col[0] for col in cursor.description]

        total_buy = qty * buy_price
        cur_date = datetime.now().strftime("%Y-%m-%d")
        cursor.execute(
            f"INSERT INTO postavki ([{post_cols[1]}], [{post_cols[2]}], [{post_cols[3]}], [{post_cols[4]}], [{post_cols[5]}], [{post_cols[6]}]) VALUES (?, ?, ?, ?, ?, ?)",
            (cur_date, supplier, qty, buy_price, total_buy, him_id)
        )

        conn.commit()
        cursor.close()
        conn.close()
        return jsonify({"success": True})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/manager/add_only_service", methods=["POST"])
def add_only_service():
    try:
        data = request.json
        service_name = data.get("service_name", "").strip()
        category_name = data.get("category_name", "").strip()
        price = float(data.get("price", 0))
        duration = int(data.get("duration", 30))
        him_id = int(data.get("himia_id"))

        conn = get_db_connection()
        cursor = conn.cursor()

        cursor.execute("SELECT * FROM kategorii_usl")
        cat_cols = [col[0] for col in cursor.description]
        cat_id = None
        for row in cursor.fetchall():
            if str(row[1]).strip().lower() == category_name.lower():
                cat_id = row[0]
                break

        if not cat_id:
            cursor.execute(
                f"INSERT INTO kategorii_usl ([{cat_cols[1]}], [{cat_cols[2]}]) VALUES (?, ?)",
                (category_name, "Услуги автомойки")
            )
            cursor.execute("SELECT @@IDENTITY")
            cat_id = cursor.fetchone()[0]

        cursor.execute("SELECT * FROM Usluga")
        usl_cols = [col[0] for col in cursor.description]

        cursor.execute(
            f"INSERT INTO Usluga ([{usl_cols[1]}], [{usl_cols[2]}], [{usl_cols[3]}], [{usl_cols[4]}], [{usl_cols[5]}]) VALUES (?, ?, ?, ?, ?)",
            (service_name, price, duration, cat_id, him_id)
        )

        conn.commit()
        cursor.close()
        conn.close()
        return jsonify({"success": True})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/manager/himia", methods=["GET"])
def get_himia():
    try:
        conn = get_db_connection()
        cursor = conn.cursor()
        cursor.execute("SELECT * FROM Avtohimia ORDER BY 1 ASC;")
        items = [
            {"id": r[0], "name": r[1], "unit": r[2], "stock": r[3]}
            for r in cursor.fetchall()
        ]
        cursor.close()
        conn.close()
        return jsonify(items)
    except Exception as e:
        return jsonify({"error": str(e)}), 500

# API: Удаление заказа (сначала удаляем его позиции из Poz_zakaza, затем сам заказ)
@app.route("/api/manager/delete_order/<int:order_id>", methods=["DELETE"])
def delete_order(order_id):
    try:
        conn = get_db_connection()
        cursor = conn.cursor()

        cursor.execute("SELECT * FROM Poz_zakaza")
        pz_cols = [c[0] for c in cursor.description]
        cursor.execute(f"DELETE FROM Poz_zakaza WHERE [{pz_cols[3]}] = ?", (order_id,))

        cursor.execute("SELECT * FROM Zakaz")
        z_cols = [c[0] for c in cursor.description]
        cursor.execute(f"DELETE FROM Zakaz WHERE [{z_cols[0]}] = ?", (order_id,))

        conn.commit()
        cursor.close()
        conn.close()
        return jsonify({"success": True})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


# API: Удаление услуги из прайс-листа
@app.route("/api/manager/delete_service/<int:service_id>", methods=["DELETE"])
def delete_service(service_id):
    try:
        conn = get_db_connection()
        cursor = conn.cursor()

        cursor.execute("SELECT * FROM Usluga")
        u_cols = [c[0] for c in cursor.description]
        cursor.execute(f"DELETE FROM Usluga WHERE [{u_cols[0]}] = ?", (service_id,))

        conn.commit()
        cursor.close()
        conn.close()
        return jsonify({"success": True})
    except Exception as e:
        return jsonify({"success": False, "error": "Нельзя удалить услугу, которая уже есть в заказах (сначала удалите эти заказы). Детали: " + str(e)}), 500


# API: Удаление автохимии (сначала удаляем связанные поставки, затем саму химию)
@app.route("/api/manager/delete_himia/<int:himia_id>", methods=["DELETE"])
def delete_himia(himia_id):
    try:
        conn = get_db_connection()
        cursor = conn.cursor()

        cursor.execute("SELECT * FROM postavki")
        p_cols = [c[0] for c in cursor.description]
        cursor.execute(f"DELETE FROM postavki WHERE [{p_cols[6]}] = ?", (himia_id,))

        cursor.execute("SELECT * FROM Avtohimia")
        a_cols = [c[0] for c in cursor.description]
        cursor.execute(f"DELETE FROM Avtohimia WHERE [{a_cols[0]}] = ?", (himia_id,))

        conn.commit()
        cursor.close()
        conn.close()
        return jsonify({"success": True})
    except Exception as e:
        return jsonify({"success": False, "error": "Нельзя удалить химию, привязанную к услуге (сначала удалите эту услугу). Детали: " + str(e)}), 500

@app.route("/api/manager/update_status/<int:order_id>", methods=["POST"])
def update_order_status(order_id):
    try:
        data = request.json
        new_status = data.get("status", "").strip()

        conn = get_db_connection()
        cursor = conn.cursor()

        cursor.execute("SELECT * FROM Zakaz")
        z_cols = [c[0] for c in cursor.description]

        # z_cols[2] — это столбец статуса, z_cols[0] — Id_заказа
        cursor.execute(
            f"UPDATE Zakaz SET [{z_cols[2]}] = ? WHERE [{z_cols[0]}] = ?",
            (new_status, order_id)
        )

        conn.commit()
        cursor.close()
        conn.close()
        return jsonify({"success": True})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500

@app.route("/api/manager/update_himia_stock/<int:himia_id>", methods=["POST"])
def update_himia_stock(himia_id):
    try:
        data = request.json
        new_stock = int(data.get("stock", 0))

        conn = get_db_connection()
        cursor = conn.cursor()

        cursor.execute("SELECT * FROM Avtohimia")
        a_cols = [c[0] for c in cursor.description]

        # a_cols[3] — столбец остатка, a_cols[0] — ID автохимии
        cursor.execute(
            f"UPDATE Avtohimia SET [{a_cols[3]}] = ? WHERE [{a_cols[0]}] = ?",
            (new_stock, himia_id)
        )

        conn.commit()
        cursor.close()
        conn.close()
        return jsonify({"success": True})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5001, debug=True)
