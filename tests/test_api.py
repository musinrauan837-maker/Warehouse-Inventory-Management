import pytest
import app as warehouse_app


@pytest.fixture
def client(tmp_path, monkeypatch):
    test_db = tmp_path / "test_warehouse.db"

    monkeypatch.setattr(warehouse_app, "DB_PATH", str(test_db))

    warehouse_app.app.config.update(TESTING=True)
    warehouse_app.init_db()

    with warehouse_app.app.test_client() as client:
        yield client


@pytest.fixture
def admin_client(client):
    client.post(
        "/login",
        data={
            "username": "admin",
            "password": "admin123"
        }
    )
    return client


@pytest.fixture
def user_client(client):
    client.post(
        "/login",
        data={
            "username": "user",
            "password": "user123"
        }
    )
    return client


def sample_equipment():
    return {
        "name": "Test Laptop",
        "category": "Electronics",
        "quantity": 10,
        "min_quantity": 2,
        "unit": "pcs",
        "location": "Room 101"
    }


def test_api_requires_authentication(client):
    response = client.get("/api/equipment")
    assert response.status_code == 401


def test_admin_can_get_equipment(admin_client):
    response = admin_client.get("/api/equipment")

    assert response.status_code == 200
    assert response.get_json()["success"] is True


def test_admin_can_get_one_equipment(admin_client):
    response = admin_client.get("/api/equipment")

    item_id = response.get_json()["equipment"][0]["id"]

    item_response = admin_client.get(
        f"/api/equipment/{item_id}"
    )

    assert item_response.status_code == 200
    assert item_response.get_json()["success"] is True


def test_admin_can_create_equipment(admin_client):
    response = admin_client.post(
        "/api/equipment",
        json=sample_equipment()
    )

    assert response.status_code == 201
    assert response.get_json()["success"] is True


def test_admin_can_update_equipment(admin_client):
    created = admin_client.post(
        "/api/equipment",
        json=sample_equipment()
    )

    item_id = created.get_json()["equipment"]["id"]

    response = admin_client.put(
        f"/api/equipment/{item_id}",
        json={"name": "Updated Laptop"}
    )

    assert response.status_code == 200
    assert response.get_json()["equipment"]["name"] == "Updated Laptop"


def test_admin_can_delete_equipment(admin_client):
    created = admin_client.post(
        "/api/equipment",
        json=sample_equipment()
    )

    item_id = created.get_json()["equipment"]["id"]

    response = admin_client.delete(
        f"/api/equipment/{item_id}"
    )

    assert response.status_code == 200

    check = admin_client.get(
        f"/api/equipment/{item_id}"
    )

    assert check.status_code == 404


def test_normal_user_cannot_create_equipment(user_client):
    response = user_client.post(
        "/api/equipment",
        json=sample_equipment()
    )

    assert response.status_code == 403


def test_invalid_json_is_rejected(admin_client):
    response = admin_client.post(
        "/api/equipment",
        data="{invalid json",
        content_type="application/json"
    )

    assert response.status_code == 400


def test_wrong_content_type_is_rejected(admin_client):
    response = admin_client.post(
        "/api/equipment",
        data="name=Test",
        content_type="application/x-www-form-urlencoded"
    )

    assert response.status_code == 415


def test_negative_quantity_is_rejected(admin_client):
    data = sample_equipment()
    data["quantity"] = -5

    response = admin_client.post(
        "/api/equipment",
        json=data
    )

    assert response.status_code == 400


def test_missing_equipment_returns_404(admin_client):
    response = admin_client.get("/api/equipment/999999")

    assert response.status_code == 404


def test_empty_password_login_rejected(client):
    client.post("/login", data={
        "username": "admin",
        "password": ""
    })

    response = client.get("/api/equipment")
    assert response.status_code == 401


def test_wrong_password_login_rejected(client):
    client.post("/login", data={
        "username": "admin",
        "password": "wrong_password"
    })

    response = client.get("/api/equipment")
    assert response.status_code == 401
