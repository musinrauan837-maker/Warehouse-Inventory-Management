from locust import HttpUser, task, between


class WarehouseUser(HttpUser):
    wait_time = between(1, 3)

    def on_start(self):
        response = self.client.post(
            "/login",
            data={
                "username": "user",
                "password": "user123"
            },
            name="/login"
        )

        if response.status_code not in (200, 302):
            print("Login failed:", response.status_code)

    @task(3)
    def get_equipment(self):
        self.client.get(
            "/api/equipment",
            name="/api/equipment"
        )

    @task(1)
    def get_equipment_details(self):
        response = self.client.get(
            "/api/equipment",
            name="/api/equipment (for details)"
        )

        if response.status_code == 200:
            data = response.json()
            items = data.get("equipment", [])

            if items:
                item_id = items[0]["id"]

                self.client.get(
                    f"/api/equipment/{item_id}",
                    name="/api/equipment/[id]"
                )
