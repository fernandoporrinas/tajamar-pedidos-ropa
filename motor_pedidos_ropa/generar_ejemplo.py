#!/usr/bin/env python3
"""Genera un ejemplo realista de tabla de pedidos para CD Tajamar."""

from pathlib import Path

from openpyxl import Workbook

HEADERS = [
    "Equipo/Categoría",
    "Jugador",
    "Dorsal",
    "Prenda",
    "Talla",
    "Cantidad",
    "Nombre a estampar",
    "Observaciones",
    "Estado",
]

ROWS = [
    ["Liga VIPS 1ª Nacional", "Álvaro Ruiz", 4, "Camiseta juego blanca", "L", 1, "RUIZ", "Titular", "Pedir"],
    ["Liga VIPS 1ª Nacional", "Álvaro Ruiz", 4, "Pantalón juego blanco", "L", 1, "", "", "Pedir"],
    ["Liga VIPS 1ª Nacional", "Diego Martín", 10, "Camiseta juego roja", "L", 1, "MARTÍN", "", "Pedir"],
    ["Liga VIPS 1ª Nacional", "Diego Martín", 10, "Pantalón juego rojo", "L", 1, "", "", "Pedir"],
    ["Sub22 Oro", "Hugo López", 7, "Cubre reversible", "M", 1, "", "", "Pedir"],
    ["Sub22 Oro", "Mario Sánchez", 12, "Camiseta juego blanca", "M", 1, "SÁNCHEZ", "", "Pedir"],
    ["Sub22 Oro", "Mario Sánchez", 12, "Pantalón juego blanco", "M", 1, "", "", "Pedir"],
    ["Sub22 Plata", "Lucas Pérez", 9, "Camiseta juego roja", "M", 1, "PÉREZ", "", "Pedir"],
    ["Sub22 Plata", "Lucas Pérez", 9, "Pantalón juego rojo", "M", 1, "", "", "Pedir"],
    ["Junior", "Pablo Gil", 5, "Cubre entrenamiento", "L", 1, "", "", "Pedir"],
    ["Junior", "Pablo Gil", 5, "Polo paseo", "L", 1, "", "", "No pedir"],
    ["Junior", "Adrián Torres", 8, "Chándal completo", "L", 1, "", "Urgente", "Reservado"],
    ["Cadete", "Nicolás Vega", 11, "Camiseta juego blanca", "M", 1, "VEGA", "", "Pedir"],
    ["Cadete", "Nicolás Vega", 11, "Pantalón juego blanco", "M", 1, "", "", "Pedir"],
    ["Cadete", "Raúl Serrano", 14, "Sudadera capucha", "M", 1, "", "", "Pedir"],
    ["Cadete", "Raúl Serrano", 14, "Cubre reversible", "S", 1, "", "Sin serigrafía", "Pedir"],
    ["Infantil", "Sergio Ramos", 6, "Camiseta juego roja", "S", 1, "RAMOS", "", "Pedir"],
    ["Infantil", "Sergio Ramos", 6, "Pantalón juego rojo", "S", 1, "", "", "Pedir"],
    ["Infantil", "Jorge Cano", 15, "Calcetines técnicos", "39-42", 2, "", "", "No pedir"],
    ["Infantil", "Jorge Cano", 15, "Mochila club", "Única", 1, "", "", "Pedir"],
    ["Alevín", "Iván Nieto", 3, "Camiseta juego blanca", "XS", 1, "NIETO", "", "Pedir"],
    ["Alevín", "Iván Nieto", 3, "Pantalón juego blanco", "XS", 1, "", "", "Pedir"],
    ["Alevín", "Leo Muñoz", 13, "Polo paseo", "XS", 1, "", "", "No pedir"],
    ["Benjamín", "Enzo Díaz", 2, "Camiseta juego roja", "XXS", 1, "ENZO", "", "Pedir"],
    ["Benjamín", "Enzo Díaz", 2, "Pantalón juego rojo", "XXS", 1, "", "", "Pedir"],
    ["Benjamín", "Gael Ortega", 1, "Cubre reversible", "XXS", 1, "", "", "Pedir"],
    ["Benjamín", "Gael Ortega", 1, "Calcetines técnicos", "31-34", 2, "", "", "No pedir"],
    ["Sub22 Plata", "Dani Flores", 0, "Sudadera capucha", "M", 1, "", "sin dorsal", "Pedir"],
    ["Junior", "Iker Bravo", 23, "Mochila club", "Única", 1, "", "", "Pedir"],
    ["Junior", "Iker Bravo", 23, "Anorak Trivor", "L", 1, "", "", ""],
]


def main() -> None:
    out_path = Path("datos") / "pedido_ejemplo_tajamar.xlsx"
    out_path.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "Pedidos"
    ws.append(HEADERS)
    for row in ROWS:
        ws.append(row)

    wb.save(out_path)
    print(f"Ejemplo generado en: {out_path.resolve()}")


if __name__ == "__main__":
    main()
