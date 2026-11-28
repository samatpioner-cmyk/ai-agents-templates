"""Точка безубыточности — стартовая сцена Manim.

Черновой рендер:  manim -ql break_even_scene.py BreakEven
Финальный рендер: manim -qh break_even_scene.py BreakEven

Числа примера: FC = 200 тыс. руб., цена p = 5 тыс. руб./ед., удельные переменные v = 3 тыс. руб./ед.
Q* = FC / (p - v) = 100 ед.
"""
from manim import (
    Axes, Create, DashedLine, Dot, FadeIn, GREEN, GREY_B, ORANGE, RED, DOWN, UP, UR, LEFT,
    Scene, Text, VGroup, Write, BLUE,
)

FC, P, V = 200, 5, 3
Q_STAR = FC / (P - V)  # 100
FONT = "Arial"


class BreakEven(Scene):
    def construct(self):
        title = Text("Точка безубыточности", font=FONT, font_size=40).to_edge(UP)
        self.play(Write(title))

        axes = Axes(
            x_range=[0, 160, 20],
            y_range=[0, 800, 100],
            x_length=9,
            y_length=5,
            axis_config={"include_numbers": True, "font_size": 20},
        ).shift(DOWN * 0.4)
        x_lab = Text("Объём, ед.", font=FONT, font_size=20).next_to(axes.x_axis, DOWN, buff=0.4)
        y_lab = Text("тыс. руб.", font=FONT, font_size=20).next_to(axes.y_axis, UP, buff=0.1)
        self.play(Create(axes), FadeIn(x_lab), FadeIn(y_lab))
        self.wait(0.5)

        # 1. Постоянные затраты
        fc_line = axes.plot(lambda q: FC, x_range=[0, 160], color=GREY_B)
        fc_lab = Text("Постоянные затраты", font=FONT, font_size=18, color=GREY_B)
        fc_lab.next_to(axes.c2p(160, FC), UP, buff=0.1).shift(LEFT * 1.2)
        self.play(Create(fc_line), FadeIn(fc_lab))
        self.wait(1)

        # 2. Совокупные затраты = FC + v*Q
        tc_line = axes.plot(lambda q: FC + V * q, x_range=[0, 160], color=ORANGE)
        tc_lab = Text("Совокупные затраты", font=FONT, font_size=18, color=ORANGE)
        tc_lab.next_to(axes.c2p(160, FC + V * 160), UR, buff=0.05).shift(LEFT * 1.5)
        self.play(Create(tc_line), FadeIn(tc_lab))
        self.wait(1)

        # 3. Выручка = p*Q
        tr_line = axes.plot(lambda q: P * q, x_range=[0, 160], color=GREEN)
        tr_lab = Text("Выручка", font=FONT, font_size=18, color=GREEN)
        tr_lab.next_to(axes.c2p(150, P * 150), LEFT, buff=0.2)
        self.play(Create(tr_line), FadeIn(tr_lab))
        self.wait(1)

        # 4. Зоны убытка и прибыли
        loss = axes.get_area(tc_line, x_range=[0, Q_STAR], bounded_graph=tr_line, color=RED, opacity=0.3)
        profit = axes.get_area(tr_line, x_range=[Q_STAR, 160], bounded_graph=tc_line, color=GREEN, opacity=0.3)
        self.play(FadeIn(loss))
        self.play(FadeIn(profit))

        # 5. Точка безубыточности
        point = Dot(axes.c2p(Q_STAR, P * Q_STAR), color=BLUE, radius=0.09)
        drop = DashedLine(axes.c2p(Q_STAR, P * Q_STAR), axes.c2p(Q_STAR, 0), color=BLUE)
        q_lab = Text(f"Q* = {int(Q_STAR)} ед.", font=FONT, font_size=22, color=BLUE)
        q_lab.next_to(point, LEFT, buff=0.3)
        self.play(FadeIn(point), Create(drop), Write(q_lab))
        self.wait(1)

        formula = VGroup(
            Text("Q* = FC / (p − v)", font=FONT, font_size=26),
            Text(f"= {FC} / ({P} − {V}) = {int(Q_STAR)} ед.", font=FONT, font_size=26),
        ).arrange(DOWN, aligned_edge=LEFT).to_corner(UR).shift(DOWN * 0.9)
        self.play(Write(formula))
        self.wait(3)
