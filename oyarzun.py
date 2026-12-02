# -*- coding: utf-8 -*-
"""
Port a Python de la macro VBA 'Hedgerow_interception' del full
Radiation_Interception_Model_para_VID.xlsm (R. Oyarzun, WSU, 2003/2005),
reproduïda funció per funció.

Les entrades angulars (latitud, longitud, meridià estàndard, pendent,
orientació i azimut de la fila) són en radians, com les llegeix la macro de
la columna G del full Input.
"""
import math

PI = 3.14159265358979


class Oyarzun:
    def __init__(self, doy, rs, poros,
                 elev=298.0,
                 lat=0.72256631,          # 41,4°
                 lon=0.00453786,          # 0,26°
                 std_meridian=2.0943951,  # 120°
                 slope=0.0, aspect=0.0,
                 row_azimuth=0.52359878,  # 30°
                 row_height=2.65789795, h_insert=1.1,
                 row_width=0.7, row_width_along=1.7,
                 row_spacing=2.5, row_spacing_along=1.7,
                 par_alfa=0.85, rs_alfa=0.5, pg=0.5):
        self.DOY, self.Rs, self.P = int(doy), float(rs), float(poros)
        self.elev, self.lat, self.lon, self.std = elev, lat, lon, std_meridian
        self.slope, self.aspect = slope, aspect
        self.az = row_azimuth
        self.H, self.hb = row_height, h_insert
        # la macro retalla l'amplada si supera la separació
        self.W = min(row_width, row_spacing)
        self.WA = min(row_width_along, row_spacing_along)
        self.D, self.DA = row_spacing, row_spacing_along
        self.par_alfa, self.rs_alfa, self.PG = par_alfa, rs_alfa, pg

    # ---------------------------------------------------------------- sol
    def declin(self):
        d = self.DOY
        sind = 0.39785 * math.sin(4.869 + 0.0172 * d
                                  + 0.03345 * math.sin(6.224 + 0.0172 * d))
        return math.atan(sind / math.sqrt(1 - sind * sind))

    def noon(self):
        f = (279.575 + 0.9856 * self.DOY) * PI / 180
        et = (-104.7 * math.sin(f) + 596.2 * math.sin(2 * f)
              + 4.3 * math.sin(3 * f) - 12.7 * math.sin(4 * f)
              - 429.3 * math.cos(f) - 2 * math.cos(2 * f)
              + 19.3 * math.cos(3 * f)) / 3600
        lc = (self.std - self.lon) / 15
        return 12 - lc - et

    def zenith(self, hour):
        dec = self.declin()
        t0 = self.noon()
        cosz = (math.sin(self.lat) * math.sin(dec)
                + math.cos(self.lat) * math.cos(dec)
                * math.cos(0.2618 * (hour - t0)))
        cosz = max(-1.0, min(1.0, cosz))
        sinz = math.sqrt(1 - cosz * cosz)
        if cosz < 0:
            return PI / 2
        if sinz == 0:
            return 0.0
        return PI / 2 - math.atan(cosz / sinz)

    def azimuth(self, hour):
        z = self.zenith(hour)
        dec = self.declin()
        noon = self.noon()
        if z < 1.57079637050628:
            cosaz = -(math.sin(dec) - math.cos(z) * math.sin(self.lat)) / (
                math.cos(self.lat) * math.sin(z))
        else:
            cosaz = 0.0
        if hour >= noon:
            cosaz = -cosaz
        v = 1 - cosaz * cosaz
        sinaz = math.sqrt(v) if v > 0 else 0.0
        if sinaz == 0:
            sinaz = 0.000001
        if hour < noon:
            return PI / 2 - math.atan(cosaz / sinaz)
        return 3 / 2 * PI - math.atan(cosaz / sinaz)

    def half_day(self):
        dec = self.declin()
        coshs = (-math.sin(self.lat) * math.sin(dec)) / (
            math.cos(self.lat) * math.cos(dec))
        coshs = max(-1.0, min(1.0, coshs))
        sinhs = math.sqrt(1 - coshs * coshs)
        if sinhs == 0:
            return 0.0
        return PI / 2 - math.atan(coshs / sinhs)

    def sunrise(self):
        return self.noon() - (self.half_day() * 180 / PI) / 15

    def sunset(self):
        return self.noon() + (self.half_day() * 180 / PI) / 15

    def daily_extrat(self):
        dd = 1 + 0.0334 * math.cos(0.01721 * self.DOY - 0.0552)
        hd = self.half_day()
        dec = self.declin()
        return 117.5 * dd * (hd * math.sin(self.lat) * math.sin(dec)
                             + math.cos(self.lat) * math.cos(dec)
                             * math.sin(hd)) / PI

    def hourly_extrat(self, hour):
        return max(0.0, 1360 * math.cos(self.zenith(hour)))

    # ------------------------------------------------------- atmosfera
    def m(self, hour):
        pa = 101.3 * math.exp(-self.elev / 8200)
        z = self.zenith(hour)
        cz = math.cos(z)
        if cz <= 0:
            return 0.0
        return max(0.0, (pa / 101.3) * (1 / cz))

    def transmiss(self):
        return self.Rs / self.daily_extrat()

    def diff_rad(self, hour):
        z = self.zenith(hour)
        return 0.3 * (1 - self.transmiss() ** self.m(hour)) * 1360 * math.cos(z)

    # --------------------------------------------------------- geometria
    def cos_incid(self, hour):
        z = self.zenith(hour)
        a = self.azimuth(hour)
        ci = (math.cos(self.slope) * math.cos(z)
              + math.sin(self.slope) * math.sin(z) * math.cos(a - self.aspect))
        return max(0.0, ci)

    def beta(self, hour):
        z = self.zenith(hour)
        cz = math.cos(z)
        if cz == 0:
            return 1000.0
        acf = self.cos_incid(hour) / cz
        return 0.0 if acf <= 0 else (1000.0 if acf >= 1000 else acf)

    def scf(self, hour):
        a = self.azimuth(hour)
        d = abs(a - self.aspect)
        if d < PI * 0.25:
            s = math.cos(self.slope)
        elif d < PI * 0.75:
            s = 1.0
        elif d < PI * 1.25:
            s = 1 / math.cos(self.slope)
        elif d < PI * 1.75:
            s = 1.0
        else:
            s = math.cos(self.slope)
        return max(0.0, s)

    def shadow(self, hour, h, along=False):
        z = self.zenith(hour)
        a = self.azimuth(hour)
        k = abs(math.cos(a - self.az)) if along else abs(math.sin(a - self.az))
        return max(0.0, h * math.tan(z) * k)

    def fos(self, hour):
        s = self.scf(hour)
        sl = (self.shadow(hour, self.H) - self.shadow(hour, self.hb)) * s
        sla = (self.shadow(hour, self.H, True)
               - self.shadow(hour, self.hb, True)) * s
        t = (((sl + self.W) * self.WA) + ((self.WA + sla) * self.W)
             - (self.W * self.WA)) / (self.D * self.DA)
        return min(1.0, t)

    def porosity(self, hour, alfa):
        noon, sr, ss = self.noon(), self.sunrise(), self.sunset()
        if hour < noon:
            cp = (self.P / (noon - sr)) * (hour - sr)
        elif hour == noon:
            cp = self.P
        else:
            cp = self.P - self.P * (hour - noon) / (ss - noon)
        if cp < 0.0000001:
            return 0.0
        return math.exp(math.log(cp) * (alfa ** 0.5))

    def effic(self, hour, alfa):
        return self.fos(hour) * (1 - self.porosity(hour, alfa))

    # ------------------------------------------------------------- bucle
    def run(self):
        der = self.daily_extrat()
        fdiff, fbeam, par_corr, rs_corr = {}, {}, {}, {}
        daily_par = daily_rs = 0.0
        for h in range(1, 25):
            her = self.hourly_extrat(h)
            hrs = her * self.Rs / der
            if hrs == 0:
                fd = 0.0
            elif self.diff_rad(h) > hrs:
                fd = 0.95
            else:
                fd = self.diff_rad(h) / hrs
            fdiff[h], fbeam[h] = fd, 1 - fd
            rsd, rsb = hrs * fd, hrs * (1 - fd)
            rsd_c = rsd * (1 + math.cos(self.slope)) / 2
            rsb_c = rsb * self.beta(h)
            rs_corr[h] = rsd_c + rsb_c
            par_corr[h] = (rsd_c + rsb_c) * self.PG
            daily_par += par_corr[h] * 3600 / 1e6
            daily_rs += rs_corr[h] * 3600 / 1e6

        # transmitància difusa diària
        tsr, tss = int(self.sunrise()), int(self.sunset())
        acc = 0.0
        for h in range(tsr + 1, tss + 1):
            acc += ((1 - self.effic(h, self.par_alfa))
                    * math.sin(self.zenith(h)) * math.cos(self.zenith(h))
                    * abs(self.zenith(h - 1) - self.zenith(h)))
        a_diff = 2 * acc
        if a_diff > 0.9:
            a_diff = 0.9
        fi_diff = 1 - a_diff

        fipar_h, fdipar = {}, 0.0
        for h in range(1, 25):
            if self.hourly_extrat(h) == 0:
                fipar_h[h] = 0.0
                continue
            fdir = self.effic(h, self.par_alfa)
            fipar_h[h] = fdir * fbeam[h] + fi_diff * fdiff[h]
            fdipar += fipar_h[h] * par_corr[h] * 3600 / 1e6

        return {"fipar_hourly": fipar_h,
                "fipar_daily": fdipar / daily_par if daily_par else 0.0,
                "daily_par": daily_par}


def fipar_hora(doy, rs, poros, hora_utc, **kw):
    """fIPAR instantània interpolada linealment entre hores senceres."""
    r = Oyarzun(doy, rs, poros, **kw).run()["fipar_hourly"]
    h0 = int(math.floor(hora_utc))
    w = hora_utc - h0
    a = r.get(h0, 0.0)
    b = r.get(h0 + 1, 0.0)
    return a + (b - a) * w


def ajusta_porositat(doy, rs, fipar_mesurada, hora_utc, pas=0.005, **kw):
    """
    Busca la porositat al migdia que fa que la fIPAR horària del model a
    l'hora de mesura sigui igual a la mesurada. Retorna (p, fIPAR diària,
    estat). Igual que el full: taula de p = 0 a 1 amb pas 0,005 i
    interpolació sobre la taula.
    """
    ps = [i * pas for i in range(int(1 / pas) + 1)]
    taula = []
    for p in ps:
        r = Oyarzun(doy, rs, p, **kw).run()
        h0 = int(math.floor(hora_utc))
        w = hora_utc - h0
        a = r["fipar_hourly"].get(h0, 0.0)
        b = r["fipar_hourly"].get(h0 + 1, 0.0)
        taula.append((p, a + (b - a) * w, r["fipar_daily"]))
    # la fIPAR horària decreix amb la porositat
    fmax = taula[0][1]
    if fipar_mesurada > fmax:
        return taula[0][0], taula[0][2], "Fora de rang: supera el màxim del model"
    fmin = taula[-1][1]
    if fipar_mesurada < fmin:
        return taula[-1][0], taula[-1][2], "Fora de rang: per sota del mínim"
    for i in range(1, len(taula)):
        p1, f1, d1 = taula[i - 1]
        p2, f2, d2 = taula[i]
        if (f1 - fipar_mesurada) * (f2 - fipar_mesurada) <= 0:
            if f1 == f2:
                return p1, d1, "OK"
            t = (f1 - fipar_mesurada) / (f1 - f2)
            return p1 + t * (p2 - p1), d1 + t * (d2 - d1), "OK"
    return taula[-1][0], taula[-1][2], "Fora de rang"


if __name__ == "__main__":
    # comprovació 1: la del full de notes (DOY 204, Rs 27,9, p 0,36)
    r = Oyarzun(204, 27.9, 0.36).run()
    print("DOY 204, Rs 27,9, p 0,36 -> fIPAR diari = %.5f   (esperat 0,54276)"
          % r["fipar_daily"])
    # comprovació 2: la parcel·la 1 del 3 de juny de l'assaig ADAPTEX
    p, fd, est = ajusta_porositat(154, 31.0, 0.20, 14.3333 - 2)
    print("03/06, fIPAR 0,20 a les 14:20 locals -> p = %.6f, fIPAR diari = %.6f  (%s)"
          % (p, fd, est))
    print("   esperat: p = 0,643706, fIPAR diari = 0,406903")
