"""Lane power-budget screening for a modeled 400GBASE-DR4 channel."""

import math
from dataclasses import asdict, dataclass


@dataclass(frozen=True)
class Lane:
    length_m: float
    mated_pairs: int
    attenuation_db_km: float = 0.40
    connector_db: float = 0.50
    splice_count: int = 0
    splice_db: float = 0.10
    bend_db: float = 0.0
    extra_db: float = 0.0
    tx_avg_min_dbm: float = -2.9
    tx_avg_max_dbm: float = 4.0
    rx_avg_floor_dbm: float = -5.9
    rx_overload_dbm: float = 4.0
    tx_oma_dbm: float = 0.5
    secq_db: float = 1.4
    channel_limit_db: float = 3.0
    max_reach_m: float = 500.0

    def evaluate(self):
        inputs = asdict(self)
        if any(not math.isfinite(value) for value in inputs.values()):
            raise ValueError("All lane inputs must be finite")
        nonnegative = (self.length_m, self.mated_pairs, self.attenuation_db_km, self.connector_db,
                       self.splice_count, self.splice_db, self.bend_db, self.extra_db,
                       self.channel_limit_db, self.max_reach_m)
        if min(nonnegative) < 0 or not 0 <= self.secq_db <= 3.4:
            raise ValueError("Losses/counts must be nonnegative and SECQ must be within 0–3.4 dB")
        if self.tx_avg_min_dbm > self.tx_avg_max_dbm or self.rx_avg_floor_dbm > self.rx_overload_dbm:
            raise ValueError("Reversed optical power range")
        for count in (self.mated_pairs, self.splice_count):
            if count != int(count):
                raise ValueError("Connection and splice counts must be integers")
        loss = (self.length_m / 1000 * self.attenuation_db_km + self.mated_pairs * self.connector_db
                + self.splice_count * self.splice_db + self.bend_db + self.extra_db)
        rx_low = self.tx_avg_min_dbm - loss
        rx_high = self.tx_avg_max_dbm - loss
        rx_oma = self.tx_oma_dbm - loss
        sensitivity = max(-3.9, self.secq_db - 5.3)
        margins = {
            "channel": self.channel_limit_db - loss,
            "average_rx_floor": rx_low - self.rx_avg_floor_dbm,
            "average_rx_overload": self.rx_overload_dbm - rx_high,
            "oma_sensitivity": rx_oma - sensitivity,
        }
        failed = [check for check, margin in margins.items() if margin < -1e-9]
        if self.length_m > self.max_reach_m:
            failed.append("reach")
        return {"inputs": inputs, "loss_db": loss, "rx_avg_min_dbm": rx_low,
                "rx_avg_max_dbm": rx_high, "rx_oma_dbm": rx_oma, "rx_sensitivity_oma_dbm": sensitivity,
                "margins_db": margins, "passing": not failed, "failed_checks": failed}
