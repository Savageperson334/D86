const assert=require("node:assert/strict");
const {calculateCuts}=require("./engine.js");
const cases=[
  {
    "name": "exact and interpolated cuts",
    "a": [
      100,
      150,
      200,
      250,
      300,
      350
    ],
    "want": [
      0.1,
      0.075,
      0.075
    ]
  },
  {
    "name": "IBP interpolation",
    "a": [
      190,
      220,
      280,
      360
    ],
    "want": [
      0.016666666666666666,
      0.07916666666666668,
      0.04791666666666667
    ]
  },
  {
    "name": "optional IBP",
    "a": [
      0,
      180,
      220,
      300,
      400
    ],
    "want": [
      0.075,
      0.059375,
      0.040625
    ]
  },
  {
    "name": "cracking before final cut",
    "a": [
      100,
      150,
      200,
      250,
      300,
      0
    ],
    "want": [
      0.1,
      0.075,
      0
    ]
  },
  {
    "name": "unknown first cut blocks dependent cuts",
    "a": [
      0,
      240,
      300,
      400
    ],
    "want": [
      0,
      0,
      0
    ]
  },
  {
    "name": "IBP above two cutoffs",
    "a": [
      280,
      300,
      350
    ],
    "want": [
      0,
      0,
      0.1
    ]
  },
  {
    "name": "exact first reading without IBP",
    "a": [
      0,
      200,
      275,
      350
    ],
    "want": [
      0.05,
      0.05,
      0.05
    ]
  },
  {
    "name": "empty",
    "a": [],
    "want": [
      0,
      0,
      0
    ]
  },
  {
    "name": "internal gap",
    "a": [
      100,
      180,
      0,
      300
    ],
    "want": [
      0,
      0,
      0
    ]
  },
  {
    "name": "nonmonotonic",
    "a": [
      100,
      220,
      210,
      300
    ],
    "want": [
      0,
      0,
      0
    ]
  },
  {
    "name": "blank corrected temperatures",
    "a": [
      "",
      180,
      220,
      300,
      400,
      ""
    ],
    "want": [
      0.075,
      0.059375,
      0.040625
    ]
  },
  {
    "name": "100 mL endpoint",
    "a": [
      150,
      160,
      170,
      180,
      190,
      200,
      210,
      220,
      230,
      240,
      250,
      260,
      270,
      280,
      290,
      300,
      310,
      320,
      330,
      340,
      350
    ],
    "want": [
      0.25,
      0.375,
      0.375
    ]
  }
];
for(const c of cases){const points=Array.from({length:21},(_,i)=>({volume:i*5,corrected:c.a[i]??0,raw:999})); const r=calculateCuts(points);r.fractions.forEach((f,i)=>assert.ok(Math.abs(f.value-c.want[i])<1e-10,c.name+" cut "+i+": "+f.value));}
console.log(cases.length+" fixtures passed");
